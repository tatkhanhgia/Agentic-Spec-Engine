"""Paginate the saved TOC against a LibreOffice layout without re-saving the DOCX."""

import json
import os
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

from extract_doc_contract import qn, style_of

DOCUMENT_XML = "word/document.xml"
SETTINGS_XML = "word/settings.xml"
PDF_OPTIONS = "pdf:writer_pdf_Export:" + json.dumps({
    "ExportBookmarksToPDFDestination": {"type": "boolean", "value": "true"},
}, separators=(",", ":"))
MAX_LAYOUT_PASSES = 4


def _write_package(source, dest, parts):
    with zipfile.ZipFile(source) as original, zipfile.ZipFile(dest, "w") as output:
        for entry in original.infolist():
            data = parts[entry.filename] if entry.filename in parts else original.read(entry)
            output.writestr(entry, data)


def _xml(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _toc_links(body):
    controls = [s for s in body.findall(qn("sdt"))
                if any((f.text or "").strip().startswith("TOC ") for f in s.iter(qn("instrText")))]
    if len(controls) != 1:
        raise ValueError("Expected exactly one native table of contents")
    links = list(controls[0].iter(qn("hyperlink")))
    names = [el.get(qn("anchor"), "") for el in links]
    if not names or not all(name.startswith("_SpecToc") for name in names) or len(set(names)) != len(names):
        raise ValueError("The saved TOC must link to distinct generated headings")
    return dict(zip(names, links))



def _align_page_numbers(links, styles):
    """Use the skeleton's page-number tab for every generated level."""
    first = next(iter(links.values())).getparent()
    right = next((tab for tab in first.findall(f"{qn('pPr')}/{qn('tabs')}/{qn('tab')}")
                  if tab.get(qn("val")) == "right"), None)
    if right is None:
        raise ValueError("The skeleton TOC requires a right-aligned page-number tab")
    left_tabs = {
        st.get(qn("styleId")): [tab.get(qn("pos")) for tab in st.iter(qn("tab"))
                               if tab.get(qn("val")) == "left"]
        for st in styles.findall(qn("style"))
    }
    for link in links.values():
        paragraph = link.getparent()
        props = paragraph.find(qn("pPr"))
        tabs = props.find(qn("tabs"))
        if tabs is None:
            tabs = etree.Element(qn("tabs"))
            style = props.find(qn("pStyle"))
            props.insert(props.index(style) + 1 if style is not None else 0, tabs)
            etree.SubElement(tabs, qn("tab"), right.attrib)
        for position in left_tabs.get(style_of(paragraph), []):
            tabs.insert(0, etree.Element(qn("tab"), {qn("val"): "clear", qn("pos"): position}))


def _numbering_sections(body, anchors):
    """Map each target to its section's start paragraph and page number reset."""
    sections, start, targets = [], None, []
    for child in body:
        if child.tag == qn("p") and start is None:
            start = child
        targets.extend(name for b in child.iter(qn("bookmarkStart"))
                       if (name := b.get(qn("name"))) in anchors)
        end = child if child.tag == qn("sectPr") else child.find(f"{qn('pPr')}/{qn('sectPr')}")
        if end is None:
            continue
        numbering = end.find(qn("pgNumType"))
        reset = None if numbering is None else numbering.get(qn("start"))
        if numbering is not None and numbering.get(qn("fmt"), "decimal") != "decimal":
            raise ValueError("TOC pagination requires decimal section page numbering")
        sections.append((start, targets, None if reset is None else int(reset)))
        start, targets = None, []
    seen = [name for _, names, _ in sections for name in names]
    if len(seen) != len(anchors) or set(seen) != set(anchors):
        raise ValueError("Some TOC bookmarks are missing or duplicated in the body")
    return sections


def _destination_pages(executable, folder, input_docx, required):
    from pypdf import PdfReader

    pdf = folder / input_docx.with_suffix(".pdf").name
    pdf.unlink(missing_ok=True)
    command = [executable, f"-env:UserInstallation={(folder / 'profile').as_uri()}",
               "--headless", "--convert-to", PDF_OPTIONS, "--outdir", str(folder), str(input_docx)]
    try:
        result = subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=150)
    except subprocess.TimeoutExpired as exc:
        raise ValueError("LibreOffice layout exceeded 150 seconds") from exc
    if result.returncode or not pdf.is_file():
        raise ValueError(f"LibreOffice did not paginate the DOCX: {result.stdout} {result.stderr}")
    reader = PdfReader(pdf)
    raw_destinations = reader.named_destinations
    # Writer encodes underscores as 5F in its legacy PDF destination names.
    destinations = {}
    for name in required:
        for key in (name, "/" + name, "/" + name.replace("_", "5F")):
            if key in raw_destinations:
                destinations[name] = raw_destinations[key]
                break
    missing = required - destinations.keys()
    if missing:
        raise ValueError(f"LibreOffice PDF is missing {len(missing)} TOC destinations "
                         f"(first: {min(missing)})")
    pages = {name: reader.get_destination_page_number(destinations[name]) for name in required}
    if any(page < 0 for page in pages.values()):
        raise ValueError("A TOC destination does not resolve to a PDF page")
    return pages


def paginate_toc(docx, executable=None):
    """Cache logical page numbers and verify them against the final layout."""
    executable = executable or shutil.which("soffice")
    if not executable and os.name == "nt" and os.environ.get("ProgramFiles"):
        installed = Path(os.environ["ProgramFiles"]) / "LibreOffice/program/soffice.com"
        if installed.is_file():
            executable = str(installed)
    if not executable:
        raise ValueError("TOC pagination requires LibreOffice (soffice or DOCX_SOFFICE)")
    docx = Path(docx).resolve()
    with zipfile.ZipFile(docx) as package:
        root = etree.fromstring(package.read(DOCUMENT_XML))
        settings = etree.fromstring(package.read(SETTINGS_XML))
        styles = etree.fromstring(package.read("word/styles.xml"))
    body = root.find(qn("body"))
    links = _toc_links(body)
    _align_page_numbers(links, styles)
    sections = _numbering_sections(body, links)
    update = settings.find(qn("updateFields"))
    if update is not None:
        update.set(qn("val"), "false")

    # Add section start markers only to the document used for measuring layout.
    layout_root = etree.fromstring(_xml(root))
    layout_body = layout_root.find(qn("body"))
    layout_links = _toc_links(layout_body)
    markers = []
    used = {b.get(qn("name")) for b in layout_body.iter(qn("bookmarkStart"))}
    next_id = max((int(b.get(qn("id"))) for b in layout_body.iter(qn("bookmarkStart"))
                   if (b.get(qn("id")) or "").isdigit()), default=0) + 1
    for para, _, reset in _numbering_sections(layout_body, layout_links):
        if reset is None:
            markers.append(None)
            continue
        if para is None:
            raise ValueError("Cannot locate the paragraph where page numbering restarts")
        marker = f"SpecTocSection{next_id}"
        while marker in used:
            next_id += 1
            marker = f"SpecTocSection{next_id}"
        node = etree.Element(qn("bookmarkStart"), {qn("id"): str(next_id), qn("name"): marker})
        index = 1 if para.find(qn("pPr")) is not None else 0
        para.insert(index, node)
        para.insert(index + 1, etree.Element(qn("bookmarkEnd"), {qn("id"): str(next_id)}))
        markers.append(marker)
        next_id += 1

    def write_numbers(elements, numbers):
        for name, link in elements.items():
            run = link.find(qn("r"))
            title = run.find(qn("t"))
            for child in list(run)[run.index(title) + 1:]:
                run.remove(child)
            etree.SubElement(run, qn("tab"))
            etree.SubElement(run, qn("t")).text = str(numbers[name])

    with tempfile.TemporaryDirectory(prefix="docx-toc-", dir=docx.parent) as tmp:
        folder = Path(tmp)
        layout = folder / "measure.docx"
        previous = None
        required = set(links) | {m for m in markers if m}
        for _ in range(MAX_LAYOUT_PASSES):
            _write_package(docx, layout, {DOCUMENT_XML: _xml(layout_root), SETTINGS_XML: _xml(settings)})
            pages = _destination_pages(executable, folder, layout, required)
            numbers = {}
            offset = 1
            for (_, targets, reset), marker in zip(sections, markers):
                if marker:
                    offset = reset - pages[marker]
                numbers.update((name, pages[name] + offset) for name in targets)
            if min(numbers.values()) < 1 or len(set(numbers.values())) < 2:
                raise ValueError("TOC page numbers did not resolve to multiple valid pages")
            if numbers == previous:
                write_numbers(links, numbers)
                final = folder / "final.docx"
                _write_package(docx, final, {DOCUMENT_XML: _xml(root), SETTINGS_XML: _xml(settings)})
                os.replace(final, docx)
                return numbers
            write_numbers(layout_links, numbers)
            previous = numbers
    raise ValueError("TOC page numbers did not stabilize after pagination")
