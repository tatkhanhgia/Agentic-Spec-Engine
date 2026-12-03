"""Store a clickable table of contents in the generated DOCX."""

import re

from lxml import etree

from extract_doc_contract import para_text, qn, style_of

REGULAR_WEIGHT_CHAPTERS = {"request/response object", "relative object", "enumeration"}


def cache_toc(body):
    """Replace the skeleton's old field result with links to current headings.

    Word can refresh the native TOC field to add heading and page numbers.
    The saved result stays usable in viewers that do not evaluate Word fields.
    """
    for control in body.findall(qn("sdt")):
        content = control.find(qn("sdtContent"))
        if content is None:
            continue
        paragraphs = list(content)
        for index, paragraph in enumerate(paragraphs):
            if any(re.match(r"\s*TOC\b", field.text or "")
                   for field in paragraph.iter(qn("instrText"))):
                _write_result(body, content, paragraphs, index)
                return
    raise ValueError("The document skeleton has no table of contents field")


def _write_result(body, content, paragraphs, index):
    opening = paragraphs[index]
    closing = paragraphs[-1]
    separator = next((run for run in opening.findall(qn("r"))
                      if any(field.get(qn("fldCharType")) == "separate"
                             for field in run.findall(qn("fldChar")))), None)
    if (separator is None or closing is opening
            or not any(field.get(qn("fldCharType")) == "end"
                       for field in closing.iter(qn("fldChar")))):
        raise ValueError("The skeleton's table of contents field is incomplete")

    headings = []
    for paragraph in body.findall(qn("p")):
        style = style_of(paragraph)
        title = para_text(paragraph).strip()
        if title and style in ("Heading1", "Heading2", "Heading3"):
            headings.append((paragraph, title, style[-1]))
        elif style == "Title" and title == "History":
            headings.append((paragraph, title, "1"))
    if not any(style_of(p).startswith("Heading") for p, _, _ in headings):
        raise ValueError("Cannot populate the table of contents without headings")

    starts = list(body.iter(qn("bookmarkStart")))
    ids = [int(mark.get(qn("id"))) for mark in starts if (mark.get(qn("id")) or "").isdigit()]
    next_id = max(ids, default=0) + 1
    names = {mark.get(qn("name")) for mark in starts}

    for child in list(opening)[opening.index(separator) + 1:]:
        opening.remove(child)
    for paragraph in paragraphs[index + 1:-1]:
        content.remove(paragraph)

    chapter = ""
    for offset, (heading, title, level) in enumerate(headings):
        if level == "1":
            chapter = re.sub(r"\s*/\s*", "/", title).casefold()
        regular_weight_child = level != "1" and chapter in REGULAR_WEIGHT_CHAPTERS
        while f"_SpecToc{next_id}" in names:
            next_id += 1
        name = f"_SpecToc{next_id}"
        start = etree.Element(qn("bookmarkStart"), {qn("id"): str(next_id), qn("name"): name})
        heading.insert(1 if heading.find(qn("pPr")) is not None else 0, start)
        etree.SubElement(heading, qn("bookmarkEnd"), {qn("id"): str(next_id)})
        next_id += 1

        entry = opening if offset == 0 else etree.Element(qn("p"))
        if offset:
            props = etree.SubElement(entry, qn("pPr"))
            etree.SubElement(props, qn("pStyle"), {qn("val"): f"TOC{level}"})
            if level == "1":
                etree.SubElement(props, qn("spacing"), {qn("before"): "160"})
            elif regular_weight_child:
                indent = "360" if level == "2" else "720"
                etree.SubElement(props, qn("ind"), {qn("left"): indent, qn("firstLine"): "0"})
            closing.addprevious(entry)
        link = etree.SubElement(entry, qn("hyperlink"), {qn("anchor"): name})
        run = etree.SubElement(link, qn("r"))
        if level == "1" or regular_weight_child:
            props = etree.SubElement(run, qn("rPr"))
            bold = "1" if level == "1" else "0"
            etree.SubElement(props, qn("b"), {qn("val"): bold})
            etree.SubElement(props, qn("bCs"), {qn("val"): bold})
        etree.SubElement(run, qn("t")).text = title
