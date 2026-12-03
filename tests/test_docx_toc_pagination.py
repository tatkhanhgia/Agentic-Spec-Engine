import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

from docx_toc import cache_toc
from docx_toc_pagination import DOCUMENT_XML, SETTINGS_XML, paginate_toc
from extract_doc_contract import qn

WORD_NS = etree.QName(qn("document")).namespace


class PaginateTocTest(unittest.TestCase):
    def test_preserves_cached_page_numbers_when_word_opens_output(self):
        document = f"""
        <w:document xmlns:w="{WORD_NS}">
          <w:body>
            <w:sdt><w:sdtContent>
              <w:p>
                <w:pPr><w:tabs><w:tab w:val="right" w:pos="10000"/></w:tabs></w:pPr>
                <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:instrText> TOC \\h </w:instrText></w:r>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                <w:hyperlink w:anchor="_SpecToc1"><w:r><w:t>First</w:t></w:r></w:hyperlink>
              </w:p>
              <w:p>
                <w:pPr><w:pStyle w:val="TOC2"/></w:pPr>
                <w:hyperlink w:anchor="_SpecToc2"><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>Second</w:t></w:r></w:hyperlink>
              </w:p>
              <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
            </w:sdtContent></w:sdt>
            <w:p><w:bookmarkStart w:id="1" w:name="_SpecToc1"/><w:r><w:t>First</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>
            <w:p><w:bookmarkStart w:id="2" w:name="_SpecToc2"/><w:r><w:t>Second</w:t></w:r><w:bookmarkEnd w:id="2"/></w:p>
            <w:sectPr/>
          </w:body>
        </w:document>
        """
        settings = f'<w:settings xmlns:w="{WORD_NS}"><w:updateFields w:val="true"/></w:settings>'
        with tempfile.TemporaryDirectory() as work:
            docx = Path(work) / "spec.docx"
            with ZipFile(docx, "w") as package:
                package.writestr(DOCUMENT_XML, document)
                package.writestr(SETTINGS_XML, settings)
                package.writestr("word/styles.xml", f'<w:styles xmlns:w="{WORD_NS}"/>')

            destinations = {"_SpecToc1": 2, "_SpecToc2": 4}
            with patch("docx_toc_pagination._destination_pages", return_value=destinations) as layout:
                pages = paginate_toc(docx, executable="soffice")

            self.assertEqual(layout.call_count, 2)
            self.assertEqual(pages, {"_SpecToc1": 3, "_SpecToc2": 5})
            with ZipFile(docx) as package:
                output = etree.fromstring(package.read(DOCUMENT_XML))
                saved_settings = etree.fromstring(package.read(SETTINGS_XML))
            entries = {link.get(qn("anchor")): [t.text for t in link.iter(qn("t"))]
                       for link in output.iter(qn("hyperlink"))}
            self.assertEqual(entries, {"_SpecToc1": ["First", "3"], "_SpecToc2": ["Second", "5"]})
            self.assertEqual(saved_settings.find(qn("updateFields")).get(qn("val")), "false")
            link = output.findall(".//" + qn("hyperlink"))[1]
            bold = link.find(f"{qn('r')}/{qn('rPr')}/{qn('b')}")
            self.assertEqual(bold.get(qn("val")), "0")

    def test_formats_object_and_enumeration_children_without_changing_other_chapters(self):
        body = etree.fromstring(f"""
        <w:body xmlns:w="{WORD_NS}">
          <w:sdt><w:sdtContent>
            <w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>
              <w:r><w:instrText> TOC \\h </w:instrText></w:r>
              <w:r><w:fldChar w:fldCharType="separate"/></w:r>
            </w:p>
            <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
          </w:sdtContent></w:sdt>
        </w:body>
        """)
        for level, title in [(1, "API Specification"), (2, "Other API"), (1, "REQUEST/RESPONSE OBJECT"),
                             (2, "Response DTO"), (3, "Nested DTO"),
                             (1, "RELATIVE OBJECT"), (2, "Relative DTO"), (1, "ENUMERATION"), (2, "WorkflowMode")]:
            heading = etree.SubElement(body, qn("p"))
            props = etree.SubElement(heading, qn("pPr"))
            etree.SubElement(props, qn("pStyle"), {qn("val"): f"Heading{level}"})
            etree.SubElement(etree.SubElement(heading, qn("r")), qn("t")).text = title

        cache_toc(body)
        entries = {link.find(f"{qn('r')}/{qn('t')}").text: link for link in body.iter(qn("hyperlink"))}
        for title in ("REQUEST/RESPONSE OBJECT", "RELATIVE OBJECT", "ENUMERATION"):
            link = entries[title]
            self.assertEqual(link.find(f"{qn('r')}/{qn('rPr')}/{qn('b')}").get(qn("val")), "1")
            spacing = link.getparent().find(f"{qn('pPr')}/{qn('spacing')}")
            self.assertEqual(spacing.get(qn("before")), "160")
        for title, left in [("Response DTO", "360"), ("Nested DTO", "720"), ("Relative DTO", "360"), ("WorkflowMode", "360")]:
            link = entries[title]
            self.assertEqual(link.find(f"{qn('r')}/{qn('rPr')}/{qn('b')}").get(qn("val")), "0")
            self.assertEqual(link.getparent().find(f"{qn('pPr')}/{qn('ind')}").get(qn("left")), left)
        self.assertIsNone(entries["Other API"].find(f"{qn('r')}/{qn('rPr')}"))



if __name__ == "__main__":
    unittest.main()
