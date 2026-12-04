import sys
import unittest
from collections import Counter
from pathlib import Path

from lxml import etree

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))

from extract_doc_contract import cell_text, qn
from openapi_to_contract import Spec
from render_from_openapi import rebuild_table


class AttributeTableTest(unittest.TestCase):
    def test_copied_marks_are_removed_and_unsupported_fields_are_marked(self):
        table = self.make_table()
        rows, _ = Spec({}).fields({"type": "object", "properties": {
            "supported": {"type": "string"},
            "planned": {"type": "string", "x-doc-status": "not-implemented"},
        }})
        rebuild_table(table, "request_fields", rows, Counter(), {}, fresh=True)

        supported, planned = [
            row.findall(qn("tc"))[1] for row in table.findall(qn("tr"))[2:]
        ]
        self.assertEqual(cell_text(supported), "supported")
        self.assertIsNone(supported.find(f"{qn('tcPr')}/{qn('shd')}"))
        self.assertIsNone(supported.find(".//" + qn("highlight")))
        self.assertEqual(planned.find(f"{qn('tcPr')}/{qn('shd')}").get(qn("fill")), "FFFF00")
        for cell in (supported, planned):
            for tag in ("sz", "szCs"):
                self.assertEqual(cell.find(".//" + qn(tag)).get(qn("val")), "22")
            self.assertEqual(cell.find(".//" + qn("rFonts")).get(qn("ascii")), "Verdana")
        type_cell = table.findall(qn("tr"))[2].findall(qn("tc"))[2]
        self.assertEqual(type_cell.find(f"{qn('tcPr')}/{qn('shd')}").get(qn("fill")), "D9EAF7")

    def test_existing_named_field_keeps_its_review_mark(self):
        table = self.make_table()
        fields = [{"name": "seed_field", "type": "String", "presence": "O", "description": ""}]
        rebuild_table(table, "request_fields", fields, Counter(), {})
        name = table.findall(qn("tr"))[2].findall(qn("tc"))[1]
        self.assertEqual(name.find(f"{qn('tcPr')}/{qn('shd')}").get(qn("fill")), "FFFF00")

    @staticmethod
    def make_table():
        table = etree.Element(qn("tbl"))
        for values in (["Request Attributes"], ["No", "Name", "Type", "Presence", "Description"],
                       ["1", "seed_field", "String", "O", ""]):
            row = etree.SubElement(table, qn("tr"))
            for index, value in enumerate(values):
                cell = etree.SubElement(row, qn("tc"))
                props = etree.SubElement(cell, qn("tcPr"))
                run = etree.SubElement(etree.SubElement(cell, qn("p")), qn("r"))
                if value == "seed_field":
                    etree.SubElement(props, qn("shd"), {qn("fill"): "FFFF00"})
                    font = etree.SubElement(run, qn("rPr"))
                    etree.SubElement(font, qn("highlight"), {qn("val"): "yellow"})
                if value == "String" and index == 2:
                    etree.SubElement(props, qn("shd"), {qn("fill"): "D9EAF7"})
                etree.SubElement(run, qn("t")).text = value
        return table
