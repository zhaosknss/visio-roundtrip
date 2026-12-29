"""Synthetic OPC packages for the read-only Visio structure checker."""

import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from visio_checks import inspect_vsdx


def sample():
    vis = "http://schemas.microsoft.com/office/visio/2012/main"
    rel = "http://schemas.openxmlformats.org/package/2006/relationships"
    rid = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    vrel = "http://schemas.microsoft.com/visio/2010/relationships/"
    ct = "http://schemas.openxmlformats.org/package/2006/content-types"

    def relationship(kind, target):
        return (f'<Relationships xmlns="{rel}"><Relationship Id="rId1" '
                f'Type="{vrel}{kind}" Target="{target}"/></Relationships>')

    return {
        "[Content_Types].xml": (f'<Types xmlns="{ct}">'
            '<Override PartName="/visio/document.xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/>'
            '<Override PartName="/visio/pages/pages.xml" ContentType="application/vnd.ms-visio.pages+xml"/>'
            '<Override PartName="/visio/pages/page1.xml" ContentType="application/vnd.ms-visio.page+xml"/>'
            '</Types>'),
        "_rels/.rels": relationship("document", "visio/document.xml"),
        "visio/document.xml": f'<VisioDocument xmlns="{vis}"/>',
        "visio/_rels/document.xml.rels": relationship("pages", "pages/pages.xml"),
        "visio/pages/pages.xml": (f'<Pages xmlns="{vis}" xmlns:r="{rid}">'
                                  '<Page ID="0"><Rel r:id="rId1"/></Page></Pages>'),
        "visio/pages/_rels/pages.xml.rels": relationship("page", "page1.xml"),
        "visio/pages/page1.xml": (f'<PageContents xmlns="{vis}"><Shapes><Shape ID="1">'
                                 '<Cell N="AsianFont" V="Unknown"/></Shape></Shapes></PageContents>'),
    }


class VisioChecksTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.path = Path(self.temp.name) / "sample.vsdx"

    def inspect(self, parts):
        with ZipFile(self.path, "w") as package:
            for name, value in parts.items():
                package.writestr(name, value)
        original = self.path.read_bytes()
        result = inspect_vsdx(self.path)
        self.assertEqual(self.path.read_bytes(), original)
        return result

    def test_linked_page_and_unknown_font(self):
        failures, unverified, summary = self.inspect(sample())
        self.assertEqual(failures, [])
        self.assertTrue(any("Visio" in note for note in unverified))
        self.assertIn("1 linked page", summary)

    def test_empty_and_non_zip(self):
        self.assertTrue(self.inspect({})[0])
        self.path.write_bytes(b"not a zip")
        self.assertTrue(inspect_vsdx(self.path)[0])
        self.assertTrue(inspect_vsdx(self.path.with_name("missing.vsdx"))[0])

    def test_missing_or_dangling_page(self):
        parts = sample()
        del parts["visio/pages/page1.xml"]
        self.assertTrue(self.inspect(parts)[0])
        parts = sample()
        parts["visio/pages/pages.xml"] = parts["visio/pages/pages.xml"].replace("rId1", "rId9")
        self.assertTrue(self.inspect(parts)[0])
        parts["visio/pages/pages.xml"] = '<Pages xmlns="http://schemas.microsoft.com/office/visio/2012/main"/>'
        self.assertTrue(self.inspect(parts)[0])

    def test_invalid_xml_and_part_type(self):
        parts = sample()
        parts["visio/pages/page1.xml"] = "<broken>"
        self.assertTrue(any("Invalid XML" in f for f in self.inspect(parts)[0]))
        parts = sample()
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
            "application/vnd.ms-visio.page+xml", "application/xml")
        self.assertTrue(any("content type" in f for f in self.inspect(parts)[0]))

    def test_wrong_target_and_empty_page(self):
        parts = sample()
        key = "visio/pages/_rels/pages.xml.rels"
        parts[key] = parts[key].replace("page1.xml", "../../../outside.xml")
        self.assertTrue(any("target" in f for f in self.inspect(parts)[0]))
        parts = sample()
        parts["visio/pages/page1.xml"] = parts["visio/pages/page1.xml"].replace('<Shape ID="1">', '<NotShape ID="1">').replace('</Shape>', '</NotShape>')
        self.assertTrue(any("Empty drawing page" in f for f in self.inspect(parts)[0]))

    def test_relationship_type_and_external_page(self):
        parts = sample()
        key = "visio/pages/_rels/pages.xml.rels"
        parts[key] = parts[key].replace('Target="page1.xml"', 'Target="page1.xml" TargetMode="External"')
        self.assertTrue(self.inspect(parts)[0])
        parts = sample()
        parts[key] = parts[key].replace('relationships/page"', 'relationships/other"')
        self.assertTrue(self.inspect(parts)[0])


if __name__ == "__main__":
    unittest.main()
