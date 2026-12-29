import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "examples"), str(ROOT / "scripts")]
from make_sample import parts
from visio_checks import inspect_vsdx
from visio_rebuild_vdx import rebuild

PAGE = "visio/pages/page1.xml"
LINK = "visio/pages/_rels/pages.xml.rels"
PS = shutil.which("powershell.exe") or shutil.which("pwsh")


class RebuildTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.source = Path(tmp.name) / "drawing 01.vsdx"
        self.target = self.source.with_suffix(".vdx")

    def write(self, package):
        with ZipFile(self.source, "w") as archive:
            for key, data in package.items():
                archive.writestr(key, data)

    def test_roundtrip_text_and_overwrite(self):
        self.write(parts())
        before = self.source.read_bytes()
        rebuild(self.source, self.target)
        doc = ET.parse(self.target)
        self.assertIn("SimSun", [n.get("Name") for n in doc.findall(".//{*}FaceName")])
        self.assertEqual(["".join(n.itertext()) for n in doc.findall(".//{*}Text")],
                         ["Input 输入", "Output 输出"])
        self.assertEqual(len(doc.findall(".//{*}Geom")), 2)
        self.assertEqual(len(doc.findall(".//{*}LineTo")), 8)
        with self.assertRaises(FileExistsError):
            rebuild(self.source, self.target)
        self.assertEqual(before, self.source.read_bytes())

    def test_real_relationship_and_per_file_fonts(self):
        package = parts()
        package[LINK] = package[LINK].replace("page1.xml", "page9.xml")
        package["visio/pages/page9.xml"] = package[PAGE].replace("SimSun", "ExampleFace")
        del package[PAGE]
        package["[Content_Types].xml"] = package["[Content_Types].xml"].replace("page1.xml", "page9.xml")
        self.write(package)
        rebuild(self.source, self.target)
        self.assertIn(b"ExampleFace", self.target.read_bytes())
        self.write(parts())
        second = self.target.with_name("second.vdx")
        rebuild(self.source, second)
        self.assertNotIn(b"ExampleFace", second.read_bytes())

    def test_ambiguous_page_does_not_silently_use_first_reference(self):
        package = parts()
        index = "visio/pages/pages.xml"
        package[index] = package[index].replace('</Page>', '<Rel r:id="rId2"/></Page>')
        self.write(package)
        errors, _, _ = inspect_vsdx(self.source)
        self.assertTrue(any("multiple" in error.lower() for error in errors), errors)
        with self.assertRaisesRegex(ValueError, "multiple"):
            rebuild(self.source, self.target)
        self.assertFalse(self.target.exists())

    def test_stop_on_unsupported_inputs(self):
        for key, old, new in [
            (LINK, 'Target="page1.xml"', 'Target="https://example.org/page.xml" TargetMode="External"'),
            (PAGE, 'ID="2"', 'ID="1"'),
            (PAGE, 'Type="Shape"', 'Type="Shape" Master="5"'),
            (PAGE, 'T="LineTo"', 'T="ArcTo"'),
            (PAGE, 'N="Character"', 'N="Actions"'),
            (PAGE, '</PageContents>', '<Connects/></PageContents>'),
            ("visio/pages/pages.xml", '</Pages>', '<Page ID="1"/></Pages>'),
        ]:
            with self.subTest(new=new):
                data = parts()
                data[key] = data[key].replace(old, new)
                self.write(data)
                with self.assertRaises(ValueError):
                    rebuild(self.source, self.target)
                self.assertFalse(self.target.exists())

    @unittest.skipUnless(PS, "PowerShell not installed")
    def test_powershell_offline_and_no_overwrite(self):
        self.write(parts())
        out = self.source.parent / "output"
        cmd = [PS, "-NoProfile", "-NonInteractive", "-File", str(ROOT / "scripts/export_visio.ps1"),
               "-Source", str(self.source), "-OutputDir", str(out), "-Format", "vdx",
               "-Python", sys.executable]
        # Do not pass a parent pwsh installation's modules to Windows PowerShell 5.1.
        env = {k: v for k, v in os.environ.items() if k.lower() != "psmodulepath"}
        first = subprocess.run(cmd, capture_output=True, timeout=30, env=env)
        self.assertEqual(first.returncode, 0, first.stderr)
        receipt = json.loads((out / "_check/drawing 01.json").read_text(encoding="utf-8-sig"))
        self.assertEqual(receipt["check"], "xml-only")
        self.assertIsNone(receipt["renderMatch"])
        self.assertEqual(receipt["outputHash"].lower(), hashlib.sha256((out / self.target.name).read_bytes()).hexdigest())
        self.assertNotEqual(subprocess.run(cmd, capture_output=True, timeout=30, env=env).returncode, 0)


if __name__ == "__main__":
    unittest.main()
