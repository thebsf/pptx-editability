"""CLI regression tests. The synthetic ZIPs exercise XML only, not PowerPoint rendering."""

import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from zipfile import ZipFile

from lxml import etree as ET


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "repair_pptx.py"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"a": A}
SLIDE = f"""<p:sld xmlns:p="{P}" xmlns:a="{A}">
  <p:cSld><p:spTree><p:grpSp><p:grpSp>
    <p:nvGrpSpPr><p:cNvGrpSpPr><a:grpSpLocks noUngrp="true"/></p:cNvGrpSpPr></p:nvGrpSpPr>
    <p:sp>
      <p:nvSpPr><p:cNvSpPr><a:spLocks noGrp="1" noSelect="true" noRot="1"/></p:cNvSpPr></p:nvSpPr>
      <p:txBody><a:p>
        <a:r><a:rPr lang="en-US" err="1" dirty="1" b="1"/><a:t>标题</a:t></a:r>
        <a:r><a:rPr lang="en-GB" i="1"/><a:t>English</a:t></a:r>
        <a:fld id="{{00000000-0000-0000-0000-000000000001}}"><a:t>日期</a:t></a:fld>
      </a:p></p:txBody>
    </p:sp>
  </p:grpSp></p:grpSp></p:spTree></p:cSld>
</p:sld>"""


def make_fixture(path):
    # Reverse file order to catch code that confuses page numbers with slide filenames.
    with ZipFile(path, "w") as z:
        z.writestr("ppt/presentation.xml", f"""
          <p:presentation xmlns:p="{P}" xmlns:r="{R}"><p:sldIdLst>
            <p:sldId id="256" r:id="r2"/><p:sldId id="257" r:id="r1"/>
          </p:sldIdLst></p:presentation>""")
        z.writestr("ppt/_rels/presentation.xml.rels", f"""
          <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="r1" Type="{R}/slide" Target="slides/slide1.xml"/>
            <Relationship Id="r2" Type="{R}/slide" Target="slides/slide2.xml"/>
          </Relationships>""")
        z.writestr("ppt/slides/slide1.xml", SLIDE)
        z.writestr("ppt/slides/slide2.xml", SLIDE)
        z.writestr("ppt/slideMasters/slideMaster1.xml",
                   f'<p:sldMaster xmlns:p="{P}" xmlns:a="{A}"><a:r><a:t>母版</a:t></a:r></p:sldMaster>')


class RepairTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.source = self.folder / "input.pptx"
        self.output = self.folder / "output.pptx"
        make_fixture(self.source)

    def cli(self, *args, code=0):
        proc = subprocess.run(
            [sys.executable, "-B", "-X", "utf8", SCRIPT, *args],
            cwd=self.folder, capture_output=True, encoding="utf-8", timeout=30,
        )
        self.assertEqual(proc.returncode, code, proc.stdout + proc.stderr)
        return json.loads(proc.stderr if code == 1 else proc.stdout)

    def test_read_only_audit(self):
        before = self.source.read_bytes()
        report = self.cli(self.source, code=2)
        self.assertEqual(report["counts"]["proof_issues"], 5)
        self.assertEqual(report["counts"]["locks"], 6)
        self.assertEqual(self.source.read_bytes(), before)
        self.assertEqual(list(self.folder.iterdir()), [self.source])

    def test_repair_and_repeat(self):
        result = self.cli(self.source, "-o", self.output)
        self.assertEqual(result["changed_parts"], 3)
        self.assertEqual(result["review"], {})
        with ZipFile(self.output) as z:
            root = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        zh, en, field = root.find(".//a:p", NS)
        self.assertEqual(root.xpath("//a:t/text()", namespaces=NS), ["标题", "English", "日期"])
        for run in (zh, field):
            self.assertEqual(run[0].tag, f"{{{A}}}rPr")
            for key, value in dict(lang="zh-CN", altLang="en-US", noProof="1", dirty="0").items():
                self.assertEqual(run[0].get(key), value)
            self.assertNotIn("err", run[0].attrib)
        self.assertEqual(zh[0].get("b"), "1")
        self.assertEqual(dict(en[0].attrib), {"lang": "en-GB", "i": "1"})
        self.assertEqual(dict(root.find(".//a:spLocks", NS).attrib), {"noRot": "1"})
        self.assertNotIn("noUngrp", root.find(".//a:grpSpLocks", NS).attrib)
        again = self.folder / "again.pptx"
        self.assertEqual(self.cli(self.output, "-o", again)["changed_parts"], 0)
        self.assertEqual(self.output.read_bytes(), again.read_bytes())

    def test_selected_page_only(self):
        self.cli(self.source, "--slides", "1", "-o", self.output)
        with ZipFile(self.source) as src, ZipFile(self.output) as dst:
            changed = [name for name in src.namelist() if src.read(name) != dst.read(name)]
        self.assertEqual(changed, ["ppt/slides/slide2.xml"])
        self.assertEqual(self.cli(self.output, "--slides", "1")["review"], {})

    def test_never_overwrite(self):
        self.output.write_bytes(b"existing")
        for target in (self.source, self.output):
            before = target.read_bytes()
            self.assertIn("overwrite", self.cli(self.source, "-o", target, code=1)["error"])
            self.assertEqual(target.read_bytes(), before)


if __name__ == "__main__":
    unittest.main()
