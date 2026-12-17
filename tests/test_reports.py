"""Integration tests for isolated skill directories with synthetic fixtures."""
import json
import shutil
import struct
import subprocess
import sys
import tempfile
import unittest
import zlib
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm


SKILLS = Path(__file__).resolve().parents[1] / "skills"
PYTHON = "python-report-make"
STRUCTURES = "data-structure-report-make"
SQL = "sql_report_make"


def png(width, height, value):
    def chunk(label, data):
        return (struct.pack(">I", len(data)) + label + data
                + struct.pack(">I", zlib.crc32(label + data)))

    header = struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0)
    pixels = (b"\x00" + bytes([value]) * width) * height
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", header)
            + chunk(b"IDAT", zlib.compress(pixels)) + chunk(b"IEND", b""))


class Reports(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.work = self.root / "演示 资料"
        self.work.mkdir()
        self.conf = self.work / "config.json"
        self.out = self.work / "report.docx"
        self.pictures = {"wide.png": png(550, 60, 210), "tall.png": png(80, 600, 150)}
        for name, data in self.pictures.items():
            (self.work / name).write_bytes(data)

    def install(self, name):
        self.skill = self.root / name.replace("_", "-")
        shutil.copytree(SKILLS / name, self.skill, ignore=shutil.ignore_patterns("out", "__pycache__"))
        self.demo = self.skill / "examples" / "demo"
        self.script = self.skill / "scripts" / ("make_sql_report.py" if name == SQL else "make_report.py")
        self.demo_config = self.demo / ("config-example.json" if name == SQL else "config.json")
        return json.loads(self.demo_config.read_text(encoding="utf-8"))

    def invoke(self, *args, ok=True):
        run = subprocess.run([sys.executable, "-X", "utf8", *args], cwd=self.root,
                             capture_output=True, encoding="utf-8", timeout=30)
        self.assertEqual(run.returncode == 0, ok, run.stdout + run.stderr)
        return run.stdout + run.stderr

    def generate(self, config, ok=True):
        self.conf.write_text(json.dumps(dict(config, out=self.out.name)), encoding="utf-8")
        return self.invoke(self.script, self.conf, ok=ok)

    def verify_pictures(self, names):
        doc = Document(self.out)
        self.assertEqual(len(doc.inline_shapes), len(names))
        for shape, name in zip(doc.inline_shapes, names):
            link = shape._inline.xpath(".//a:blip")[0].get(qn("r:embed"))
            self.assertEqual(doc.part.related_parts[link].blob, self.pictures[name])
            p = shape._inline.xpath("ancestor::w:p")[0]
            self.assertEqual(p.xpath("./w:pPr/w:spacing/@w:lineRule"), ["auto"])
            self.assertLessEqual(shape.width, Cm(15) + 1)
            self.assertLessEqual(shape.height, Cm(17) + 1)
        return doc

    def test_python_draft_and_required_images(self):
        cfg = self.install(PYTHON)
        self.assertEqual(self.invoke(self.demo / "readings.py").strip(), "2")
        self.invoke(self.script, self.demo_config, "--draft")
        draft = self.demo / cfg["out"]
        self.assertIn("待补源码截图", [p.text for p in Document(draft).paragraphs])
        self.assertIn("缺少源码截图", self.invoke(self.script, self.demo_config, ok=False))

    def test_python_order_and_real_output_file(self):
        cfg = self.install(PYTHON)
        q = cfg["questions"][0]
        real = self.invoke(self.demo / q.pop("source"))
        (self.work / "out.txt").write_text(real, encoding="utf-8")
        tpl = Document()
        tpl.sections[0].left_margin = Cm(4)
        tpl.add_table(1, 1).cell(0, 0).text = "占位"
        tpl.save(self.work / "page.docx")
        cfg["template"] = "page.docx"
        q["programs"] = [
            {"source_images": ["wide.png"], "output_file": "out.txt", "analysis": "分析 A"},
            {"source_images": ["tall.png"], "result_images": ["wide.png"], "analysis": "分析 B"},
        ]
        self.generate(cfg)
        doc = self.verify_pictures(["wide.png", "tall.png", "wide.png"])
        self.assertEqual(doc.sections[0].left_margin, tpl.sections[0].left_margin)
        self.assertFalse(doc.tables)
        seq = ["图" if p._p.xpath(".//w:drawing") else p.text for p in doc.paragraphs]
        self.assertEqual(seq[seq.index("图"):seq.index("总结")],
                         ["图", "运行结果", "2", "分析 A", "图", "运行结果", "图", "分析 B"])
        data = self.out.read_bytes()
        self.generate(cfg, ok=False)
        self.assertEqual(self.out.read_bytes(), data)

    def test_zip_allowlist_and_bytes(self):
        self.install(PYTHON)
        pack = self.skill / "scripts" / "pack_sources.py"
        archive = self.root / "submission.zip"
        (self.work / "src").mkdir()
        inputs = {"src/task.py": b"print(1)\n", "输入.txt": b"12\n"}
        for name, data in inputs.items():
            (self.work / name).write_bytes(data)
        (self.work / "other.txt").write_bytes(b"ignore")
        (self.root / "outside.txt").write_bytes(b"outside")
        for bad in ["wide.png", "../outside.txt", "src/task.py", str(self.root / "outside.txt")]:
            self.invoke(pack, self.work, archive, "src/task.py", bad, ok=False)
            self.assertFalse(archive.exists())
        self.invoke(pack, self.work, archive, *inputs)
        with ZipFile(archive) as z:
            self.assertIsNone(z.testzip())
            self.assertEqual(z.namelist(), list(inputs))
            for name in inputs:
                self.assertEqual(z.read(name), inputs[name])

    def test_structures_cover_sections_and_evidence(self):
        cfg = self.install(STRUCTURES)
        self.invoke(self.script, self.demo_config, "--draft")
        self.assertTrue((self.demo / cfg["out"]).is_file())
        cover = Document()
        cover.add_paragraph("独立封面")
        cover.save(self.work / "cover.docx")
        cfg["cover"] = "cover.docx"
        cfg["algorithms"][0]["images"] = ["wide.png", "tall.png"]
        self.assertIn("缺少运行截图", self.generate(cfg, ok=False))
        self.assertFalse(self.out.exists())
        cfg["results"][0]["images"] = ["wide.png"]
        self.generate(cfg)
        doc = self.verify_pictures(["wide.png", "tall.png", "wide.png"])
        text = "\n".join(p.text for p in doc.paragraphs)
        self.assertTrue(text.startswith("独立封面"))
        self.assertNotIn("待补", text)
        self.assertNotIn("stack.c", text)
        titles = [p.text for p in doc.paragraphs if p.text[1:2] == "、"]
        self.assertEqual([s[0] for s in titles], list("一二三四五六七"))
        self.assertEqual(len(Document(self.work / "cover.docx").paragraphs), 1)

    def test_sql_inline_and_table_images(self):
        self.install(SQL)
        page = Document()
        page.sections[0].right_margin = Cm(4)
        page.save(self.work / "paper.docx")
        md = self.work / "content" / "report.md"
        md.parent.mkdir()
        md.write_text("表外说明\n![](../wide.png)\n\n<form>\n<title>示例</title>\n"
                      '<section name="实验程序">\n执行结果\n![图内说明](../tall.png)\n'
                      "</section>\n</form>\n", encoding="utf-8")
        cfg = {"markdown": "content/report.md", "template": "paper.docx"}
        self.generate(cfg)
        doc = self.verify_pictures(["wide.png", "tall.png"])
        self.assertEqual(doc.sections[0].right_margin, page.sections[0].right_margin)
        self.assertEqual(len(doc.tables[0]._tbl.xpath(".//w:drawing")), 1)
        self.assertIn("图内说明", doc.tables[0].cell(1, 0).text)
        with ZipFile(self.out) as z:
            first = z.read("word/document.xml")
        self.generate(cfg)
        with ZipFile(self.out) as z:
            self.assertEqual(first, z.read("word/document.xml"))

    def test_sql_missing_references(self):
        self.install(SQL)
        md = self.work / "report.md"
        cfg = {"markdown": md.name}
        md.write_text("![](missing.png)", encoding="utf-8")
        self.assertIn("missing.png", self.generate(cfg, ok=False))
        md.write_text("```sql\n```\n", encoding="utf-8")
        cfg["fence_to_sql"] = {"0": "absent"}
        self.assertIn("sql_files", self.generate(cfg, ok=False))
        cfg["fence_to_sql"] = {"2": "absent"}
        self.assertIn("代码块编号不存在", self.generate(cfg, ok=False))
        self.assertFalse(self.out.exists())

    def test_sql_installs_with_legacy_layout(self):
        cfg = self.install(SQL)
        self.invoke(self.script, self.demo_config)
        report = Document(self.demo / cfg["out"])
        self.assertEqual(len(report.tables[0].columns), 6)
        self.assertIn("CREATE TABLE items", report.tables[0].cell(3, 0).text)


if __name__ == "__main__":
    unittest.main()
