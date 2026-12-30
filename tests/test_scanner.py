import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from docx import Document
from pypdf import PdfWriter

from question_bank.scanner import extract, scan


class ScannerTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name) / "资料"
        self.root.mkdir()
        self.config = {"ml": {"name": "机器学习", "source": "01-机器学习", "bank": "线上题库/ml/题库.xlsx"}}

    def put(self, filename, content="例题"):
        target = self.root / filename
        target.parent.mkdir(exist_ok=True, parents=True)
        target.write_text(content, encoding="utf-8")
        return target

    def subject(self):
        return scan(self.root, self.config)["subjects"]["ml"]

    def index(self, **flags):
        result = extract(self.root, "ml", self.subject(), **flags)
        self.assertEqual(result, json.loads((self.root / result["index"]).read_text(encoding="utf-8")))
        return {Path(r["path"]).name: r for r in result["files"]}

    def blocks(self, entry):
        return json.loads((self.root / entry["cache"]).read_text(encoding="utf-8"))["blocks"]

    def test_discovery_and_local_duplicates(self):
        for f in [
            "01-机器学习/习题/A.TXT",
            "01-机器学习/副本.txt",
            "编译原理/课件/A.pdf",
            "数学/测试.doc",
            "docs/index.md",
            "examples/example.md",
            "01-机器学习/代码/code.txt",
            "question-bank-toolkit/docs/demo.pdf",
            "线上题库/导出/上一版.docx",
            "01-机器学习/~$同步.docx",
            "01-机器学习/.hidden/例题.pdf",
            "01-机器学习/程序.py",
            "01-机器学习/模板/原件.docx",
            "其他网站/docs/入门.md",
            "tests/data.txt",
            "01-机器学习/脚本/input.md",
            "01-机器学习/导出/重入资料.pdf",
        ]:
            self.put(f)
        self.put("01-机器学习/笔记/总结.md", "")
        discover = scan(self.root, {})["subjects"]
        self.assertEqual(set(discover), {"机器学习", "编译原理", "数学"})
        result = scan(self.root, self.config)
        self.assertEqual(
            result, json.loads((self.root / ".qbank/manifest.json").read_text(encoding="utf-8"))
        )
        self.assertEqual(set(result["subjects"]), {"ml", "编译原理", "数学"})
        ml = result["subjects"]["ml"]
        self.assertEqual(ml["summary"]["files"], 3)
        self.assertEqual(ml["summary"]["duplicates"], 1)
        self.assertEqual(ml["summary"]["empty"], 1)
        self.assertIsNone(result["subjects"]["编译原理"]["files"][0]["duplicate_of"])
        self.assertEqual(ml["files"][1]["duplicate_of"], ml["files"][0]["path"])
        self.assertEqual(ml["files"][0]["kind"], "txt")

    def test_changes_and_cache_invalidation(self):
        a = self.put("01-机器学习/a.txt")
        b = self.put("01-机器学习/b.txt")
        first = self.index()
        self.assertEqual(first["a.txt"]["cache"], first["b.txt"]["cache"])
        self.assertFalse(first["a.txt"]["reused"])
        self.assertTrue(first["b.txt"]["reused"])
        a.unlink()
        b.write_text("新题", encoding="utf-8")
        self.put("01-机器学习/c.md", "新增")
        result = self.subject()
        self.assertEqual(result["removed"], ["01-机器学习/a.txt"])
        self.assertEqual([r["change"] for r in result["files"]], ["modified", "added"])
        fresh = extract(self.root, "ml", result)
        self.assertEqual(fresh["summary"]["reused"], 0)
        self.assertNotEqual(first["b.txt"]["cache"], fresh["files"][0]["cache"])
        with patch("question_bank.scanner._blocks", side_effect=AssertionError("不应重新解析")):
            self.assertTrue(all(r["reused"] for r in self.index().values()))
        (self.root / fresh["files"][0]["cache"]).write_text("{", encoding="utf-8")
        self.assertFalse(self.index()["b.txt"]["reused"])
        self.assertFalse(any(r["reused"] for r in self.index(force=True).values()))
        with patch("question_bank.scanner.VERSION", 200):
            self.assertFalse(any(r["reused"] for r in self.index().values()))

    def test_independent_roots_and_courses(self):
        self.put("01-机器学习/a.txt")
        self.put("02-数学/a.txt")
        courses = scan(self.root, self.config)["subjects"]
        one = extract(self.root, "ml", courses["ml"])
        two = extract(self.root, "数学", courses["数学"])
        self.assertNotEqual(one["files"][0]["cache"], two["files"][0]["cache"])
        self.assertFalse(two["files"][0]["reused"])
        with self.assertRaises(ValueError):
            extract(self.root, "ml", courses["数学"])
        second = self.root.parent / "第二仓库"
        second.mkdir()
        self.assertFalse(scan(second, {})["subjects"])
        self.assertTrue(scan(second, self.config)["subjects"]["ml"]["issues"])

    def test_paths_and_symlinks(self):
        outside = self.root.parent / "外部"
        outside.mkdir()
        (outside / "secret.txt").write_text("private", encoding="utf-8")
        a = self.put("01-机器学习/a.txt")
        for source in [
            "..",
            ".",
            "/tmp",
            "D:\\docs",
            "../外部",
            "01-机器学习/../../外部",
            ".qbank",
            "线上题库",
        ]:
            with self.subTest(source=source), self.assertRaises(ValueError):
                scan(self.root, {"ml": {"source": source}})
        with self.assertRaises(ValueError):
            scan(self.root, {**self.config, "same": {"source": "01-机器学习/习题"}})
        (a.parent / "linked").symlink_to(outside, target_is_directory=True)
        (a.parent / "link.txt").symlink_to(outside / "secret.txt")
        course = self.subject()
        self.assertEqual(len(course["files"]), 1)
        with self.assertRaises(ValueError):
            extract(self.root, "../外部", course)
        course["files"][0]["path"] = "../外部/secret.txt"
        self.assertEqual(extract(self.root, "ml", course)["summary"]["error"], 1)
        a.unlink()
        a.symlink_to(outside / "secret.txt")
        self.assertEqual(self.subject()["files"], [])
        (self.root / ".qbank/manifest.json").unlink()
        (self.root / ".qbank/manifest.json").symlink_to(outside / "secret.txt")
        with self.assertRaises(ValueError):
            self.subject()
        self.assertEqual((outside / "secret.txt").read_text(encoding="utf-8"), "private")

    def test_non_regular_inputs_and_failures(self):
        self.put("01-机器学习/旧.ppt")
        self.put("01-机器学习/课件.rar")
        self.put("01-机器学习/坏.docx")
        self.put("01-机器学习/空白.md", " \n ")
        a = self.put("01-机器学习/试题.txt")
        s = self.subject()
        a.write_text("变化", encoding="utf-8")
        self.assertEqual(extract(self.root, "ml", s)["summary"]["error"], 2)
        found = self.index()
        for name in ("旧.ppt", "课件.rar"):
            self.assertEqual(found[name]["status"], "unsupported")
            self.assertIsNone(found[name]["cache"])
        self.assertEqual(found["坏.docx"]["status"], "error")
        self.assertEqual(found["空白.md"]["status"], "empty")
        self.assertEqual(self.blocks(found["试题.txt"])[0]["text"], "变化")

    def test_raw_blocks(self):
        a = self.put("01-机器学习/试卷.docx")
        d = Document()
        d.add_paragraph("单选题")
        cells = d.add_table(rows=1, cols=2).rows[0].cells
        cells[0].text = "姓名"
        cells[1].text = "学号"
        d.save(a)
        p = PdfWriter()
        p.add_blank_page(width=300, height=500)
        p.write(str(a.parent / "扫描.pdf"))
        self.put("01-机器学习/记.md", "\n".join(["资料"] * 101))
        self.put("01-机器学习/旧.txt").write_bytes("中文例题".encode("gb18030"))
        files = self.index()
        raw = self.blocks(files["试卷.docx"])
        self.assertEqual(raw[0], {"type": "paragraph", "paragraph": 1, "text": "单选题"})
        self.assertEqual(raw[1]["cells"], ["姓名", "学号"])
        self.assertEqual(raw[1]["table"], 1)
        self.assertEqual(self.blocks(files["扫描.pdf"])[0]["page"], 1)
        self.assertIn("OCR", files["扫描.pdf"]["issues"][0])
        self.assertEqual(self.blocks(files["记.md"])[1]["start_line"], 101)
        self.assertEqual(self.blocks(files["旧.txt"])[0]["text"], "中文例题")

    def test_xlsx_and_pptx(self):
        base = self.put("01-机器学习/例.xlsx")
        with ZipFile(base, "w") as z:
            z.writestr(
                "xl/workbook.xml",
                '<book xmlns:r="urn:r"><sheets><sheet name="甲" r:id="a"/></sheets></book>',
            )
            z.writestr(
                "xl/_rels/workbook.xml.rels", '<rels><r Id="a" Target="/xl/worksheets/s1.xml"/></rels>'
            )
            z.writestr("xl/sharedStrings.xml", '<sst xmlns="urn:x"><si><t>题目</t></si></sst>')
            z.writestr(
                "xl/worksheets/s1.xml",
                '<worksheet xmlns="urn:x"><sheetData><row r="2">'
                '<c r="A2" t="s"><v>0</v></c><c r="D2" t="inlineStr"><is><t>答案</t></is></c>'
                '<c r="G2"><f>1+2</f><v>3</v></c></row></sheetData></worksheet>',
            )
        with ZipFile(base.with_suffix(".pptx"), "w") as z:
            z.writestr(
                "ppt/presentation.xml",
                '<doc xmlns:r="urn:r"><sldIdLst><sldId r:id="b"/><sldId r:id="a"/></sldIdLst></doc>',
            )
            z.writestr(
                "ppt/_rels/presentation.xml.rels",
                '<rels><r Id="a" Target="slides/slide1.xml"/><r Id="b" Target="slides/slide2.xml"/></rels>',
            )
            for i in (1, 2):
                z.writestr(f"ppt/slides/slide{i}.xml", f'<slide xmlns="urn:p"><p><t>例{i}</t></p></slide>')
        files = self.index()
        raw = self.blocks(files["例.xlsx"])[0]
        self.assertEqual((raw["sheet"], raw["row"]), ("甲", 2))
        self.assertEqual(raw["cells"], {"A2": "题目", "D2": "答案", "G2": "=1+2"})
        self.assertEqual(self.blocks(files["例.pptx"])[0], {"type": "slide", "slide": 1, "text": "例2"})
