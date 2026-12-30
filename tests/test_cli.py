"""Run the CLI against disposable, independent course repositories."""

import io
import json
import tempfile
import unittest
from contextlib import redirect_stdout
from pathlib import Path
from unittest.mock import patch
from urllib.parse import unquote
from zipfile import ZipFile

from docx import Document

from question_bank.bank import write_book
from question_bank.cli import main
from question_bank.export import HEADERS
from question_bank.validation import read_sheets, read_xlsx


def fill(uid, question, answer):
    return dict(
        id=uid,
        type="填空",
        chapter="01 基础",
        q=question,
        ans=answer,
        basis="原答整理",
        file="习题.txt",
        no=uid,
        sources=[dict(file="答案.txt", no=uid, raw_answer=answer)],
    )


class CliTests(unittest.TestCase):
    def call(self, *args, code=0):
        with redirect_stdout(io.StringIO()) as output:
            result = main(["--root", str(self.root), *args, "--json"])
        self.assertEqual(result, code, (args, output.getvalue()))
        return json.loads(output.getvalue())

    def ingest(self, subject, items):
        path = self.root / ".qbank/work" / subject / "整理.json"
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(items, ensure_ascii=False), encoding="utf-8")
        return self.call("ingest", subject, "--input", str(path))["results"][subject]

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.banks = self.root / "线上题库"
        self.items = {
            "编译原理": [
                fill("F004", "词法分析的输出是____。", "单词序列"),
                fill("F005", "合并产生式 A → a 与 A → b 得____。", "A → a | b"),
            ],
            "数据结构": [fill("F004", "栈遵循____原则。", "后进先出")],
        }
        for i, (name, items) in enumerate(self.items.items(), 1):
            source = self.root / f"{i:02}-{name}"
            source.mkdir()
            for key, file in (("q", "习题.txt"), ("ans", "答案.txt")):
                text = "\n".join(f"{r['id']} {r[key]}" for r in items)
                (source / file).write_text(text, encoding="utf-8")
        self.call("init", "--agent", "codex")
        self.assertCountEqual(self.call("scan")["subjects"], self.items)
        self.assertEqual(self.call("subjects"), {})
        self.assertCountEqual(self.call("scan", "--register")["registered"], self.items)
        (self.banks / "编译原理/config.yaml").write_text(
            "overrides:\n  F004:\n    type: 简答\n    prompt: 词法分析输出什么？\n", encoding="utf-8"
        )
        extracted = self.call("extract", "--all")["results"]
        for name, items in self.items.items():
            self.assertEqual(extracted[name]["summary"]["ok"], 2)
            self.assertTrue((self.root / extracted[name]["index"]).is_file())
            self.assertTrue(self.ingest(name, items)["created"])

    def test_export_isolates_ids_and_preserves_grammar(self):
        for command in ("dedup", "validate"):
            results = self.call(command, "--all")["results"]
            self.assertEqual({s: v["ready"] for s, v in results.items()}, {"编译原理": 2, "数据结构": 1})
        exported = self.call("export", "--all", "--no-pdf")["results"]
        status = self.call("status")
        self.assertFalse(any(self.banks.rglob("*.pdf")))
        index = unquote((self.banks / "题库索引.md").read_text(encoding="utf-8"))
        for name, items in self.items.items():
            dest = self.banks / name / "导出"
            self.assertIn(f"]({name}/导出/阅读版/{name}题库.docx)", index)
            self.assertTrue(all((dest / file).is_file() for file in exported[name]["files"]))
            self.assertEqual(status[name]["ready"], len(items))
            self.assertCountEqual(status[name]["versions"], ["docx", "md", "online"])
            self.assertEqual(status[name]["stale"], [])
            platform = dest / "在线导入版/刷刷题"
            doc = Document(platform / f"{name}题库.docx")
            sheet = platform / f"02-参考题{len(items)}题.xlsx"
            rows = read_sheets(sheet, {"普通模板": HEADERS})["普通模板"]
            self.assertEqual([r["答案"] for r in rows], [r["ans"] for r in items])
            if name == "编译原理":
                self.assertEqual([r["题型(选填)"] for r in rows], ["简答题", "简答题"])
                self.assertEqual(doc.paragraphs[0].text, "1.词法分析输出什么？")
                self.assertIn("答案：A → a | b", [p.text for p in doc.paragraphs])
            else:
                self.assertEqual(rows[0]["题型(选填)"], "填空题")
                self.assertEqual([r.text for r in doc.paragraphs[0].runs if r.underline], ["后进先出"])

    def test_separate_answer_sheet_keeps_question_source_blank(self):
        sources = read_xlsx(self.banks / "数据结构/题库.xlsx")["来源"]
        self.assertEqual(
            {r["来源文件"]: r["原答案内容"] for r in sources}, {"习题.txt": "", "答案.txt": "后进先出"}
        )

    def test_reingest_only_proposes_new_rows(self):
        bank = self.banks / "数据结构/题库.xlsx"
        before = bank.read_bytes()
        original = self.items["数据结构"][0]
        self.assertEqual(self.ingest("数据结构", [original])["unchanged"], ["F004"])
        changed = dict(original, ans="先入后出")
        result = self.ingest("数据结构", [changed])
        self.assertEqual(result["preserved"], [{"id": "F004", "fields": ["答案"]}])
        self.assertIsNone(result["output"])
        extra = fill("F006", "普通队列遵循____原则。", "先进先出")
        for key, file in (("q", "习题.txt"), ("ans", "答案.txt")):
            with (self.root / "02-数据结构" / file).open("a", encoding="utf-8") as stream:
                stream.write("\nF006 " + extra[key])
        candidate = self.root / self.ingest("数据结构", [changed, extra])["output"]
        self.assertEqual(candidate, self.root / ".qbank/work/数据结构/候选合并.xlsx")
        self.assertEqual([r["答案"] for r in read_xlsx(candidate)["题目"]], ["后进先出", "先进先出"])
        report = self.call("validate", "数据结构", "--book", str(candidate))
        self.assertEqual(report["results"]["数据结构"]["ready"], 2)
        self.assertEqual(bank.read_bytes(), before)

    def test_bad_course_does_not_block_later_exports(self):
        path = self.banks / "编译原理/题库.xlsx"
        book = read_xlsx(path)
        book["题目"][0]["答案"] = ""
        write_book(path, book)
        for command in [("validate", "--all"), ("export", "--all", "--no-pdf")]:
            report = self.call(*command, code=1)
            self.assertEqual(set(report["errors"]), {"编译原理"})
            self.assertIn("F004", report["errors"]["编译原理"])
            self.assertEqual(report["results"]["数据结构"]["ready"], 1)
        self.assertFalse((self.banks / "编译原理/导出").exists())
        self.assertTrue((self.banks / "数据结构/导出/阅读版/数据结构题库.docx").is_file())
        self.assertTrue(self.call("status")["编译原理"]["error"])

    def test_changed_evidence_does_not_mutate_original(self):
        item = self.items["数据结构"][0]
        changed = dict(item, sources=[dict(item["sources"][0], note="新增了页码")])
        result = self.ingest("数据结构", [changed])
        self.assertEqual(result["source_updates"][0]["change"], "modified")
        self.assertIsNone(result["output"])
        self.assertFalse(read_xlsx(self.banks / "数据结构/题库.xlsx")["来源"][1]["说明"])

    def test_change_configuration_marks_exports_stale(self):
        self.call("export", "数据结构", "--online")
        config = self.banks / "数据结构/config.yaml"
        config.write_text("sample_size: 2\n", encoding="utf-8")
        self.assertEqual(self.call("status")["数据结构"]["stale"], ["online"])

    def test_blank_template_is_exclusive(self):
        path = self.root / "blank.xlsx"
        self.call("template", str(path))
        self.assertEqual(read_xlsx(path), {"题目": [], "来源": [], "冲突记录": []})
        self.call("template", str(path), code=1)

    def assert_archives(self, paths, expected):
        self.assertCountEqual(paths, [str(p) for p in expected])
        for path, members in expected.items():
            with self.subTest(archive=path), ZipFile(path) as archive:
                self.assertIsNone(archive.testzip())
                self.assertCountEqual(archive.namelist(), list(members))
                for member, source in members.items():
                    self.assertEqual(archive.read(member), source.read_bytes(), member)

    def assert_packages(self, report, groups, *, out=None, pdf=False, trial_size=None):
        combined = {}
        for name, result in report["results"].items():
            dest = out / name if out else self.banks / name / "导出"
            platform = dest / "在线导入版/刷刷题"
            total = len(self.items[name])
            trial = trial_size or total
            extensions = ["md", "docx", "pdf"] if pdf else ["md", "docx"]
            excel = f"02-参考题{total}题.xlsx"
            entries = {
                "阅读版": {f"{name}题库.{ext}": dest / f"阅读版/{name}题库.{ext}" for ext in extensions},
                "正式导入-Word": {f"{name}-{total}题.docx": platform / f"{name}题库.docx"},
                "正式导入-Excel": {f"{name}-{excel}": platform / excel},
                "临时库试导": {
                    f"{name}-试导{trial}题.docx": platform / f"试导/{name}试导.docx",
                    f"{name}-试导{trial}题.xlsx": platform / f"00-试导{trial}题.xlsx",
                },
            }
            expected = {dest / f"打包/{name}-{group}.zip": entries[group] for group in groups}
            self.assert_archives(result["archives"], expected)
            for group in groups:
                target = (
                    "阅读版合集/全部学科-阅读版.zip" if group == "阅读版" else f"刷刷题导入包/{group}.zip"
                )
                combined.setdefault((out or self.banks) / target, {}).update(entries[group])
        complete = report["results"].keys() == self.items.keys()
        self.assert_archives(report["archives"], combined if complete else {})

    def test_archives_exclude_stale_files_and_separate_trials(self):
        with (self.banks / "编译原理/config.yaml").open("a", encoding="utf-8") as config:
            config.write("trial_ids: [F005]\n")
        dest = self.banks / "编译原理/导出"
        for old in ("阅读版/编译原理题库.pdf", "在线导入版/刷刷题/02-参考题99题.xlsx"):
            (dest / old).parent.mkdir(parents=True, exist_ok=True)
            (dest / old).write_bytes(b"stale")
        report = self.call("export", "--all", "--no-pdf")
        self.assert_packages(
            report, ["阅读版", "正式导入-Word", "正式导入-Excel", "临时库试导"], trial_size=1
        )
        # Exercise the PDF packaging branch without requiring LibreOffice on CI.
        with patch("question_bank.export.write_pdf", side_effect=lambda _, p: p.write_bytes(b"%PDF-")):
            reading = self.call("export", "编译原理", "--reading")
        self.assert_packages(reading, ["阅读版"], pdf=True)
        online = self.call("export", "编译原理", "--online")
        self.assert_packages(online, ["正式导入-Word", "正式导入-Excel", "临时库试导"], trial_size=1)

    def test_archives_respect_out_and_disabled_trials(self):
        out = self.root / "单独 导出"
        before = self.call("status")
        reading = self.call("export", "--all", "--reading", "--no-pdf", "--out", str(out))
        self.assert_packages(reading, ["阅读版"], out=out)
        for name in self.items:
            with (self.banks / name / "config.yaml").open("a", encoding="utf-8") as config:
                config.write("trial_ids: []\n")
        online = self.call("export", "--all", "--online", "--out", str(out))
        self.assert_packages(online, ["正式导入-Word", "正式导入-Excel"], out=out)
        self.assertFalse(any(out.rglob("*试导*.zip")))
        self.assertFalse(any(self.banks.rglob("*.zip")))
        self.assertEqual(self.call("status"), before)

    def test_disabling_trials_hides_previous_trial_links_and_removes_old_trial_zips(self):
        self.call("export", "--all", "--online")
        self.assertEqual(len(list(self.banks.rglob("*试导*.zip"))), 3)
        for name in self.items:
            with (self.banks / name / "config.yaml").open("a", encoding="utf-8") as config:
                config.write("trial_ids: []\n")
        report = self.call("export", "--all", "--platform", "shuashuati")
        self.assert_packages(report, ["正式导入-Word", "正式导入-Excel"])
        self.assertFalse(any(self.banks.rglob("*试导*.zip")))
        index = unquote((self.banks / "题库索引.md").read_text(encoding="utf-8"))
        self.assertNotIn("试导.docx", index)
        self.assertNotIn("试导.zip", index)

    def test_protect_export_inputs_and_linked_directories(self):
        link = self.root / "链接"
        link.symlink_to(self.root / "01-编译原理", target_is_directory=True)
        for out in (self.root, self.banks, self.root / "01-编译原理/习题", link):
            self.call("export", "--all", "--online", "--out", str(out), code=1)
        self.assertFalse(any(self.root.rglob("*.zip")))

    def test_partial_failure_keeps_previous_combined_archives(self):
        first = self.call("export", "--all", "--no-pdf")
        previous = {Path(path): Path(path).read_bytes() for path in first["archives"]}
        self.assertEqual(len(previous), 4)
        (self.banks / "编译原理/题库.xlsx").write_bytes(b"corrupt")
        report = self.call("export", "--all", "--no-pdf", code=1)
        self.assertEqual(set(report["errors"]), {"编译原理"})
        self.assertEqual(set(report["results"]), {"数据结构"})
        self.assert_packages(report, ["阅读版", "正式导入-Word", "正式导入-Excel", "临时库试导"])
        for path, data in previous.items():
            self.assertEqual(path.read_bytes(), data)
