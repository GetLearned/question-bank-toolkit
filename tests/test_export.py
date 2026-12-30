import os
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from question_bank import export
from question_bank.export import changes, platform_files, platform_row
from question_bank.reading import question_stem
from question_bank.upload import verify_upload
from question_bank.validation import read_xlsx, validate


class ExportTests(unittest.TestCase):
    def setUp(self):
        self.item = dict(
            题号="S001",
            状态="可导入",
            题型="单选",
            章节="03 分类算法",
            题干="哪项是分类算法？",
            答案="KNN",
            选项A="KNN",
            选项B="K-Means",
            选项C="PCA",
            选项D="线性回归",
            解析="KNN 可按邻居投票分类。",
            答案依据="原答整理",
            备注="",
        )
        self.source = dict(
            题号="S001",
            来源文件="复习题.pdf",
            原题号="单选1",
            关系="主来源",
            原答案标记="A",
            原答案内容="KNN",
            **{
                "来源题干（整理）": self.item["题干"],
                "来源选项（原序）": "A. KNN\nB. K-Means\nC. PCA\nD. 线性回归",
            },
        )
        self.book = {"题目": [self.item], "来源": [self.source], "冲突记录": []}

    def test_reject_duplicate_or_invalid_id(self):
        for uid in ("S001", "1", "S 02"):
            with self.subTest(uid=uid), self.assertRaisesRegex(ValueError, "题号"):
                self.book["题目"][1:] = [dict(self.item, 题号=uid, 状态="停用")]
                validate(self.book)

    def test_answer_tracks_shuffled_options(self):
        self.item.update(选项A="PCA", 选项C="KNN")
        rows, _ = validate(self.book)
        self.assertEqual(rows[0]["ans"], "C")
        self.item["答案"] = "A"
        with self.assertRaisesRegex(ValueError, "匹配"):
            validate(self.book)

    def test_duplicate_or_conflict_ignores_order_and_spacing(self):
        other = dict(self.item, 题号="S002", 题干="哪项是 分类算法?", 选项A="PCA", 选项C="KNN")
        self.book["题目"].append(other)
        self.book["来源"].append(dict(self.source, 题号="S002", 原题号="单选2"))
        for answer, problem in [("KNN", "重复题"), ("PCA", "同题异答")]:
            other["答案"] = answer
            with self.subTest(answer=answer), self.assertRaisesRegex(ValueError, problem):
                validate(self.book)

    def test_requires_one_primary_source_and_unique_origin(self):
        for sources, problem in [
            ([], "缺少主来源"),
            ([self.source, dict(self.source, 原题号="单选2")], "多个主来源"),
            ([self.source, dict(self.source, 关系="合并来源")], "来源编号重复"),
        ]:
            self.book["来源"] = sources
            with self.subTest(problem=problem), self.assertRaisesRegex(ValueError, problem):
                validate(self.book)

    def test_source_conflict_requires_review(self):
        self.book["来源"].append(
            dict(self.source, 原题号="单选2", 关系="合并来源", 原答案标记="C", 原答案内容="PCA")
        )
        with self.assertRaisesRegex(ValueError, "答案冲突"):
            validate(self.book)
        self.book["冲突记录"].append(dict(题号="S001", 事项="版本冲突", 处理结果="已处理"))
        rows, _ = validate(self.book)
        self.assertEqual(len(rows[0]["sources"]), 2)

    def test_quarantine_and_retirement(self):
        self.book["题目"].append(
            dict(self.item, 题号="S002", 题干="信息不足", 状态="待复核", 答案="", 备注="缺数据")
        )
        self.book["来源"].append(dict(self.source, 题号="S002", 原题号="单选2"))
        self.book["冲突记录"].append(dict(题号="S002", 事项="缺数据", 处理结果="待复核"))
        rows, _ = validate(self.book)
        self.assertEqual([r["id"] for r in rows if r["status"] == "可导入"], ["S001"])
        self.book["题目"][1].update(状态="可导入", 答案="KNN")
        with self.assertRaisesRegex(ValueError, "冲突记录"):
            validate(self.book)
        self.book["题目"][1]["状态"] = "停用"
        self.assertEqual([r["id"] for r in validate(self.book)[0]], ["S001"])

    def test_fill_requires_one_answer_per_blank(self):
        self.item.update(
            题号="F001",
            状态="参考",
            题型="填空",
            题干="____和____。",
            选项A="",
            选项B="",
            选项C="",
            选项D="",
            答案="准确率；召回率",
        )
        self.source.update(题号="F001", 原题号="填空1", 原答案标记="", 原答案内容="")
        self.assertEqual(validate(self.book)[0][0]["ans"], "准确率；召回率")
        self.assertEqual(platform_row(validate(self.book)[0][0])[13], "准确率|召回率")
        for answer in ("准确率", "准确率；", "；召回率", "准确率|召回率"):
            self.item["答案"] = answer
            with self.subTest(answer=answer), self.assertRaisesRegex(ValueError, "空位数"):
                validate(self.book)

    def test_platform_groups_and_native_answers(self):
        single = validate(self.book)[0][0]
        judge = dict(single, id="J049", type="判断", opts=["正确", "错误"], ans="B")
        fill = dict(single, id="F004", type="填空", status="参考", q="____、____", opts=[], ans="甲；乙")
        pending = dict(single, id="S023", status="待复核")
        fill["upload_prompt"] = "举出两项。"
        trial, choices, refs = platform_files([single, judge, fill, pending], ["J049", "S023"])
        self.assertEqual(trial[1], [choices[1][1]])
        self.assertEqual([r[13] for r in choices[1]], ["A", "错误"])
        self.assertFalse(any(choices[1][1][3:13]))
        self.assertEqual(refs[1][0][1], "简答题")
        self.assertEqual(refs[1][0][16], "填空 F004")
        self.assertEqual(len(refs[1][0]), 18)

    def test_upload_four_question_formats(self):
        import docx

        self.item.update(选项A="PCA", 选项C="KNN")
        single = validate(self.book)[0][0]
        judge = dict(
            single, id="J049", type="判断", q="KNN 属于无监督学习。", opts=["正确", "错误"], ans="B", why=""
        )
        fill = dict(
            single,
            id="F008",
            type="填空",
            status="参考",
            opts=[],
            why="",
            q="精确率为____，召回率为____。",
            ans="TP/(TP+FP)；TP/(TP+FN)",
        )
        essay = dict(fill, id="D001", type="简答", q="列举两种距离。", ans="1.欧氏距离\n2.曼哈顿距离")
        records = [platform_row(r) for r in (single, judge, fill, essay)]
        with TemporaryDirectory() as directory:
            path = Path(directory) / "导入.docx"
            export.write_upload(path, records)
            doc = docx.Document(path)
            self.assertEqual(
                [p.text for p in doc.paragraphs],
                [
                    "1.哪项是分类算法（　）",
                    "A.PCA",
                    "B.K-Means",
                    "C.KNN",
                    "D.线性回归",
                    "答案：C",
                    "解析：KNN 可按邻居投票分类。",
                    "2.KNN 属于无监督学习。（错误）",
                    "3.精确率为TP/(TP+FP)，召回率为TP/(TP+FN)。",
                    "4.列举两种距离。",
                    "答案：1.欧氏距离\n2.曼哈顿距离",
                ],
            )
            underlined = [r for p in doc.paragraphs for r in p.runs if r.underline]
            self.assertEqual([r.text for r in underlined], ["TP/(TP+FP)", "TP/(TP+FN)"])
            self.assertTrue(all(r.underline is True for r in underlined))
            self.assertFalse(doc.element.xpath(".//w:numPr|.//w:headerReference|.//w:footerReference"))

    def test_upload_manual_fills_become_questions(self):
        import docx

        first = dict(
            validate(self.book)[0][0],
            id="F004",
            type="填空",
            status="参考",
            q="四项分类评价指标包括____、____、____和____。",
            opts=[],
            ans="准确率；精确率；召回率；F1 分数",
            why="",
        )
        second = dict(first, id="F006", q="可先进行____处理，以消除量纲影响。", ans="标准化或归一化")
        with TemporaryDirectory() as directory:
            path = Path(directory) / "问答.docx"
            first["upload_prompt"] = "四项分类评价指标有哪些？"
            second["upload_prompt"] = "可先进行哪种处理，以消除量纲影响？"
            export.write_upload(path, [platform_row(first), platform_row(second)])
            self.assertEqual(
                [p.text for p in docx.Document(path).paragraphs],
                [
                    "1.四项分类评价指标有哪些？",
                    "答案：准确率；精确率；召回率；F1 分数",
                    "2.可先进行哪种处理，以消除量纲影响？",
                    "答案：标准化或归一化",
                ],
            )

    def test_verify_upload_rejects_changed_text_or_lost_underline(self):
        import docx

        fill = dict(
            validate(self.book)[0][0],
            id="F008",
            type="填空",
            status="参考",
            q="TP/(TP+FP) 是____。",
            opts=[],
            ans="精确率",
            why="",
        )
        records = [platform_row(fill)]
        with TemporaryDirectory() as directory:
            path = Path(directory) / "原件.docx"
            export.write_upload(path, records)
            for attr, value in (("text", "召回率"), ("underline", False)):
                with self.subTest(attr=attr):
                    doc = docx.Document(path)
                    answer = next(r for r in doc.paragraphs[0].runs if r.underline)
                    setattr(answer, attr, value)
                    altered = path.with_name("改动.docx")
                    doc.save(altered)
                    with self.assertRaises(ValueError):
                        verify_upload(altered, records)

    def test_publication_diff(self):
        item = validate(self.book)[0][0]
        old = platform_row(item)
        new = platform_row(dict(item, ans="C", why="答案更正"))
        self.assertEqual(changes({"S001": old}, {"S001": old}), ([], [], {}))
        self.assertEqual(
            changes({"S001": old, "S002": old}, {"S001": new, "S003": old}),
            (["S003"], ["S002"], {"S001": ["答案", "解析"]}),
        )

    def test_unified_question_markers(self):
        for ending in ("？", "?", "（）", "（ ）", "（　）"):
            text = "调用 df.head() 的结果是" + ending
            self.assertEqual(question_stem("单选", text), "调用 df.head() 的结果是（　）")
        self.assertEqual(question_stem("填空", "共____行。"), "共____行。")
        term = question_stem("名词解释", "训练集")
        self.assertEqual(question_stem("名词解释", term), "请解释名词「训练集」。")

    def test_reading_formats_and_platform_align(self):
        import docx

        self.book["题目"].append(
            dict(
                self.item,
                题号="N001",
                题型="名词解释",
                状态="参考",
                题干="训练集",
                选项A="",
                选项B="",
                选项C="",
                选项D="",
                答案="拟合模型的数据。",
                解析="",
            )
        )
        self.book["来源"].append(dict(self.source, 题号="N001", 原题号="名词1"))
        rows, _ = validate(self.book)
        with TemporaryDirectory() as directory:
            root = Path(directory)
            word = export.write_reader(rows, [], root / "机器学习题库.docx")
            export.write_markdown(rows, root / "机器学习题库.md")
            md = (root / "机器学习题库.md").read_text(encoding="utf-8")
            doc = docx.Document(word)
            for r in rows:
                prompt = platform_row(r)[2]
                self.assertIn(f"**{r['id']}**　{prompt}", md)
                self.assertIn(f"{r['id']}\t{prompt}", [p.text for p in doc.paragraphs])
            self.assertIn("**答案**　A. KNN", md)
            answers = [p.text for p in doc.paragraphs if p.style.name == "Response"]
            self.assertEqual(answers, ["答案\tA. KNN", "答案\t拟合模型的数据。"])
            self.assertEqual(md.count("**解析**"), 1)
            self.assertEqual(md.count("**来源**"), 2)
            self.assertEqual(md.count("<summary>查看答案</summary>"), 2)

    def test_platform_workbook_preserves_text(self):
        item = validate(self.book)[0][0]
        item.update(q="=SUM(1,2)", opts=["003", "正确", "https://example.org", "错误"])
        row = platform_row(item)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "试导 1题.xlsx"
            export.write_platform_sheet(path, [row])
            result = export.read_sheets(path, {"普通模板": export.HEADERS})["普通模板"][0]
            self.assertEqual(list(result), export.HEADERS)
            self.assertEqual(list(result.values()), [v or "" for v in row])
            with ZipFile(path) as z:
                self.assertNotIn(b"<hyperlink", z.read("xl/worksheets/sheet1.xml"))

    def test_skip_broken_office_wrapper(self):
        with TemporaryDirectory() as directory:
            for index, script in enumerate(("exit 1", "echo LibreOffice")):
                path = Path(directory) / str(index) / "soffice"
                path.parent.mkdir()
                path.write_text("#!/bin/sh\n" + script + "\n", encoding="utf-8")
                path.chmod(0o755)
            search = os.pathsep.join(str(Path(directory) / i) for i in ("0", "1"))
            with patch.dict(os.environ, {"PATH": search, "SOFFICE": ""}):
                self.assertEqual(export.find_office(), str(path))
                os.environ["SOFFICE"] = str(Path(directory) / "0/soffice")
                with self.assertRaisesRegex(RuntimeError, "SOFFICE"):
                    export.find_office()

    def test_reject_cached_formula_in_xlsx(self):
        data = BytesIO()
        with ZipFile(data, "w") as z:
            z.writestr(
                "xl/workbook.xml", '<workbook xmlns:r="urn:r"><sheet name="题目" r:id="a"/></workbook>'
            )
            z.writestr("xl/_rels/workbook.xml.rels", '<rels><rel Id="a" Target="a.xml"/></rels>')
            z.writestr(
                "xl/a.xml", '<s><sheetData><row><c r="A1"><f>1+1</f><v>2</v></c></row></sheetData></s>'
            )
        with self.assertRaisesRegex(ValueError, "公式"):
            read_xlsx(data)
