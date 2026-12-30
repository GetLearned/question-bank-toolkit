"""刷刷题普通 Word 模板。与平台 Excel 共用记录，不在上传文档里加入审核信息。"""

from __future__ import annotations

from pathlib import Path


def _paragraphs(number, row):
    """每段由 (文字, 是否为填空答案) 组成。多行答案在同一段内换行。"""
    kind, title = row[1:3]
    answer, explanation, uid = row[13], row[14], row[16].split()[-1]
    if kind == "简答题" and "____" in title:
        raise ValueError(f"{uid} 简答题仍有填空标记，请在学科配置中提供明确的问句")
    prompt = f"{number}.{title}"
    lines = [[(prompt, False)]]
    if kind == "单选题":
        for label, option in zip("ABCDEFGHIJ", row[3:13]):
            if option:
                lines.append([(f"{label}.{option}", False)])
        lines.append([("答案：" + answer, False)])
    elif kind == "判断题":
        if answer not in ("正确", "错误"):
            raise ValueError(f"{uid} 判断题答案应为正确或错误")
        lines[0] = [(f"{prompt}（{answer}）", False)]
    elif kind == "填空题":
        parts, keys = prompt.split("____"), answer.split("|")
        if len(parts) != len(keys) + 1 or not all(key.strip() for key in keys):
            raise ValueError(f"{uid} 填空题空位与答案不匹配")
        line = [(parts[0], False)]
        for key, tail in zip(keys, parts[1:]):
            line.append((key, True))
            if tail:
                line.append((tail, False))
        lines[0] = line
    elif kind == "简答题":
        lines.append([("答案：" + answer, False)])
    else:
        raise ValueError(f"{uid} 不支持的 Word 导入题型 {kind}")
    if explanation:
        lines.append([("解析：" + explanation, False)])
    return lines


def verify_upload(path: Path, records):
    """回读每段文字及下划线位置，拒绝额外段落、自动编号及表格。"""
    from docx import Document

    doc = Document(path)
    if doc.tables or doc.element.body.xpath(".//w:numPr | .//w:drawing | .//w:fldSimple"):
        raise ValueError(f"{path.name} 含非文本导入内容")
    paragraphs = iter(doc.paragraphs)
    for number, row in enumerate(records, 1):
        for expected in _paragraphs(number, row):
            p = next(paragraphs, None)
            if p is None or [(r.text, bool(r.underline)) for r in p.runs] != expected:
                raise ValueError(f"{path.name} 第 {number} 题 {row[16]} 内容或下划线回读不一致")
    if next(paragraphs, None) is not None:
        raise ValueError(f"{path.name} 有多余段落")


def write_upload(path: Path, records):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor

    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Mm(210), Mm(297)
    section.left_margin = section.right_margin = Mm(22)
    section.top_margin = section.bottom_margin = Mm(19)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    style.font.size = Pt(11.5)
    style.font.color.rgb = RGBColor(0, 0, 0)
    fmt = style.paragraph_format
    fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
    fmt.line_spacing = 1.15
    fmt.space_after = Pt(2)
    fmt.keep_together = True
    for number, row in enumerate(records, 1):
        lines = _paragraphs(number, row)
        for index, line in enumerate(lines):
            p = doc.add_paragraph()
            p.paragraph_format.keep_with_next = index < len(lines) - 1
            if index == 0 and number > 1:
                p.paragraph_format.space_before = Pt(8)
            for text, underline in line:
                run = p.add_run(text)
                if underline:
                    run.underline = True

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    verify_upload(path, records)
