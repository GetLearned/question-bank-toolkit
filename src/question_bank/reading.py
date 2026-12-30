"""统一题干、选项和答案格式。阅读版 Word 和 Markdown 共用题目与索引。"""

from __future__ import annotations

import html
import re


def question_stem(kind, text):
    """只规范题型标记。保留否定词、公式、代码和题干内部的括号。"""
    if kind == "单选":
        if re.search(r"（\s*）", text):
            return re.sub(r"（\s*）", "（　）", text)
        # Preserve '?' in a regex or code fragment. Only drop an ASCII question
        # mark used as Chinese sentence punctuation.
        return re.sub(r"？$|(?<=[一-龥])\?$", "", text).rstrip() + "（　）"
    if kind == "名词解释" and not text.startswith("请解释名词「"):
        return f"请解释名词「{text}」。"
    return text


def options(r):
    return [f"{chr(65 + i)}. {s}" for i, s in enumerate(r["opts"])]


def answer(r):
    return options(r)[ord(r["ans"]) - 65] if r["opts"] else r["ans"]


def source(r):
    def shorten(value):
        for original, alias in r.get("source_aliases", {}).items():
            value = value.replace(original, alias)
        return value

    names = "、".join(map(shorten, r["sources"]))
    return names + ("　" + r["basis"] if r["basis"] else "")


def group_rows(rows):
    groups = {}
    for r in rows:
        groups.setdefault(r["type"], {}).setdefault(r["chapter"], []).append(r)
    return groups


def index_rows(groups):
    """每个单元格都包含显示文字和可选的目标题号。"""
    chapters = sorted({ch for sections in groups.values() for ch in sections})
    yield [(label, None) for label in ["章节", *groups, "合计"]]
    totals = [0] * len(groups)
    for chapter in chapters:
        cells = [(chapter, None)]
        count = 0
        for i, sections in enumerate(groups.values()):
            items = sections.get(chapter, [])
            count += len(items)
            totals[i] += len(items)
            cells.append((str(len(items)), items[0]["id"]) if items else ("—", None))
        yield cells + [(str(count), None)]
    yield [(str(value), None) for value in ["合计", *totals, sum(totals)]]


def ordinal(i):
    labels = "一二三四五六七八九十"
    return labels[i] if i < len(labels) else str(i + 1)


def sections(groups):
    for i, (kind, chapters) in enumerate(groups.items()):
        label = kind if kind.endswith(("题", "解释")) else kind + "题"
        count = sum(len(items) for items in chapters.values())
        yield (
            f"{ordinal(i)}、{label}（{count} 题）",
            [(f"{ch}（{len(chapters[ch])} 题）", chapters[ch]) for ch in sorted(chapters)],
        )


def split_code(text):
    return re.split(r"(?m)\n(?=import |from \w+ import |def \w+\()", text, maxsplit=1)


def write_markdown(rows, dest):
    def inline(s):
        s = html.escape(s, quote=False)
        return re.sub(r"[*`~\\]|_{2,}|\[|\]", lambda m: "".join("\\" + c for c in m[0]), s)

    def body(s):
        parts = split_code(s)
        text = inline(parts[0]).replace("\n", "  \n")
        if len(parts) == 2:
            text += "\n\n```python\n" + parts[1] + "\n```"
        return text

    def choice(line):
        value = line[3:]
        if re.match(r"^(?:df[. \[]|np\.|del df |b=a|\[)", value) and "`" not in value:
            return line[:3] + "`" + value + "`"
        return inline(line)

    def grid(cells):
        return "| " + " | ".join(cells) + " |"

    groups = group_rows(rows)
    lines = [
        f"# {dest.stem}",
        "",
        '<a id="contents"></a>',
        "",
        "## 章节索引",
        "",
        f"共 {len(rows)} 题。点击题数跳到对应章节，作答后展开答案。",
        "",
    ]
    table = list(index_rows(groups))
    for i, cells in enumerate(table):
        values = [f"[{text}](#{uid})" if uid else inline(text) for text, uid in cells]
        if i == len(table) - 1:
            values = ["**" + v + "**" for v in values]
        lines.append(grid(values))
        if not i:
            lines.append(grid([":---"] + ["---:"] * (len(cells) - 1)))
    lines.append("")
    for title, chapters in sections(groups):
        lines.extend([f"## {title}", ""])
        for chapter, items in chapters:
            lines.extend([f"### {chapter}", ""])
            for r in items:
                uid = r["id"]
                lines.extend([f'<a id="{uid}"></a>', "", f"**{uid}**　{body(r['q'])}", ""])
                if r["opts"]:
                    lines.extend(["- " + choice(opt) for opt in options(r)] + [""])
                content = choice(answer(r)) if r["opts"] else body(answer(r))
                lines.extend(["<details>", "<summary>查看答案</summary>", "", "**答案**　" + content, ""])
                if r["why"]:
                    lines.extend(["**解析**　" + body(r["why"]), ""])
                lines.extend(["> **来源**　" + inline(source(r)), "", "</details>", ""])
            lines.extend(["[返回章节索引](#contents)", ""])
    dest.write_text("\n".join(lines), encoding="utf-8")


def write_reader(rows, pending, path, *, subject=""):
    """排版完整题库或单独的非选择题校对册，使用相同的段落样式。"""
    import docx
    from docx.enum.style import WD_STYLE_TYPE
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Mm, Pt, RGBColor

    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(22)
    sec.top_margin = sec.bottom_margin = Mm(19)
    sec.header_distance = sec.footer_distance = Mm(10)
    for node in sec._sectPr.xpath("./w:docGrid"):
        sec._sectPr.remove(node)
    ink, grey, teal = "172D3D", "43586A", "00655E"
    title = path.stem.removeprefix("03-")
    if title == "非选择题参考册":
        title = subject + "非选择题参考册"
    doc.core_properties.title = title
    doc.core_properties.author = ""
    doc.core_properties.comments = ""

    def style(name, size, color=ink, bold=False, before=0, after=3, keep=False, label=False):
        styles = doc.styles
        s = styles[name] if name in styles else styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if name != "Normal":
            s.base_style = styles["Normal"]
        s.font.name = "Times New Roman"
        s.font.size = Pt(size)
        s.font.bold = bold
        s.font.color.rgb = RGBColor.from_string(color)
        f = s.element.rPr.rFonts
        for key in list(f.attrib):
            if "theme" in key.lower():
                del f.attrib[key]
        f.set(qn("w:eastAsia"), "黑体" if bold else "宋体")
        for b in s.element.xpath("./w:pPr/w:pBdr"):
            b.getparent().remove(b)
        fmt = s.paragraph_format
        fmt.space_before, fmt.space_after = Pt(before), Pt(after)
        fmt.line_spacing = 1.12
        fmt.keep_together = True
        fmt.keep_with_next = keep
        fmt.widow_control = True
        if label:
            fmt.left_indent = Mm(13)
            fmt.first_line_indent = Mm(-13)
            fmt.tab_stops.add_tab_stop(Mm(13))
        return s

    style("Normal", 11.5)
    style("Title", 19, "000000", True, after=6, keep=True)
    style("Heading 1", 16, "000000", True, before=13, after=5, keep=True)
    style("Heading 2", 13, "000000", True, before=8, after=4, keep=True)
    style("Lead", 10.5, grey, after=6, keep=True)
    style("Grid text", 10, after=0)
    style("Prompt", 12, ink, True, before=8, after=3, keep=True, label=True)
    opt = style("Option", 11.5, after=1, keep=True)
    opt.paragraph_format.left_indent = Mm(19)
    opt.paragraph_format.first_line_indent = Mm(-6)
    style("Response", 11.5, before=2, keep=True, label=True)
    style("Solution", 10.5, grey, keep=True, label=True)
    style("Source", 9.5, grey, after=4, label=True)
    code_style = style("Code sample", 10.5, keep=True)
    code_style.font.name = "Courier New"
    code_style.paragraph_format.left_indent = Mm(13)
    style("Running", 10, grey, after=0)
    footer = sec.footer.paragraphs[0]
    footer.style = "Running"
    footer.paragraph_format.tab_stops.add_tab_stop(Mm(166), WD_TAB_ALIGNMENT.RIGHT)
    footer.add_run(title + "\t")
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    footer._p.append(field)

    groups = group_rows(rows)
    doc.add_paragraph(title, "Title")
    extra = f"。附录另列 {len(pending)} 道待复核题" if pending else ""
    doc.add_paragraph(f"共 {len(rows)} 题{extra}。点击表中题数可跳到对应章节。", "Lead")
    doc.add_paragraph("每题末尾列出来源。标注为“校订参考”或“补充参考”的答案，建议对照课件复核。", "Lead")
    matrix = list(index_rows(groups))
    grid = doc.add_table(rows=len(matrix), cols=len(matrix[0]))
    grid.autofit = False
    widths = [48] + [21 if t == "名词解释" else 14 for t in groups] + [13]
    widths[0] += 166 - sum(widths)
    for col, width in zip(grid.columns, widths):
        col.width = Mm(width)
    targets = {}
    for i, cells in enumerate(matrix):
        tr = grid.rows[i]
        tr.height = Mm(7.4)
        special = i in (0, len(matrix) - 1)
        if not i:
            tr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
        for j, (cell, value) in enumerate(zip(tr.cells, cells)):
            text, uid = value
            cell.width = Mm(widths[j])
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if special or (i % 2 == 0):
                shade = OxmlElement("w:shd")
                shade.set(qn("w:fill"), "E1EEF1" if special else "F3F7F8")
                cell._tc.get_or_add_tcPr().append(shade)
            p = cell.paragraphs[0]
            p.style = "Grid text"
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if j else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(text)
            run.bold = special or j == len(cells) - 1
            if uid:
                targets[uid] = len(targets) + 1
                link = OxmlElement("w:hyperlink")
                link.set(qn("w:anchor"), "Q_" + uid)
                run.font.color.rgb = RGBColor.from_string(teal)
                run.underline = True
                link.append(run._r)
                p._p.append(link)

    def line(tag, text, name, color):
        p = doc.add_paragraph(style=name)
        run = p.add_run(tag)
        run.bold = True
        run.font.color.rgb = RGBColor.from_string(color)
        p.add_run("\t" + text)
        return p

    def add_item(r, waiting=False):
        uid = r["id"]
        p = line(uid, r["q"], "Prompt", teal)
        # 较长的题干提前折行，避免只把答题括号留在下一行。
        units = sum(1 if c.isascii() else 2 for c in r["q"])
        if r["type"] in ("单选", "填空") and units >= 70:
            p.paragraph_format.right_indent = Pt(100 if units < 96 else 54)
        if uid in targets:
            start = OxmlElement("w:bookmarkStart")
            start.set(qn("w:id"), str(targets[uid]))
            start.set(qn("w:name"), "Q_" + uid)
            p._p.insert(1, start)
            end = OxmlElement("w:bookmarkEnd")
            end.set(qn("w:id"), str(targets[uid]))
            p._p.append(end)
        for value in options(r):
            doc.add_paragraph(value, "Option")
        parts = split_code(answer(r) if not waiting else r["ans"])
        if parts[0]:
            line("已知" if waiting else "答案", parts[0], "Response", teal)
        if len(parts) == 2:
            doc.add_paragraph(parts[1], "Code sample")
        if r["why"]:
            line("解析", r["why"], "Solution", grey)
        if waiting:
            line("待补", r["flag"], "Solution", "914B12")
        last = line("来源", source(r), "Source", grey)
        # 末尾两道短题放在一起，避免最后一页只剩一道孤题。
        if not pending and len(rows) >= 2 and r is rows[-2] and rows[-1]["chapter"] == r["chapter"]:
            if sum(len(x["q"] + x["ans"] + x["why"]) for x in rows[-2:]) < 550:
                last.paragraph_format.keep_with_next = True

    for label, chapters in sections(groups):
        doc.add_heading(label, 1)
        for chapter, items in chapters:
            doc.add_heading(chapter, 2)
            for r in items:
                add_item(r)
    if pending:
        doc.add_heading("附录　待复核题", 1)
        for r in pending:
            add_item(r, True)

    doc.save(path)
    saved = docx.Document(path)
    prompts = [p.text for p in saved.paragraphs if p.style.name == "Prompt"]
    if prompts != [r["id"] + "\t" + r["q"] for r in rows + pending]:
        raise ValueError(f"{path.name} 题号或题干不一致")
    print("生成", path.name, "正式题", len(rows), "待复核", len(pending))
    return path
