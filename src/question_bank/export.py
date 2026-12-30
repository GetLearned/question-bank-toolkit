"""Build reading copies and Shuashuati imports from the same validated records."""

from __future__ import annotations

import math
import os
import re
import shutil
import subprocess
import sys
import unicodedata
from collections import Counter
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as XML
from zipfile import ZipFile

from .bundles import EXCEL, READING, TRIAL, WORD, Bundles
from .reading import write_markdown, write_reader
from .upload import write_upload
from .validation import C, F, J, read_sheets

ROOT = Path(__file__).resolve().parent
T = ROOT / "templates" / "shuashuati_模板.docx"
WORDFILES = ["00-试导样本-不重复入库", "01-单选题", "02-判断题-两选一", "03-非选择题参考册"]
HEADERS = [
    "大题题干",
    "题型(选填)",
    "题目/题干/小题题干",
    *["选项" + c for c in "ABCDEFGHIJ"],
    "答案",
    "解析",
    "章节",
    "知识点",
    "分值",
]
PREFIXES = ("00-试导", "01-客观题", "02-参考题")


def create(name, items, output_dir):
    """复用刷刷题的尾答模板，题目与答案各用模板原有的一套自动编号。"""
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml.parser import parse_xml
    from docx.shared import Mm, Pt, RGBColor
    from docx.text.paragraph import Paragraph
    from lxml import etree as ET

    with ZipFile(T) as z:
        root = parse_xml(z.read("word/document.xml"))
        body = root.find(qn("w:body"))
        section = body.find(qn("w:sectPr"))
        section.page_width, section.page_height = Mm(210), Mm(297)
        section.left_margin = section.right_margin = Mm(22)
        section.top_margin = section.bottom_margin = Mm(19)
        for grid in section.findall(qn("w:docGrid")):
            section.remove(grid)
        p0 = list(body.findall(qn("w:p")))
        for p in p0:
            body.remove(p)

        def emit(
            i, text, *, keep=False, pt=12, bold=False, color="172D3D", before=0, after=2, left=0, hanging=0
        ):
            node = deepcopy(p0[i])
            node.set(qn("w14:paraId"), "%08X" % (len(body) + 0x20110000))
            pp = Paragraph(node, None)
            assert len(pp.runs) == 1
            run = pp.runs[0]
            run.text = text
            run.font.name = "Times New Roman"
            run.font.size = Pt(pt)
            run.font.color.rgb = RGBColor.from_string(color)
            run.font.bold = bold
            style = run._r.rPr
            style.rFonts.set(qn("w:eastAsia"), "黑体" if bold else "宋体")
            style.find(qn("w:szCs")).set(qn("w:val"), str(int(2 * pt)))
            # 段落标记也控制自动编号的字号和颜色。
            mark = node.pPr.find(qn("w:rPr"))
            node.pPr.replace(mark, deepcopy(style))
            fmt = pp.paragraph_format
            fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
            fmt.space_before, fmt.space_after = Pt(before), Pt(after)
            fmt.line_spacing = Pt(pt + 7)
            # 较长的题干提早换行，减小末尾答题括号被单独挤到下一行的机会。
            if i == 10:
                fmt.page_break_before = True
            elif i in (0, 5):
                units = sum(1 if c.isascii() else 2 for c in text)
                if units >= 76:
                    fmt.right_indent = Pt(104 if 180 <= units < 220 else 84)
            fmt.keep_with_next = keep
            fmt.keep_together = True
            if left:
                fmt.left_indent = Pt(left)
                fmt.first_line_indent = Pt(-hanging)
            body.insert(-1, node)

        for j, r in enumerate(items):
            base = 5 if j == 1 else 0
            emit(base, r["q"], keep=True, bold=True, before=9 if j else 0, after=4, left=24, hanging=24)
            for k, opt in enumerate(r["opts"]):
                emit(
                    base + 1 + k,
                    f"{chr(65 + k)}. {opt}",
                    keep=k < len(r["opts"]) - 1,
                    pt=11.5,
                    after=3,
                    left=38,
                    hanging=14,
                )
        emit(10, "[试卷答案]", keep=True, pt=14, bold=True, before=11, after=4)
        for j, r in enumerate(items):
            base = 13 if j == len(items) - 1 else 11
            emit(base, r["ans"], keep=True, bold=True, color="00655E", before=5, left=24, hanging=24)
            emit(base + 1, "解析: " + r["why"], pt=10.5, color="43586A", left=24)
        data = ET.tostring(root, encoding="UTF-8", standalone=True, xml_declaration=True)
        dest = output_dir / (name + ".docx")
        with ZipFile(dest, "w") as out:
            for part in z.infolist():
                out.writestr(
                    deepcopy(part), data if part.filename == "word/document.xml" else z.read(part.filename)
                )
        with ZipFile(dest) as y:
            assert z.namelist() == y.namelist() and all(
                z.read(k) == y.read(k) for k in z.namelist() if k != "word/document.xml"
            )
            assert y.testzip() is None
        doc = docx.Document(dest)
        ps = doc.paragraphs
        assert len(doc.sections) == 1 and ps[-1].text == "解析: " + items[-1]["why"]
        assert len(set(p._p.get(qn("w14:paraId")) for p in ps)) == len(ps)
        aa = [p.text.strip() for p in ps]
        split = aa.index("[试卷答案]")
        assert len(aa) == split + 1 + 2 * len(items)
        assert aa.count("[试卷答案]") == 1
        pos = 0
        for i, q in enumerate(items):
            assert aa[pos] == q["q"]
            assert ps[pos]._p.pPr.numPr.numId.val == 1
            pos += 1
            for k, opt in enumerate(q["opts"]):
                assert aa[pos] == chr(65 + k) + ". " + opt, (aa[pos], opt)
                pos += 1
            j = split + 1 + 2 * i
            assert aa[j] == q["ans"] and aa[j + 1] == "解析: " + q["why"]
            assert ps[j]._p.pPr.numPr.numId.val == 2
            assert 0 <= ord(q["ans"]) - 65 < len(q["opts"])
            assert not re.search(r"\n|\r|\t|\ufffd", q["q"] + "".join(q["opts"]) + q["why"])
        assert pos == split
        print(name, len(items), len(ps))


def find_office():
    """跳过指向已卸载应用的启动脚本，尊重用户显式指定的 SOFFICE。"""
    if configured := os.environ.get("SOFFICE"):
        candidates = [configured]
    else:
        candidates = [
            str(Path(directory) / command)
            for directory in os.get_exec_path()
            if directory
            for command in ("soffice", "libreoffice")
        ]
        if sys.platform == "darwin":
            for folder in (Path("/Applications"), Path.home() / "Applications"):
                candidates.append(str(folder / "LibreOffice.app/Contents/MacOS/soffice"))
        candidates.extend(
            str(Path(value).resolve()) for value in list(candidates) if Path(value).is_symlink()
        )
        candidates.append(str((Path(sys.prefix) / "bin/soffice").resolve()))
    for candidate in dict.fromkeys(candidates):
        office = shutil.which(candidate)
        if office:
            try:
                result = subprocess.run([office, "--version"], capture_output=True, timeout=10)
            except (OSError, subprocess.TimeoutExpired):
                continue
            if result.returncode == 0 and b"LibreOffice" in result.stdout + result.stderr:
                return office
    raise RuntimeError("未找到可用的 LibreOffice。请设置 SOFFICE 指向可执行文件，或使用 --no-pdf。")


def write_pdf(reader, dest):
    """只渲染本次导出的文档，避免把旧文件混入 PDF。"""
    from pypdf import PdfReader

    office = find_office()
    with TemporaryDirectory() as folder:
        tmp = Path(folder).resolve()
        env = os.environ.copy()
        if sys.platform == "darwin" and "FONTCONFIG_FILE" not in env:
            # 给独立渲染进程提供系统中文字体，不修改系统或用户的字体设置。
            fonts = tmp / "fonts"
            fonts.mkdir()
            for f in (
                "Supplemental/Songti.ttc",
                "STHeiti Light.ttc",
                "Supplemental/Arial Unicode.ttf",
                "Supplemental/Times New Roman.ttf",
            ):
                path = Path("/System/Library/Fonts") / f
                if path.exists():
                    (fonts / path.name).symlink_to(path)
            if not list(fonts.glob("*.ttc")):
                raise RuntimeError("未找到宋体或黑体，请先配置中文字体")
            cfg = tmp / "fonts.conf"
            conf = XML.Element("fontconfig")
            XML.SubElement(conf, "dir").text = str(fonts)
            XML.SubElement(conf, "cachedir").text = str(tmp / "cache")
            alias = XML.SubElement(conf, "alias")
            XML.SubElement(alias, "family").text = "SimSun"
            XML.SubElement(XML.SubElement(alias, "prefer"), "family").text = "Songti SC"
            XML.ElementTree(conf).write(cfg, encoding="UTF-8", xml_declaration=True)
            env.update(SAL_FONTPATH=str(fonts), FONTCONFIG_FILE=str(cfg))
        subprocess.run(
            [
                office,
                "-env:UserInstallation=" + (tmp / "profile").as_uri(),
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(tmp),
                str(reader),
            ],
            env=env,
            capture_output=True,
            check=True,
            timeout=180,
        )
        pdf = tmp / (reader.stem + ".pdf")
        if not pdf.is_file():
            raise RuntimeError("LibreOffice 未生成 PDF，请检查转换日志")
        with pdf.open("rb") as stream:
            part = PdfReader(stream)
            if not part.pages or not re.search("[一-龥]", part.pages[0].extract_text()):
                raise RuntimeError(f"{pdf.name} 未正确导出中文")
            print("PDF 页数", len(part.pages))
        # 保留 Word 的章节书签、索引链接和连续页码。
        shutil.copyfile(pdf, dest)


def platform_row(r):
    """沿用刷刷题普通模板 18 列。判断给出全文，单选沿用 Word 的字母。"""
    kind, title, answer = "简答题", r["q"], r["ans"]
    opts = []
    if r["type"] == C:
        kind, opts = "单选题", r["opts"]
    elif r["type"] == J:
        kind, answer = "判断题", r["opts"][ord(answer) - 65]
    elif r["type"] == F:
        parts = [part.strip() for part in answer.split("；")]
        if r.get("upload_prompt"):
            title = r["upload_prompt"]
        elif any("|" in part for part in parts):
            # The platform's fill-in delimiter is a literal in grammars and code.
            indices = iter(range(1, len(parts) + 1))
            title = "请按顺序补全各空。" + re.sub("____", lambda _: f"〔空{next(indices)}〕", title)
        else:
            kind, answer = "填空题", "|".join(parts)
    row = [
        None,
        kind,
        title,
        *opts,
        *([None] * (10 - len(opts))),
        answer,
        r["why"] or None,
        r["chapter"],
        r["type"] + " " + r["id"],
        None,
    ]
    if any(len((v or "").encode("utf-16-le")) > 2 * 32767 for v in row):
        raise ValueError(f"{r['id']} 单元格超过 Excel 字符上限")
    return row


def platform_files(rows, trial_ids=None, sample_size=6):
    groups = {prefix: [] for prefix in PREFIXES}
    by_id = {}
    for r in rows:
        if r["status"] not in ("可导入", "参考"):
            continue
        row = by_id[r["id"]] = platform_row(r)
        groups[PREFIXES[1 if r["status"] == "可导入" else 2]].append(row)
    if trial_ids is None:
        # One example per kind first, then fill remaining slots in stable order.
        first = {}
        for uid, record in by_id.items():
            first.setdefault(record[1], uid)
        trial_ids = list(dict.fromkeys([*first.values(), *by_id]))[:sample_size]
    groups[PREFIXES[0]] = [by_id[uid] for uid in dict.fromkeys(trial_ids) if uid in by_id]
    return [(f"{prefix}{len(data)}题.xlsx", data) for prefix, data in groups.items() if data]


def upload_files(files, subject):
    """试导仅为正式题的子集，合并正式两批时不重复加入。"""
    trial, formal = [], []
    for name, records in files:
        if name.startswith(PREFIXES[0]):
            trial.extend(records)
        else:
            formal.extend(records)
    if trial:
        yield Path(f"试导/{subject}试导.docx"), trial
    yield Path(f"{subject}题库.docx"), formal


def changes(previous, current):
    """按题号比较平台实际接收的字段，不把解析调整当成新增。"""
    added = sorted(current.keys() - previous.keys())
    removed = sorted(previous.keys() - current.keys())
    modified = {}
    for uid in sorted(previous.keys() & current.keys()):
        fields = [h for h, a, b in zip(HEADERS, previous[uid], current[uid]) if (a or "") != (b or "")]
        if fields:
            modified[uid] = fields
    return added, removed, modified


def publication_notes(files, archive):
    """仅与用户手动存放的、已确认入库的正式表比较。导出本身绝不代表上传。"""
    notes = []
    for prefix in PREFIXES[1:]:
        paths = sorted(archive.glob(prefix + "*题.xlsx"))
        if not paths:
            notes.append(f"{prefix[3:]}尚无已确认的发布记录，未比较线上版本。")
            continue
        if len(paths) != 1:
            raise ValueError(f"{archive} 内只保留一份最新的 {prefix} 记录，旧版请放到子目录。")
        path = paths[0]
        sheet = read_sheets(path, {"普通模板": HEADERS})["普通模板"]
        if path.name != f"{prefix}{len(sheet)}题.xlsx" or not sheet:
            raise ValueError(f"{path.name} 文件名与题量不符，请使用已完整导入的正式表原件")
        previous = {}
        for item in sheet:
            uid = item["知识点"].split(" ")[-1]
            if not re.fullmatch("[A-Za-z][A-Za-z0-9_-]*", uid) or uid in previous:
                raise ValueError(f"{path.name} 知识点列缺少有效的唯一题号 {uid}")
            previous[uid] = [item[h] for h in HEADERS]
        current = {r[16].split()[-1]: r for name, data in files if name.startswith(prefix) for r in data}
        added, removed, modified = changes(previous, current)
        notes.append(
            f"对照 {path.name}，新增 {len(added)} 题，修改 {len(modified)} 题，本批移出 {len(removed)} 题。"
        )
        if added:
            notes.append("新增题号　" + "、".join(added))
        if removed:
            notes.append("移出题号　" + "、".join(removed) + "。请核对线上是否仍需保留。")
        for uid, fields in modified.items():
            notes.append(f"{uid}　已改动 " + "、".join(fields) + "，请核对线上原题。")
    return notes


def write_report(dest, rows, warnings, notes, uploads, files, platform_relative, subject):
    from urllib.parse import quote

    counts = [sum(r["status"] == s for r in rows) for s in ("可导入", "参考", "待复核")]
    basis = {r["id"]: r["basis"] for r in rows if r["status"] in ("可导入", "参考")}
    review = Counter(basis.values())
    lines = [
        f"# {subject}题库校验报告",
        "",
        f"**结构校验通过**　客观题 {counts[0]} 道，参考题 {counts[1]} 道，待复核 {counts[2]} 道。",
        "",
        "导出不会上传或改动线上题目。"
        f"正式卷中有 {review['校订参考']} 道校订答案、{review['补充参考']} 道补充答案，"
        "建议发布前按文末编号对照表复核。",
        "",
    ]
    lines.extend(
        [
            "## 刷刷题普通 Word 导入",
            "",
            "请选择[普通 Word 模板](https://cos-static.shuashuati.com/template/word.docx)。"
            "按文档原样上传，复制成纯文本会丢失填空答案的下划线。",
            "",
            "| 文件 | 题量 | 预览时应识别的题型 |",
            "|---|---:|---|",
        ]
    )
    for path, records in uploads:
        kinds = Counter(r[1] for r in records)
        summary = "、".join(f"{k} {n}" for k, n in kinds.items())
        lines.append(
            f"| [{path.name}]({quote((Path(platform_relative) / path).as_posix(), safe='/')}) | {len(records)} | {summary} |"
        )
    if len(uploads) > 1:
        lines.extend(["", "**仅在临时库试导。** 试导题已包含在正式卷中，正式库只导入一次完整文件。"])
    lines.extend(
        [
            "",
            "预览时核对单选字母与选项、判断结果、填空数量和顺序，以及简答的换行与公式。"
            "题型、题数或答案错位时，请先取消导入。",
        ]
    )
    if files:
        lines.extend(
            [
                "",
                "## 备用 Excel 导入",
                "",
                "需要保留章节和母表题号时，可改用以下表格。同一批题在 Word 和 Excel 中任选一种导入。",
                "",
            ]
        )
        for name, _ in files:
            rel = (Path(platform_relative) / name).as_posix()
            lines.append(f"- [{name}]({quote(rel, safe='/')})")
    lines.extend(["", "## 发布对照", ""] + ["- " + n for n in notes])
    lines.extend(["", "## 需留意的题目", ""])
    for r in rows:
        if r["status"] == "待复核":
            lines.append(f"- {r['id']}　暂不导出到平台。{r['flag']}")
        elif r["basis"] == "校订参考":
            answer = r["opts"][ord(r["ans"]) - 65] if r["opts"] else r["ans"]
            lines.append(f"- **{r['id']}**　{r['q']}　**{answer}**　{r['why']}")
    for label, keyword in [
        ("相似题干，需人工判断", "相似题干"),
        ("多来源答案对照", "多来源措辞差异"),
        ("已处理的版本冲突", "原始答案互相矛盾"),
    ]:
        group = [n for n in warnings if keyword in n]
        if group:
            lines.extend(["", f"## {label}（{len(group)}）", ""] + ["- " + n for n in group])
    lines.extend(
        ["", "## Word 编号对照", "", "按本次导出的顺序查找母表原题。平台打乱题序后，请用题干核对。"]
    )
    for path, records in uploads:
        lines.extend(
            [
                "",
                "<details>",
                f"<summary>{path.name}（{len(records)} 题）</summary>",
                "",
                "| 文档序号 | 母表题号 | 平台题型 | 章节 | 答案依据 |",
                "|---:|---|---|---|---|",
            ]
        )
        for number, r in enumerate(records, 1):
            uid = r[16].split()[-1]
            lines.append(f"| {number} | {uid} | {r[1]} | {r[15]} | {basis[uid]} |")
        lines.extend(["", "</details>"])
    dest.write_text("\n".join(lines) + "\n", encoding="utf-8")


def write_platform_sheet(path, records):
    """按普通模板写入纯文本，保留前导零、公式样例、换行和网址。"""
    import xlsxwriter

    def line_count(text, width):
        count = 0
        for line in text.split("\n"):
            pixels = sum(15 if unicodedata.east_asian_width(c) in "WF" else 9 for c in line)
            count += max(1, math.ceil(pixels / (width * 0.85 - 10)))
        return count

    widths = [98, 104, 396]
    widths += [222 if any(row[j] for row in records) else 75 for j in range(3, 13)]
    widths += [390 if any(len(r[13]) > 5 for r in records) else 90, 375, 173, 153, 85]
    with xlsxwriter.Workbook(path) as wb:
        sheet = wb.add_worksheet("普通模板")
        base = dict(
            font_name="宋体",
            font_size=10,
            valign="vcenter",
            text_wrap=True,
            num_format="@",
            font_color="#152B3B",
        )
        text = wb.add_format(base)
        center = wb.add_format(dict(base, align="center"))
        title = wb.add_format(
            dict(base, align="center", bold=True, bg_color="#E0EEF4", font_color="#16445F")
        )
        sheet.freeze_panes(1, 0)
        sheet.set_row_pixels(0, 34)
        for col, header in enumerate(HEADERS):
            sheet.set_column_pixels(col, col, widths[col])
            sheet.write_string(0, col, header, title)
        for i, row in enumerate(records, 1):
            height = 1
            for j, value in enumerate(row):
                if not value:
                    continue
                height = max(height, line_count(value, widths[j]))
                style = center if j in (1, 16) or (j == 13 and widths[j] < 100) else text
                if sheet.write_string(i, j, value, style) != 0:
                    raise ValueError(f"{path.name} 第 {i + 1} 行写入失败")
            sheet.set_row_pixels(i, min(536, max(34, 21 * height + 12)))

    saved = read_sheets(path, {"普通模板": HEADERS})["普通模板"]
    if [[row[h] for h in HEADERS] for row in saved] != [[v or "" for v in r] for r in records]:
        raise ValueError(f"{path.name} 回读结果不一致")


def build(
    rows, warnings, config, dest, archive, *, reading=True, online=True, pdf=True, legacy=False, batch=None
):
    """Prepare and check a complete subject in scratch space before publishing files."""
    subject = config["name"]
    ready = [r for r in rows if r["status"] == "可导入"]
    ref = [r for r in rows if r["status"] == "参考"]
    pending = [r for r in rows if r["status"] == "待复核"]
    dest.mkdir(parents=True, exist_ok=True)
    bundles = Bundles()
    with TemporaryDirectory(dir=dest) as tmp:
        stage = Path(tmp)
        if online:
            folder = stage / "在线导入版" / "刷刷题"
            files = platform_files(rows, config.get("trial_ids"), config.get("sample_size", 6))
            uploads = list(upload_files(files, subject))
            for path, records in uploads:
                write_upload(folder / path, records)
                if path.parent == Path("试导"):
                    bundles.add(TRIAL, folder / path, f"{subject}-试导{len(records)}题.docx")
                else:
                    bundles.add(WORD, folder / path, f"{subject}-{len(records)}题.docx")
            for name, records in files:
                write_platform_sheet(folder / name, records)
                if name.startswith(PREFIXES[0]):
                    bundles.add(TRIAL, folder / name, f"{subject}-试导{len(records)}题.xlsx")
                else:
                    bundles.add(EXCEL, folder / name, f"{subject}-{name}")
            notes = publication_notes(files, archive)
            write_report(
                stage / "校验报告.md",
                rows,
                warnings,
                notes,
                uploads,
                files,
                folder.relative_to(stage),
                subject,
            )
        if reading:
            folder = stage / "阅读版"
            folder.mkdir()
            base = f"{subject}题库"
            reader = write_reader(ready + ref, [], folder / f"{base}.docx")
            markdown = folder / f"{base}.md"
            write_markdown(ready + ref, markdown)
            bundles.add(READING, reader)
            bundles.add(READING, markdown)
            if pdf:
                printable = folder / f"{base}.pdf"
                write_pdf(reader, printable)
                bundles.add(READING, printable)
        if legacy:
            folder = stage / "备用尾答"
            folder.mkdir()
            by_id = {r["id"]: r for r in ready}
            demo = [by_id[uid] for uid in config.get("legacy_ids", list(by_id)[:6]) if uid in by_id]
            for name, group in zip(
                WORDFILES,
                (demo, [r for r in ready if r["type"] == C], [r for r in ready if r["type"] == J]),
            ):
                if group:
                    create(name, group, folder)
            if ref or pending:
                extras = stage / "阅读版"
                extras.mkdir(exist_ok=True)
                write_reader(ref, pending, extras / (WORDFILES[3] + ".docx"), subject=subject)
        generated = bundles.publish(stage, dest, subject)
        if batch is not None:
            batch.include(bundles, stage, dest)
        return generated
