"""Convert reviewed, source-anchored question JSON into human-editable workbooks."""

from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory

import xlsxwriter

from .schema import enforce
from .validation import C, J, read_xlsx, validate
from .workspace import _relative

COLUMNS = {
    "题目": "题号 状态 题型 章节 题干 答案 选项A 选项B 选项C 选项D 解析 答案依据 备注".split(),
    "来源": "题号 来源文件 原题号 关系 来源题干（整理） 原答案标记 原答案内容 来源选项（原序） 说明".split(),
    "冲突记录": "题号 事项 处理结果 涉及来源 问题 处理依据与建议".split(),
}
WIDTHS = {
    "题目": [82, 84, 95, 164, 414, 250, 191, 191, 191, 191, 320, 103, 235],
    "来源": [82, 273, 134, 88, 420, 95, 245, 330, 243],
    "冲突记录": [82, 148, 101, 243, 340, 425],
}


def write_book(path, book):
    """Write text cells only. Never evaluate code or spreadsheet formulas from sources."""
    import math
    import unicodedata

    with xlsxwriter.Workbook(path) as wb:
        base = dict(font_name="宋体", font_size=11, valign="vcenter", text_wrap=True, num_format="@")
        head = wb.add_format(
            dict(base, bold=True, font_color="#FFFFFF", bg_color="#174760", align="center")
        )
        fmt = {
            (alt, align): wb.add_format(
                dict(base, align=align, font_color="#183845", bg_color="#F1F7FA" if alt else "#FFFFFF")
            )
            for alt in (0, 1)
            for align in ("left", "center")
        }
        alert = wb.add_format(
            dict(base, bold=True, font_color="#87390F", bg_color="#FFF0D9", align="center")
        )
        for name, columns in COLUMNS.items():
            sheet = wb.add_worksheet(name)
            sheet.hide_gridlines(2)
            sheet.freeze_panes(1, 2)
            sheet.set_tab_color({"题目": "#11786D", "来源": "#28607C", "冲突记录": "#B4772B"}[name])
            sheet.set_row_pixels(0, 36)
            for j, (column, width) in enumerate(zip(columns, WIDTHS[name])):
                sheet.write_string(0, j, column, head)
                sheet.set_column_pixels(j, j, width)
            for i, row in enumerate(book[name], start=1):
                height = 1
                for j, key in enumerate(columns):
                    value = row.get(key, "")
                    if not value:
                        continue
                    align = "center" if WIDTHS[name][j] < 112 else "left"
                    style = alert if value == "待复核" else fmt[i % 2, align]
                    if sheet.write_string(i, j, value, style):
                        raise ValueError(f"{name} 第{i + 1}行 {key} 写入失败或超过长度限制")
                    lines = 0
                    for line in value.split("\n"):
                        size = sum(16 if unicodedata.east_asian_width(c) in "WF" else 9 for c in line)
                        lines += max(1, math.ceil(size / (WIDTHS[name][j] * 0.85 - 10)))
                    height = max(height, lines)
                sheet.set_row_pixels(i, min(540, max(40, height * 23 + 16)))
            sheet.autofilter(0, 0, max(1, len(book[name])), len(columns) - 1)
            if name == "题目":
                sheet.data_validation(
                    "B2:B10000", {"validate": "list", "source": ["可导入", "参考", "待复核", "停用"]}
                )
                sheet.data_validation(
                    "C2:C10000",
                    {
                        "validate": "list",
                        "source": ["单选", "判断", "填空", "名词解释", "计算", "简答", "综合"],
                    },
                )
    check = read_xlsx(path)
    for name, columns in COLUMNS.items():
        if check[name] != [{key: row.get(key, "") for key in columns} for row in book[name]]:
            raise ValueError(f"{path.name} {name} 回读与写入内容不一致")


def _text(record, key, default=""):
    value = record.get(key, default)
    if not isinstance(value, str):
        raise ValueError(f"{record.get('id')} 的 {key} 必须是文本")
    return value.replace("\r\n", "\n").replace("\r", "\n").strip()


def convert(items, source=None):
    if not isinstance(items, list) or not items:
        raise ValueError("输入应为非空题目列表")
    book = {table: [] for table in COLUMNS}
    for item in items:
        if not isinstance(item, dict):
            raise ValueError("每道题须为 JSON 对象")
        uid, kind, q, ans, note = [_text(item, k) for k in ("id", "type", "q", "ans", "note")]
        opts = item.get("opts", ["正确", "错误"] if kind == J else [])
        if not isinstance(opts, list) or len(opts) > 4 or not all(isinstance(v, str) for v in opts):
            raise ValueError(f"{uid} 选项需为最多四项的字符串数组")
        pending = item.get("pending", False)
        if not isinstance(pending, bool):
            raise ValueError(f"{uid} pending 应为布尔值")
        state = "待复核" if pending else "可导入" if kind in (C, J) else "参考"
        basis = _text(item, "basis")
        if not basis:
            raise ValueError(f"{uid} 须注明答案依据")
        row = dict(
            题号=uid,
            题型=kind,
            章节=_text(item, "chapter"),
            状态=state,
            题干=q,
            答案=ans,
            解析=_text(item, "why"),
            答案依据=basis,
            备注=note,
        )
        if not pending and (
            (kind == C and len(opts) != 4)
            or (kind == J and opts != ["正确", "错误"])
            or (kind not in (C, J) and opts)
        ):
            raise ValueError(f"{uid} 题型与选项不匹配")
        row.update({"选项" + s: v.strip() for s, v in zip("ABCD", opts + [""] * 4)})
        book["题目"].append(row)
        if not isinstance(item.get("sources", []), list):
            raise ValueError(f"{uid} sources 须为列表")
        for index, origin in enumerate([item, *item.get("sources", [])]):
            if not isinstance(origin, dict):
                raise ValueError(f"{uid} 来源须为对象")
            file, no = _text(origin, "file"), _text(origin, "no")
            if source and not _relative(source, file).is_file():
                raise ValueError(f"{uid} 找不到课程来源 {file}")
            seq = origin.get("raw_opts", opts if not index else [])
            if not isinstance(seq, list) or not all(isinstance(v, str) for v in seq):
                raise ValueError(f"{uid} raw_opts 应为字符串列表")
            entry = {
                "题号": uid,
                "来源文件": file,
                "原题号": no,
                "关系": "主来源" if not index else _text(origin, "relation", "合并来源"),
                "来源题干（整理）": _text(origin, "raw_q", q),
                "原答案标记": _text(origin, "raw_ans"),
                "原答案内容": _text(origin, "raw_answer"),
                "来源选项（原序）": "\n".join(f"{c}. {x}" for c, x in zip("ABCDEFGHIJ", seq)).strip(),
                "说明": _text(origin, "note"),
            }
            book["来源"].append(entry)
        if pending or basis == "校订参考" or item.get("conflict"):
            if not note:
                raise ValueError(f"{uid} 待复核或校订题应说明原因")
            book["冲突记录"].append(
                dict(
                    题号=uid,
                    事项="待查原题" if pending else _text(item, "conflict", "校正答案"),
                    处理结果="待复核" if pending else "已处理",
                    涉及来源=item["file"] + " " + item["no"],
                    问题=note,
                    处理依据与建议=row["解析"] or ("补齐原始信息后再发布" if pending else ans),
                )
            )
    return book


def ingest(root, slug, config, items):
    """First run creates a workbook. Later runs only propose additions; never overwrite edits."""
    enforce("question", items)
    source = _relative(root, config["source"])
    bank = _relative(root, config["bank"])
    data = convert(items, source)
    fresh = not bank.exists()
    target = bank if fresh else _relative(root, f".qbank/work/{slug}/候选合并.xlsx")
    conflicts, repeated, source_updates = [], [], []
    if not fresh:
        base = read_xlsx(bank)
        known = {r["题号"]: r for r in base["题目"]}
        incoming = set()
        for row in data["题目"]:
            uid = row["题号"]
            if uid in incoming:
                raise ValueError(f"候选题号重复 {uid}")
            incoming.add(uid)
            if uid in known:
                changes = [key for key in COLUMNS["题目"] if row.get(key, "") != known[uid].get(key, "")]
                if changes:
                    conflicts.append({"id": uid, "fields": changes})
                else:
                    repeated.append(uid)
        # Changed evidence for an existing question also needs review even
        # when the answer and wording are unchanged.
        sources = {(r["题号"], r["来源文件"], r["原题号"]): r for r in base["来源"]}
        for r in data["来源"]:
            uid = r["题号"]
            if uid not in known:
                continue
            key = (uid, r["来源文件"], r["原题号"])
            prior = sources.get(key)
            if not prior or any(prior.get(col, "") != r.get(col, "") for col in COLUMNS["来源"]):
                source_updates.append(
                    {
                        "id": uid,
                        "source": key[1],
                        "location": key[2],
                        "change": "modified" if prior else "added",
                    }
                )
        for table in COLUMNS:
            base[table].extend(r for r in data[table] if r["题号"] not in known)
        data = base
    rows, warnings = validate(data, config, allow_pending_only=True)
    result = dict(
        created=fresh,
        count=len(rows),
        preserved=conflicts,
        source_updates=source_updates,
        unchanged=repeated,
        warnings=warnings,
    )
    if not fresh and not incoming.difference(known):
        return dict(result, output=None)
    target.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=target.parent) as tmp:
        candidate = Path(tmp) / target.name
        write_book(candidate, data)
        validate(read_xlsx(candidate), config, allow_pending_only=True)
        if fresh:
            # Exclusive creation even if another process finished the same subject.
            target.hardlink_to(candidate)
        else:
            candidate.replace(target)
    return dict(result, output=str(target.relative_to(root)))
