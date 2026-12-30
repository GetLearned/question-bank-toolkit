"""Excel access, answer validation and duplicate detection."""

from __future__ import annotations

import posixpath
import re
import unicodedata
from collections import defaultdict
from difflib import SequenceMatcher
from itertools import combinations
from pathlib import Path
from xml.etree import ElementTree as XML
from zipfile import ZipFile

from .reading import question_stem

C, J, F, N, M, S, Y = TYPES = ("单选", "判断", "填空", "名词解释", "计算", "简答", "综合")


def read_xlsx(path):
    required = {
        "题目": "题号 状态 题型 章节 题干 答案 选项A 选项B 选项C 选项D 解析 答案依据 备注".split(),
        "来源": "题号 来源文件 原题号 关系 来源题干（整理） 原答案内容 原答案标记 来源选项（原序）".split(),
        "冲突记录": "题号 处理结果 事项".split(),
    }
    return read_sheets(path, required)


def read_sheets(path, required):
    """读取单元格原值。禁止用可能含过期缓存的公式作为导出内容。"""
    tables = {}

    def strings(cell):
        return "".join(t.text or "" for t in cell.iterfind(".//{*}t"))

    with ZipFile(path) as z:
        shared = (
            [strings(si) for si in XML.fromstring(z.read("xl/sharedStrings.xml"))]
            if "xl/sharedStrings.xml" in z.namelist()
            else []
        )
        paths = {
            r.get("Id"): posixpath.normpath(posixpath.join("xl", r.get("Target"))).lstrip("/")
            for r in XML.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        }
        for sheet in XML.fromstring(z.read("xl/workbook.xml")).findall(".//{*}sheet"):
            name = sheet.get("name")
            if name not in required:
                continue
            rel = next(v for k, v in sheet.attrib.items() if k.endswith("}id"))
            header = {}
            tables[name] = []
            for row in XML.fromstring(z.read(paths[rel])).findall("./{*}sheetData/{*}row"):
                values = {}
                for cell in row.findall("{*}c"):
                    ref, kind = cell.get("r"), cell.get("t")
                    if cell.find("{*}f") is not None or kind == "e":
                        raise ValueError(f"{name} {ref} 含公式或错误值，请使用明确的文本")
                    value = cell.findtext("{*}v") or ""
                    if kind == "s":
                        value = shared[int(value)]
                    elif kind == "inlineStr":
                        value = strings(cell)
                    values[re.match("[A-Z]+", ref)[0]] = value.strip()
                if not any(values.values()):
                    continue
                if not header:
                    header = {k: v for k, v in values.items() if v}
                    missing = set(required[name]) - set(header.values())
                    if missing:
                        raise ValueError(f"{name} 首行缺少字段 " + "、".join(sorted(missing)))
                    if len(header) != len(set(header.values())):
                        raise ValueError(f"{name} 首行有重复列名")
                else:
                    tables[name].append({field: values.get(col, "") for col, field in header.items()})
            if not header:
                raise ValueError(f"{name} 工作表为空，缺少表头")
    if set(required) != set(tables):
        raise ValueError(f"{Path(path).name} 缺少工作表 " + "、".join(sorted(set(required) - set(tables))))
    return tables


def norm(s):
    # 不抹掉数字、大小写、数学符号或否定词，代码和计算题里这些都会改变答案。
    text = unicodedata.normalize("NFC", s).strip()
    # Never collapse code tokens such as "int a" into "inta".
    return re.sub(r"(?<=[一-龥]) +(?=[一-龥])", "", text).rstrip("。？")


def validate(book, config=None, *, allow_pending_only=False):
    config = config or {}
    threshold = float(config.get("similarity", 0.83))
    if not 0 < threshold <= 1:
        raise ValueError("相似度阈值应在 (0, 1] 之间")
    problems, notices, rows = [], [], []
    sources = defaultdict(list)
    versions = defaultdict(set)
    reviewed = set()
    primary = {}
    seen_source = set()
    source_answers = defaultdict(set)
    ids = {r["题号"] for r in book["题目"]}
    for x in book["冲突记录"]:
        uid = x["题号"]
        if uid not in ids:
            problems.append(f"{uid} 冲突记录没有对应题号")
        if not x["事项"] or x["处理结果"] not in ("待复核", "已处理"):
            problems.append(f"{uid} 冲突记录缺少事项，或处理结果不是已处理、待复核")
        if x["处理结果"] == "已处理":
            reviewed.add((uid, x["事项"]))
        else:
            notices.append(f"{uid}　未关闭的{x['事项']}")
    for x in book["来源"]:
        uid = x["题号"]
        src = x["来源文件"] + " " + x["原题号"]
        if uid not in ids or not x["来源文件"] or not x["原题号"]:
            problems.append(f"{uid} 无效来源 {src}")
        if src in seen_source:
            problems.append(f"来源编号重复 {src}")
        seen_source.add(src)
        sources[uid].append(src)
        if x["关系"] not in ("主来源", "合并来源", "版本对照"):
            problems.append(f"{uid} 来源关系有误 {src}")
        if x["关系"] == "主来源":
            if uid in primary:
                problems.append(f"{uid} 存在多个主来源")
            primary[uid] = src
        if x["原答案内容"] and x.get("来源选项（原序）"):
            choices = [
                norm(re.sub(r"^[A-J][.、] *", "", opt)) for opt in x["来源选项（原序）"].splitlines()
            ]
            if len(choices) > 1:
                key = (uid, tuple(sorted(choices)))
                source_answers[key].add(norm(x["原答案内容"]))
        if x["原答案内容"]:
            versions[uid].add(norm(x["原答案内容"]))
    for (uid, _), answers in source_answers.items():
        if len(answers) > 1 and (uid, "版本冲突") not in reviewed and (uid, "校正答案") not in reviewed:
            if any(r["题号"] == uid and r["状态"] == "可导入" for r in book["题目"]):
                problems.append(f"{uid} 相同选项集合的来源答案冲突，需复核")
    by_key = {}
    seen = set()
    unresolved = {x["题号"] for x in book["冲突记录"] if x["处理结果"] != "已处理"}
    for r in book["题目"]:
        uid, state, typ, q, ans = (r[c] for c in ["题号", "状态", "题型", "题干", "答案"])
        if not re.fullmatch("[A-Za-z][A-Za-z0-9_-]*", uid) or uid in seen:
            problems.append(f"重复或无效的题号 {uid}")
        seen.add(uid)
        if state not in ("可导入", "参考", "待复核", "停用") or typ not in TYPES:
            problems.append(f"{uid} 未知状态或题型")
            continue
        if state == "停用":
            continue
        if uid not in primary:
            problems.append(f"{uid} 缺少主来源")
        pending = state == "待复核"
        if not pending and uid in unresolved:
            problems.append(f"{uid} 冲突记录尚未处理")
        if not q or not r["章节"] or (not pending and not ans):
            problems.append(f"{uid} 缺题干、章节或答案")
        if (state == "可导入" and typ not in (C, J)) or (state == "参考" and typ in (C, J)):
            problems.append(f"{uid} 题型和导出状态不匹配")
        opts = [r["选项" + c] for c in "ABCD" if r["选项" + c]]
        if typ in (C, J) and not pending:
            if (typ == C and len(opts) != 4) or (typ == J and opts != ["正确", "错误"]):
                problems.append(f"{uid} 选项结构不正确")
            if len(set(map(norm, opts))) != len(opts) or opts.count(ans) != 1:
                problems.append(f"{uid} 存在重复选项，或答案文本无法唯一匹配选项")
            if not r["解析"] or any("\n" in v for v in [q, *opts, r["解析"]]):
                problems.append(f"{uid} 请将题干、每个选项和解析分别写成单段，并补全解析")
        elif not pending and opts:
            problems.append(f"{uid} 非选择题不应有选项")
        if not pending and typ == F:
            blanks, parts = re.findall(r"_{3,}", q), ans.split("；")
            if blanks != ["____"] * len(parts) or not all(p.strip() for p in parts):
                problems.append(f"{uid} 空位数和答案数不匹配，空位用 ____，答案之间用中文分号")
        if pending:
            if not r["备注"]:
                problems.append(f"{uid} 请在备注里说明待复核原因")
            notices.append(f"{uid}　隔离待复核　{r['备注']}")
        else:
            key = (typ, norm(question_stem(typ, q)), tuple(sorted(map(norm, opts))))
            if key in by_key:
                other, answer = by_key[key]
                category = "同题异答" if answer != norm(ans) else "重复题"
                problems.append(f"{other} / {uid} {category}，需先核对或停用一条")
            by_key[key] = (uid, norm(ans))
            if len(versions[uid]) > 1:
                if typ == J or {"正确", "错误"} <= versions[uid]:
                    if (uid, "版本冲突") not in reviewed:
                        problems.append(f"{uid} 来源判断结果冲突，尚未处理")
                    else:
                        notices.append(f"{uid}　原始答案互相矛盾，已在冲突记录说明取舍")
                else:
                    notices.append(f"{uid}　多来源措辞差异　" + " / ".join(sorted(versions[uid])))
        rows.append(
            dict(
                id=uid,
                type=typ,
                status=state,
                chapter=r["章节"],
                q=q,
                opts=opts,
                ans=chr(65 + opts.index(ans)) if ans in opts else ans,
                why=r["解析"],
                basis=r["答案依据"],
                flag=r["备注"] if pending else "",
                sources=sources[uid],
                primary=primary.get(uid, ""),
            )
        )
    # 近似题只提示。不同参数、不同约束、否定句可能是有意设计的变式。
    groups = defaultdict(list)
    for r in rows:
        if r["status"] not in ("待复核", "停用"):
            groups[r["type"]].append((r["id"], norm(r["q"])))
    for group in groups.values():
        for (x, a), (y, b) in combinations(group, 2):
            matcher = SequenceMatcher(None, a, b, autojunk=False)
            if (
                matcher.real_quick_ratio() >= threshold
                and matcher.quick_ratio() >= threshold
                and matcher.ratio() >= threshold
            ):
                notices.append(f"{x} / {y}　相似题干 {matcher.ratio():.0%}，核对参数、否定词与选项")
    if not any(r["status"] in ("可导入", "参考") for r in rows) and not (allow_pending_only and rows):
        problems.append("没有可用题目")
    if problems:
        raise ValueError("\n".join(problems))
    for uid in set(config.get("overrides", {})) - seen:
        notices.append(f"{uid}　学科配置中的改写没有对应的母表题号")
    for uid in config.get("trial_ids", []):
        if not any(r["id"] == uid and r["status"] != "待复核" for r in rows):
            notices.append(f"{uid}　试导清单中的题目本次不可用，已跳过")
    # 统一题型标记放在相似度比较之后，避免固定提示词造成误报。
    for row in rows:
        original = row["q"]
        row["q"] = question_stem(row["type"], original)
        row["source_aliases"] = config.get("source_aliases", {})
        override = config.get("overrides", {}).get(row["id"])
        if override:
            if row["type"] != F or override.get("type") != "简答" or not override.get("prompt"):
                raise ValueError(f"{row['id']} 当前仅支持指定填空转简答和对应 prompt")
            if override.get("original") and override["original"] != original:
                raise ValueError(f"{row['id']} 原题已改动，请复核并更新学科转换规则")
            row["upload_prompt"] = override["prompt"]
    return sorted(rows, key=lambda r: (TYPES.index(r["type"]), r["chapter"], r["id"])), notices
