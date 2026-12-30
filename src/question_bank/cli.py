"""Local, one-subject-at-a-time command line interface for humans and agents."""

from __future__ import annotations

import argparse
import io
import json
import subprocess
import sys
from collections import Counter
from contextlib import redirect_stdout
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

import yaml

from .bank import ingest
from .bundles import KINDS, TRIAL, Bundles, archive_path
from .export import build, platform_files, publication_notes
from .scanner import extract, scan
from .schema import get_schema
from .validation import read_xlsx, validate
from .workspace import _relative, courses, initialize, put, register, root_dir, write_json


def parser():
    cli = argparse.ArgumentParser(prog="qbank", description="逐科整理、校验与导出课程题库")
    cli.add_argument("--root", type=Path, help="课程仓库路径，默认从当前目录向上查找")
    cli.add_argument("--json", action="store_true", help="输出机器可读 JSON")
    commands = cli.add_subparsers(dest="command", required=True)

    def command(name, text):
        p = commands.add_parser(name, help=text)
        p.add_argument("--root", type=Path, default=argparse.SUPPRESS)
        p.add_argument("--json", action="store_true", default=argparse.SUPPRESS)
        return p

    command("template", "创建空白 Excel 母表").add_argument("file", type=Path)
    command("schema", "打印 JSON Schema").add_argument("kind", choices=["question", "subject", "workspace"])
    command("init", "初始化当前资料仓库").add_argument("--agent", choices=["codex"])
    command("scan", "扫描资料并跟踪文件变化").add_argument(
        "--register", action="store_true", help="登记新发现的科目，保留已有学科配置"
    )
    command("subjects", "列出已登记科目")
    command("status", "显示最近操作和母表变化")
    for name, desc in (
        ("extract", "提取带来源位置的原文块"),
        ("ingest", "从审核后的 JSON 建表或生成候选合并表"),
        ("validate", "检查母表及已发布版本"),
        ("dedup", "查重与答案冲突检查"),
        ("export", "生成并分别打包阅读版和在线导入版，--all 同时生成跨学科合集"),
    ):
        p = command(name, desc)
        p.add_argument("subject", nargs="?", help="学科 ID 或中文名")
        if name != "ingest":
            p.add_argument(
                "--all", "--all-subjects", action="store_true", help="逐科运行，失败时继续下一科"
            )
        if name == "extract":
            p.add_argument("--force", action="store_true", help="忽略原文缓存")
        if name == "ingest":
            p.add_argument("--input", type=Path, required=True)
        if name in ("validate", "dedup", "export"):
            p.add_argument("--book", type=Path, help="临时校验指定母表，导出时须同时指定 --out")
        if name == "export":
            modes = p.add_mutually_exclusive_group()
            modes.add_argument("--reading", action="store_true", help="只导出阅读版")
            modes.add_argument("--online", action="store_true", help="只导出在线题库")
            modes.add_argument("--platform", choices=["shuashuati"], help="只导出指定平台")
            p.add_argument("--out", type=Path, help="指定临时输出目录，多科按科目分目录")
            p.add_argument("--legacy", action="store_true", help="另导出旧版尾答卷和非选择题参考册")
            pdf = p.add_mutually_exclusive_group()
            pdf.add_argument("--no-pdf", action="store_true", help="跳过 PDF")
            pdf.add_argument("--pdf", action="store_true", help="明确要求 PDF，默认阅读版已包含")
    return cli


def _selected(cfg, args):
    if getattr(args, "all", False):
        if args.subject or getattr(args, "book", None):
            raise ValueError("--all 不可同时指定学科或母表")
        if not cfg:
            raise ValueError("没有已登记的学科，请先运行 qbank scan --register")
        return cfg
    for slug, c in cfg.items():
        if args.subject in (slug, c["name"]):
            return {slug: c}
    raise ValueError("请指定已登记的学科或 --all，可用 qbank subjects 查看")


def _fingerprint(path):
    return sha256(path.read_bytes()).hexdigest() if path.is_file() else None


def _summary(rows, warnings):
    active = [row for row in rows if row["status"] in ("可导入", "参考")]
    return {
        "total": len(rows),
        "ready": len(active),
        "pending": len(rows) - len(active),
        "types": dict(Counter(r["type"] for r in active)),
        "warnings": warnings,
    }


def _check_output(root, cfg, args):
    dest = args.out.resolve()
    if args.out.is_symlink():
        raise ValueError("--out 请使用独立目录，不可指向符号链接")
    if dest.is_relative_to(root / "线上题库"):
        raise ValueError("--out 请使用独立目录，不可指向已有线上题库")
    if root.is_relative_to(dest) or (args.book and args.book.resolve().is_relative_to(dest)):
        raise ValueError("--out 不可包含课程仓库或输入母表")
    if any(dest.is_relative_to(root / c["source"]) for c in cfg.values()):
        raise ValueError("--out 不可写入原始资料目录")


def _process(root, slug, cfg, args, manifest, batch=None):
    if args.command == "extract":
        data = extract(root, slug, manifest["subjects"][slug], force=args.force)
        return {"summary": data["summary"], "index": data["index"], "issues": data["issues"]}
    if args.command == "ingest":
        return ingest(root, slug, cfg, json.loads(args.input.read_text(encoding="utf-8")))
    book = args.book.resolve() if args.book else _relative(root, cfg["bank"])
    if not book.is_file():
        raise ValueError(f"未找到 {book}，请先从资料提取并审核题目，运行 ingest 创建母表")
    before = _fingerprint(book)
    rows, warnings = validate(read_xlsx(book), cfg)
    result = _summary(rows, warnings)
    result["sha256"] = before
    result["config_sha256"] = _fingerprint(book.parent / "config.yaml")
    bank_dir = Path(cfg["bank"]).parent
    archive = _relative(root, (bank_dir / "发布记录").as_posix())
    if args.command == "export":
        if args.book and not args.out:
            raise ValueError("指定 --book 时必须指定独立 --out，避免覆盖原科目")
        if args.pdf and (args.online or args.platform):
            raise ValueError("--pdf 与仅导出平台文件的选项冲突")
        if args.out:
            dest = args.out.resolve()
            if args.all:
                dest = _relative(dest, cfg["name"])
        else:
            dest = _relative(root, (bank_dir / "导出").as_posix())
        if _fingerprint(book) != before:
            raise ValueError("校验过程中母表发生变化，请重试")
        generated = build(
            rows,
            warnings,
            cfg,
            dest,
            archive,
            reading=not (args.online or args.platform),
            online=not args.reading,
            pdf=not args.no_pdf,
            legacy=args.legacy,
            batch=batch,
        )
        result["files"] = [name for name in generated if not name.endswith(".zip")]
        result["archives"] = [str(dest / name) for name in generated if name.endswith(".zip")]
        result["output"] = str(dest)
    elif args.command == "validate":
        result["publication"] = publication_notes(platform_files(rows, cfg.get("trial_ids")), archive)
    return result


def _index(root, cfg, states, archives, notice):
    from urllib.parse import quote

    base_dir = root / "线上题库"

    def available(rel):
        try:
            return _relative(root, (Path("线上题库") / rel).as_posix()).is_file()
        except ValueError:
            return False

    collections = []
    for kind in KINDS:
        rel = archive_path(kind)
        path = base_dir / rel
        if kind == TRIAL and not any(states.get(s, {}).get("has_trial", True) for s in cfg):
            continue
        if available(rel):
            label = kind if str(path) in archives else f"{kind}（上次）"
            collections.append(f"[{label}]({quote(rel.as_posix())})")
    lines = [
        "# 学科题库索引",
        "",
        "解压后阅读或上传。刷刷题正式 Word 与 Excel 二选一，试导仅用于临时库。",
        "",
    ]
    if collections:
        lines += ["**全科 ZIP**　" + " · ".join(collections), ""]
    if notice:
        lines += [notice, ""]
    lines += [
        "| 学科 | 可用 | 待复核 | 单科 ZIP | 母表 | 阅读版 | 普通 Word | 校验 |",
        "|---|---:|---:|---|---|---|---|---|",
    ]
    for slug, c in cfg.items():
        name = c["name"]
        bank = Path(c["bank"])
        state = states.get(slug, {})
        last = state.get("export", {})
        has_trial = state.get("has_trial", True)

        def link(label, file):
            rel = (bank.parent / file).relative_to("线上题库")
            if not available(rel):
                return "—"
            return f"[{label}]({quote(rel.as_posix())})"

        count = last.get("ready", "—")
        pending = last.get("pending", "—")
        if last and (
            last.get("sha256") != _fingerprint(root / bank)
            or last.get("config_sha256") != _fingerprint(root / bank.parent / "config.yaml")
        ):
            count = "需更新"
        base = f"导出/阅读版/{name}题库"
        pdf = link("PDF", base + ".pdf")
        word_read = link("Word", base + ".docx")
        md = link("MD", base + ".md")
        word = link("正式卷", f"导出/在线导入版/刷刷题/{name}题库.docx")
        trial = link("试导", f"导出/在线导入版/刷刷题/试导/{name}试导.docx") if has_trial else "—"
        packs = " · ".join(
            link(label, Path("导出") / archive_path(kind, name))
            for label, kind in zip(("阅读", "Word", "Excel", "试导"), KINDS)
            if kind != TRIAL or has_trial
        )
        lines.append(
            f"| {name} | {count} | {pending} | {packs} | {link('Excel', bank.name)} | {pdf} · {word_read} · {md} | "
            f"{trial} · {word} | {link('报告', '导出/校验报告.md')} |"
        )
    lines += [
        "",
        "单独导出某种格式时，其他文件可能仍是旧版。运行 `qbank status` 核对各版本是否对应最新母表。",
    ]
    put(_relative(root, "线上题库/题库索引.md"), "\n".join(lines) + "\n")


FAILURES = (
    OSError,
    ValueError,
    RuntimeError,
    KeyError,
    TypeError,
    BadZipFile,
    ParseError,
    ImportError,
    subprocess.SubprocessError,
    yaml.YAMLError,
    AssertionError,
)


def run(args):
    root = root_dir(args.root)
    if args.command == "template":
        from .bank import COLUMNS, write_book

        file = args.file.absolute()
        if file.suffix.lower() != ".xlsx" or file.exists():
            raise ValueError("请指定尚不存在的 .xlsx 文件")
        file.parent.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=file.parent) as tmp:
            scratch = Path(tmp) / file.name
            write_book(scratch, {key: [] for key in COLUMNS})
            file.hardlink_to(scratch)
        return {"output": str(file)}
    if args.command == "schema":
        return get_schema(args.kind)
    if args.command == "init":
        return initialize(root, args.agent)
    cfg = courses(root)
    if args.command == "scan":
        data = scan(root, cfg)
        added = register(root, data["subjects"]) if args.register else []
        return {
            "registered": added,
            "manifest": ".qbank/manifest.json",
            "subjects": {
                k: dict(name=v["name"], source=v["source"], summary=v["summary"], issues=v["issues"])
                for k, v in data["subjects"].items()
            },
            "removed_subjects": data["removed_subjects"],
        }
    if args.command == "subjects":
        return {k: {key: v[key] for key in ("name", "source", "bank")} for k, v in cfg.items()}
    path = _relative(root, ".qbank/state.json")
    states = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
    if args.command == "status":
        status = {}
        for slug, c in cfg.items():
            prev = states.get(slug, {})
            digest = _fingerprint(root / c["bank"])
            versions = prev.get("versions", {})
            config_digest = _fingerprint((root / c["bank"]).parent / "config.yaml")
            stale = [kind for kind, key in versions.items() if key != [digest, config_digest]]
            last = prev.get("export", {})
            status[slug] = dict(
                name=c["name"],
                bank=bool(digest),
                last=prev.get("last"),
                ready=last.get("ready"),
                pending=last.get("pending"),
                versions=list(versions),
                stale=stale,
                error=prev.get("error"),
            )
        return status
    selected = _selected(cfg, args)
    if args.command == "export" and args.out:
        _check_output(root, cfg, args)
    manifest = scan(root, cfg) if args.command == "extract" else None
    batch = Bundles() if args.command == "export" and args.all else None
    results, errors = {}, {}
    for slug, c in selected.items():
        state = states.setdefault(slug, {})
        persist = not (getattr(args, "book", None) or getattr(args, "out", None))
        try:
            response = _process(root, slug, c, args, manifest, batch)
            results[slug] = response
            if persist:
                state.pop("error", None)
                state["last"] = args.command
                state[args.command] = {
                    k: v
                    for k, v in response.items()
                    if k not in ("warnings", "files", "archives", "output", "unchanged")
                }
                if args.command == "export":
                    versions = state.setdefault("versions", {})
                    if not args.reading:
                        state["has_trial"] = any("/试导/" in file for file in response["files"])
                    for filename in response["files"]:
                        if filename.startswith("在线导入版/"):
                            versions["online"] = [response["sha256"], response["config_sha256"]]
                        if filename.startswith("阅读版/") and not filename.startswith("阅读版/03-"):
                            versions[Path(filename).suffix.lstrip(".")] = [
                                response["sha256"],
                                response["config_sha256"],
                            ]
        except FAILURES as e:
            errors[slug] = str(e) or type(e).__name__
            state["error"] = errors[slug]
        if persist:
            try:
                write_json(path, states)
            except FAILURES as exc:
                errors[f"{slug}/状态"] = str(exc) or type(exc).__name__
    data = {"results": results, "errors": errors}
    if args.command == "export":
        data["archives"] = []
        if batch is not None and not errors:
            try:
                dest = args.out.resolve() if args.out else _relative(root, "线上题库")
                with TemporaryDirectory(dir=dest) as tmp:
                    files = batch.publish(Path(tmp), dest)
                data["archives"] = [str(dest / path) for path in files]
            except FAILURES as exc:
                errors["全科打包"] = str(exc) or type(exc).__name__
        if batch is None:
            data["notice"] = "单科导出不更新全科合集，刷新合集请运行 `qbank export --all`。"
        elif errors:
            data["notice"] = "本次导出未全部成功，全科合集未更新。请修复后重新运行 `qbank export --all`。"
        if not args.out:
            try:
                _index(root, cfg, states, data["archives"], data.get("notice"))
            except FAILURES as exc:
                errors["题库索引"] = str(exc) or type(exc).__name__
    return data


def main(argv=None):
    args = parser().parse_args(argv)
    try:
        with redirect_stdout(io.StringIO()):
            data = run(args)
        failed = bool(data.get("errors"))
    except FAILURES as exc:
        failed = True
        data = {"error": str(exc) or type(exc).__name__}
    if args.json:
        print(json.dumps(data, ensure_ascii=False))
    elif "results" in data:
        for slug, result in data["results"].items():
            print(f"【{slug}】")
            for key, value in result.items():
                if key in ("warnings", "publication", "files", "archives"):
                    for item in value:
                        print("  ", item)
                else:
                    print(key, value)
        if data.get("archives"):
            print("【全科合集】")
            for path in data["archives"]:
                print("  ", path)
        if data.get("notice"):
            print(data["notice"], file=sys.stderr if failed else sys.stdout)
        for slug, error in data["errors"].items():
            print(f"【{slug}】{error}", file=sys.stderr)
    else:
        print(json.dumps(data, ensure_ascii=False, indent=2), file=sys.stderr if failed else sys.stdout)
    return int(failed)
