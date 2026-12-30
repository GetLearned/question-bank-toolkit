"""按课程清点原始资料并缓存带定位信息的原文。这里不生成题目或判定答案。"""

from __future__ import annotations

import hashlib
import json
import os
import posixpath
import re
import tempfile
import unicodedata
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

# 改变块结构或提取逻辑时递增版本，同一文件按课程和文件类型隔离。
VERSION = 1
TEXT = {"md", "markdown", "txt", "csv", "tsv"}
SUPPORTED = TEXT | {"pdf", "docx", "xlsx", "pptx"}
MEDIA = {"png", "jpeg", "jpg", "bmp", "tiff", "tif", "webp", "gif", "heic"}
ARCHIVES = {"rar", "zip", "7z", "tar", "gz", "bz2", "xz"}
MATERIALS = (
    SUPPORTED
    | MEDIA
    | ARCHIVES
    | {
        "doc",
        "ppt",
        "xls",
        "wps",
        "et",
        "dps",
        "odt",
        "odp",
        "ods",
        "rtf",
        "xlsm",
        "docm",
        "pptm",
        "pages",
        "key",
        "numbers",
    }
)
IGNORE = {
    "线上题库",
    "导出",
    "刷刷题导入",
    "发布记录",
    "模板",
    "模板缓存",
    "缓存",
    "脚本",
    "代码",
    "源码",
    "scripts",
    "templates",
    "template",
    "cache",
    "caches",
    "build",
    "dist",
    "src",
    "lib",
    "tests",
    "test",
    "code",
    "output",
    "outputs",
    "exports",
    "node_modules",
    "__pycache__",
    "venv",
    "vendor",
    "target",
    "tmp",
    "temp",
    "tools",
    "question-bank-toolkit",
    "toolkit",
    "工具",
    "题库工具",
}
SITE_DIRS = {"docs", "site", "web", "pages", "assets", "images", "public", "static", "examples"}
MAX_BYTES = 128 * 1024 * 1024


def _root(path: Path) -> Path:
    path = Path(path)
    if path.is_symlink() or not path.is_dir():
        raise ValueError("资料根目录必须是实际存在的目录")
    return path.resolve(strict=True)


def _relative(root: Path, name: str) -> Path:
    """只接受仓库相对 POSIX 路径。包括缓存目录在内，逐级排除符号链接。"""
    if (
        not isinstance(name, str)
        or re.search(r"[\\:\x00-\x1f]", name)
        or any(p in {"", ".", ".."} for p in name.split("/"))
    ):
        raise ValueError(f"无效的仓库相对路径 {name!r}")
    current = root
    for part in name.split("/"):
        current /= part
        if current.is_symlink():
            raise ValueError(f"请勿使用符号链接 {name!r}")
    if root not in current.resolve().parents:
        raise ValueError(f"超出仓库的路径 {name!r}")
    return current


def _slug(slug):
    if not isinstance(slug, str) or not re.fullmatch(r"[\w-]+", slug) or slug == "__pycache__":
        raise ValueError(f"无效的课程 ID {slug!r}")
    return slug


def _ignore(name):
    return name.startswith((".", "~$")) or name.casefold() in IGNORE


def _source(root, name):
    src = _relative(root, name)
    if any(_ignore(p) for p in name.split("/")) or (src.exists() and not src.is_dir()):
        raise ValueError(f"无效的课程资料目录 {name!r}")
    return src


def _write(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    f = tempfile.NamedTemporaryFile("w", dir=path.parent, encoding="utf-8", delete=False)
    try:
        with f:
            json.dump(data, f, ensure_ascii=False, indent=2)
            f.write("\n")
        os.replace(f.name, path)
    finally:
        Path(f.name).unlink(missing_ok=True)


def _load(path):
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and data.get("version") == VERSION:
            return data
    except (FileNotFoundError, UnicodeError, json.JSONDecodeError):
        pass
    return {}


def _hash(path):
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def _material(path):
    return (
        not _ignore(path.name)
        and path.suffix.lower()[1:] in MATERIALS
        and not re.fullmatch(
            r"(readme|license|changelog|agents|skill|requirements|contributing|authors)", path.stem, re.I
        )
        and not re.match(r"^(shuashuati[_-]|刷刷题)?(普通|导入|上传)?模板", path.stem, re.I)
    )


def _files(root, source, excluded, issues):
    if not source.exists():
        issues.append("资料目录不存在，请检查课程配置。")
        return

    def onerror(exc):
        issues.append(f"无法列出目录 {Path(exc.filename).relative_to(root)}，{exc.strerror}")

    for folder, dirs, files in os.walk(source, onerror=onerror, followlinks=False):
        here = Path(folder)
        dirs[:] = sorted(d for d in dirs if not _ignore(d) and not (here / d).is_symlink())
        for name in sorted(files):
            p = here / name
            if p not in excluded and _material(p) and not p.is_symlink() and p.is_file():
                yield p


def _key(text):
    return unicodedata.normalize("NFC", text).casefold()


def scan(root: Path, subjects: dict) -> dict:
    """配置目录优先。其余顶层目录中有支持或待处理的资料时，自动发现为新课。"""
    root = _root(root)
    manifest = _relative(root, ".qbank/manifest.json")
    old = _load(manifest).get("subjects", {})
    result = {}
    configured, excluded, ids = {}, set(), set()
    for slug, cfg in subjects.items():
        key = _key(_slug(slug))
        if key in ids:
            raise ValueError(f"课程 ID 冲突 {slug}")
        ids.add(key)
        source = _source(root, cfg["source"])
        if any(
            s == source or s in source.parents or source in s.parents or _key(str(s)) == _key(str(source))
            for s in configured
        ):
            raise ValueError(f"课程资料目录重叠 {cfg['source']}")
        configured[source] = (slug, cfg.get("name") or source.name)
        if cfg.get("bank"):
            excluded.add(_relative(root, cfg["bank"]))
    folders = dict(configured)
    for p in sorted(root.iterdir()):
        if (
            _ignore(p.name)
            or p.name.casefold() in SITE_DIRS
            or p.is_symlink()
            or not p.is_dir()
            or any(_key(p.name) == _key(s.relative_to(root).parts[0]) for s in configured)
        ):
            continue
        if not re.match(r"^\d+[\s._-]", p.name):
            # 避免把纯站点、工具的文档和测试数据误建为一门课。
            if not any(
                not sub.is_symlink()
                and (
                    (sub.name in {"课件", "习题", "复习资料", "试卷", "笔记"} and sub.is_dir())
                    or (sub.is_file() and _material(sub) and sub.suffix[1:].lower() not in MEDIA)
                )
                for sub in p.iterdir()
            ):
                continue
        label = re.sub(r"^\d+[\s._-]+", "", p.name) or p.name
        slug = re.sub(r"[^\w-]+", "-", label).strip("-_")
        if not slug or _key(slug) in ids:
            slug = "course-" + hashlib.sha256(p.name.encode()).hexdigest()[:12]
            while _key(slug) in ids:
                slug += "-2"
        ids.add(_key(slug))
        folders[p] = (slug, label)
    for source, (slug, name) in folders.items():
        rel = source.relative_to(root).as_posix()
        before = old.get(slug, {})
        previous = (
            {f["path"]: f["sha256"] for f in before.get("files", [])} if before.get("source") == rel else {}
        )
        first, items, issues = {}, [], []
        for p in sorted(_files(root, source, excluded, issues)):
            file = p.relative_to(root).as_posix()
            try:
                _relative(root, file)
                size = p.stat().st_size
                digest = _hash(p)
            except (OSError, ValueError) as exc:
                issues.append(f"无法读取 {file}，{exc}")
                continue
            change = (
                "added" if file not in previous else "unchanged" if previous[file] == digest else "modified"
            )
            kind = p.suffix[1:].lower()
            items.append(
                dict(
                    path=file,
                    sha256=digest,
                    size=size,
                    kind=kind,
                    supported=kind in SUPPORTED,
                    empty=size == 0,
                    duplicate_of=first.get(digest),
                    change=change,
                )
            )
            first.setdefault(digest, file)
        if source not in configured and not items and not issues and not previous:
            continue
        removed = sorted(set(previous) - {f["path"] for f in items})
        summary = {c: sum(f["change"] == c for f in items) for c in ("added", "modified", "unchanged")}
        summary.update(
            files=len(items),
            unique=len(first),
            duplicates=len(items) - len(first),
            removed=len(removed),
            empty=sum(f["empty"] for f in items),
            unsupported=sum(not f["supported"] for f in items),
        )
        result[slug] = dict(
            slug=slug, name=name, source=rel, files=items, removed=removed, summary=summary, issues=issues
        )
    obj = dict(version=VERSION, subjects=result, removed_subjects=sorted(set(old) - set(result)))
    _write(manifest, obj)
    return obj


def _text(data):
    encodings = ("utf-16",) if data.startswith((b"\xff\xfe", b"\xfe\xff")) else ("utf-8-sig", "gb18030")
    for encoding in encodings:
        try:
            text = data.decode(encoding)
            break
        except UnicodeDecodeError:
            pass
    else:
        raise ValueError("无法识别文本编码，请转为 UTF-8。")
    if "\x00" in text:
        raise ValueError("文件含二进制数据，请检查扩展名。")
    lines = text.splitlines()
    return [
        dict(
            type="lines",
            start_line=i + 1,
            end_line=min(i + 100, len(lines)),
            text="\n".join(lines[i : i + 100]),
        )
        for i in range(0, len(lines), 100)
    ]


def _pdf(data, issues):
    from pypdf import PdfReader

    reader = PdfReader(BytesIO(data))
    if reader.is_encrypted:
        raise ValueError("PDF 已加密，请提供可读副本。")
    blocks = []
    for i, page in enumerate(reader.pages, 1):
        try:
            text = page.extract_text(extraction_mode="layout") or ""
            if not text.strip():
                issues.append(f"第 {i} 页没有可提取文字，请检查是否需要 OCR。")
        except Exception as exc:
            issues.append(f"第 {i} 页提取失败，{exc}")
            text = ""
        blocks.append(dict(type="page", page=i, text=text))
    return blocks


def _xml(z, part):
    from lxml import etree

    parser = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False)
    return etree.fromstring(z.read(part), parser=parser)


def _runs(node):
    # 包括 Word 数学公式的文本节点，不把公式当作可执行表达式。
    return "".join(
        (x.text or "")
        if x.tag.endswith("}t")
        else "\t"
        if x.tag.endswith("}tab")
        else "\n"
        if x.tag.endswith(("}br", "}cr"))
        else ""
        for x in node.iter()
        if isinstance(x.tag, str)
    )


def _word(z, issues):
    body = _xml(z, "word/document.xml").find("{*}body")
    blocks = []
    if body.find(".//{*}oMath") is not None:
        issues.append("文档含数学公式，原文块仅保留文本，请对照原式检查上下标和分式。")
    para = table = 0
    for node in body:
        if node.tag.endswith("}p"):
            para += 1
            text = _runs(node)
            if text.strip():
                blocks.append(dict(type="paragraph", paragraph=para, text=text))
        elif node.tag.endswith("}tbl"):
            table += 1
            for i, row in enumerate(node.findall("{*}tr"), 1):
                cells = ["\n".join(_runs(p) for p in c.iterfind(".//{*}p")) for c in row.findall("{*}tc")]
                blocks.append(
                    dict(type="table_row", table=table, row=i, cells=cells, text="\t".join(cells))
                )
        elif node.tag.endswith("}sdt"):
            issues.append("文档含内容控件，请对照原文件。")
            blocks.append(dict(type="content_control", text=_runs(node)))
    return blocks


def _parts(z, main, nodes):
    """从包内关系表读取真实显示顺序。仅访问包内 XML，不加载外部目标。"""
    folder, file = main.rsplit("/", 1)
    rels = _xml(z, f"{folder}/_rels/{file}.rels")
    targets = {r.get("Id"): r.get("Target") for r in rels if r.get("TargetMode", "Internal") == "Internal"}
    for node in _xml(z, main).findall(nodes):
        rel = next((x for k, x in node.attrib.items() if k.endswith("}id")), None)
        target = targets.get(rel)
        if not target:
            raise ValueError("不支持外部目标或缺失的工作表、幻灯片关系。")
        part = posixpath.normpath(posixpath.join(folder, target)).lstrip("/")
        if not part.startswith(folder + "/") or not part.endswith(".xml"):
            raise ValueError("无效的文档部件路径。")
        yield node, _xml(z, part)


def _slides(z):
    slides = _parts(z, "ppt/presentation.xml", ".//{*}sldIdLst/{*}sldId")
    blocks = []
    for i, (_, slide) in enumerate(slides, 1):
        text = "\n".join(_runs(p) for p in slide.iterfind(".//{*}p"))
        blocks.append(dict(type="slide", slide=i, text=text))
    return blocks


def _sheets(z):
    strings = []
    if "xl/sharedStrings.xml" in z.namelist():
        strings = [_runs(si) for si in _xml(z, "xl/sharedStrings.xml").findall("{*}si")]
    blocks = []
    for sheet, xml in _parts(z, "xl/workbook.xml", ".//{*}sheets/{*}sheet"):
        for n, row in enumerate(xml.iterfind(".//{*}sheetData/{*}row"), 1):
            cells = {}
            for c in row.findall("{*}c"):
                value = c.findtext("{*}v", "")
                if c.get("t") == "s":
                    value = strings[int(value)]
                elif c.get("t") == "inlineStr":
                    value = _runs(c)
                if c.find("{*}f") is not None:
                    value = "=" + c.findtext("{*}f", "")
                if value:
                    cells[c.get("r")] = value
            if cells:
                blocks.append(
                    dict(
                        type="sheet_row",
                        sheet=sheet.get("name"),
                        row=int(row.get("r", n)),
                        cells=cells,
                        text="\t".join(cells.values()),
                    )
                )
    return blocks


def _blocks(data, kind, issues):
    if kind in TEXT:
        return _text(data)
    if kind == "pdf":
        return _pdf(data, issues)
    with ZipFile(BytesIO(data)) as z:
        if len(z.filelist) > 20000 or sum(f.file_size for f in z.filelist) > MAX_BYTES * 2:
            raise ValueError("Office 文件展开后过大，请拆分后重试。")
        if any("/media/" in name for name in z.namelist()):
            issues.append("文件包含媒体，图片、图表或扫描公式需要核对原件。")
        if kind == "docx":
            return _word(z, issues)
        return _slides(z) if kind == "pptx" else _sheets(z)


def _extract_one(root, source, slug, item, force):
    file = item["path"]
    p = _relative(root, file)
    if source not in p.parents or not _material(p) or any(_ignore(n) for n in p.relative_to(source).parts):
        raise ValueError(f"文件不属于本课程的资料目录 {file}")
    kind = p.suffix[1:].lower()
    digest = item["sha256"]
    if item["kind"] != kind or not re.fullmatch("[a-f0-9]{64}", digest):
        raise ValueError(f"无效的清单条目 {file}")
    if not p.is_file() or p.stat().st_size != item["size"] or _hash(p) != digest:
        raise ValueError("文件已变动或不存在，请重新扫描。")
    if kind not in SUPPORTED:
        reason = (
            "图片需 OCR"
            if kind in MEDIA
            else "压缩包需单独检查"
            if kind in ARCHIVES
            else "请先转换成普通 Office 文档或 PDF"
        )
        return dict(status="unsupported", issues=[reason + "，未执行、解压或转换。"])
    key = f".qbank/cache/{slug}/v{VERSION}/{kind}/{digest}.json"
    path = _relative(root, key)
    saved = {} if force else _load(path)
    if (
        saved.get("sha256") == digest
        and saved.get("kind") == kind
        and saved.get("status") in ("ok", "partial", "empty")
        and isinstance(saved.get("blocks"), list)
        and isinstance(saved.get("issues"), list)
    ):
        return dict(
            cache=key,
            reused=True,
            status=saved["status"],
            issues=saved["issues"],
            blocks=len(saved["blocks"]),
        )
    if item["size"] > MAX_BYTES:
        raise ValueError("文件超过 128 MiB，请拆分后重试。")
    data = p.read_bytes()
    if hashlib.sha256(data).hexdigest() != digest:
        raise ValueError("文件在读取时发生变化，请重新扫描。")
    issues = []
    blocks = _blocks(data, kind, issues) if data else []
    status = "partial" if issues else "ok"
    if not any(b["text"].strip() for b in blocks):
        status = "empty"
        if not issues:
            issues.append("没有可提取的文字。")
    _write(
        path, dict(version=VERSION, sha256=digest, kind=kind, status=status, issues=issues, blocks=blocks)
    )
    return dict(cache=key, status=status, issues=issues, blocks=len(blocks))


def extract(root: Path, slug: str, subject: dict, *, force=False) -> dict:
    """读取 scan 返回的单科记录。成功的文件逐个落盘，失败项在下次提取时重试。"""
    root = _root(root)
    source = _source(root, subject["source"])
    if subject.get("slug", slug) != slug:
        raise ValueError("提取请求中的课程 ID 与扫描结果不一致。")
    index = f".qbank/cache/{_slug(slug)}/index.json"
    path = _relative(root, index)
    entries = []
    for f in subject["files"]:
        entry = dict(f, cache=None, reused=False, blocks=0)
        try:
            entry.update(_extract_one(root, source, slug, f, force))
        except Exception as exc:
            entry.update(status="error", issues=[f"{type(exc).__name__} {exc}"])
        entries.append(entry)
    summary = {
        s: sum(e["status"] == s for e in entries)
        for s in ("ok", "partial", "unsupported", "error", "empty")
    }
    summary.update(files=len(entries), reused=sum(e["reused"] for e in entries))
    obj = dict(
        version=VERSION,
        subject=slug,
        name=subject["name"],
        source=subject["source"],
        index=index,
        summary=summary,
        issues=subject.get("issues", []),
        files=entries,
    )
    _write(path, obj)
    return obj
