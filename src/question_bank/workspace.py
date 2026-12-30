"""Course isolation and opt-in initialization of a material repository."""

from __future__ import annotations

import json
import re
import unicodedata
from pathlib import Path
from tempfile import NamedTemporaryFile

import yaml

from .scanner import _relative, _slug
from .schema import enforce

PACKAGE = Path(__file__).resolve().parent


def put(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile("w", encoding="utf-8", dir=path.parent, delete=False) as stream:
        temp = Path(stream.name)
        try:
            stream.write(text)
            stream.close()
            temp.replace(path)
        finally:
            temp.unlink(missing_ok=True)


def write_json(path, value):
    put(path, json.dumps(value, ensure_ascii=False, indent=2) + "\n")


def settings(path):
    data = yaml.safe_load(path.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError(f"{path.name} 需要 YAML 字典")
    return data


def root_dir(start=None):
    cwd = Path(start or ".").resolve(strict=True)
    if start:
        return cwd
    for p in (cwd, *cwd.parents):
        if (p / ".qbank/config.yaml").is_file() or (p / ".git").exists():
            return p
    return cwd


def _key(name):
    return unicodedata.normalize("NFC", name).casefold()


def checked(root, courses):
    if not isinstance(courses, dict):
        raise ValueError("subjects 需要学科 ID 到配置的映射")
    names = {}
    dirs = []
    result = {}
    for slug, entry in courses.items():
        _slug(slug)
        if not isinstance(entry, dict) or not isinstance(entry.get("source"), str):
            raise ValueError(f"{slug} 缺少 source")
        name = entry.get("name", slug)
        if (
            not isinstance(name, str)
            or not re.fullmatch(r"[\w +.（）()&-]+", name)
            or name.startswith(".")
            or name != name.strip()
        ):
            raise ValueError(f"无效学科名 {name!r}")
        for key in (_key(slug), _key(name)):
            if names.setdefault(key, slug) != slug:
                raise ValueError(f"学科名称或别名冲突 {slug}")
        source = _relative(root, entry["source"])
        if entry["source"].split("/")[0] in ("线上题库", ".qbank", ".git", ".agents"):
            raise ValueError("原始资料与输出目录必须隔离")
        if any(source == p or source in p.parents or p in source.parents for p in dirs):
            raise ValueError(f"资料目录重叠 {slug}")
        dirs.append(source)
        bank = f"线上题库/{name}/题库.xlsx"
        if entry.get("bank", bank) != bank:
            raise ValueError(f"{slug} 题库必须放在 {bank}")
        _relative(root, bank)
        path = _relative(root, f"线上题库/{name}/config.yaml")
        options = settings(path) if path.is_file() else {}
        unknown = set(options) - {
            "sample_size",
            "trial_ids",
            "overrides",
            "source_aliases",
            "legacy_ids",
            "similarity",
        }
        if unknown:
            raise ValueError(f"{name} 未知配置 {sorted(unknown)}")
        for key in ("trial_ids", "legacy_ids"):
            if key in options and (
                not isinstance(options[key], list) or not all(isinstance(s, str) for s in options[key])
            ):
                raise ValueError(f"{name} {key} 需为题号列表")
        if not isinstance(options.get("sample_size", 6), int) or options.get("sample_size", 6) < 1:
            raise ValueError("sample_size 应为正整数")
        for key in ("source_aliases", "overrides"):
            if not isinstance(options.get(key, {}), dict):
                raise ValueError(f"{key} 需为映射")
        enforce("subject", options)
        result[slug] = dict(options, name=name, source=entry["source"], bank=bank)
    return result


def courses(root):
    file = _relative(root, ".qbank/config.yaml")
    if not file.exists():
        raise ValueError("请先在资料仓库运行 qbank init")
    cfg = settings(file)
    if cfg.get("version") != 1:
        raise ValueError("不支持的工作区配置版本")
    enforce("workspace", cfg)
    return checked(root, cfg["subjects"])


def register(root, discovered):
    config = _relative(root, ".qbank/config.yaml")
    cfg = settings(config)
    additions = {}
    for slug, data in discovered.items():
        if slug not in cfg["subjects"]:
            additions[slug] = {"name": data["name"], "source": data["source"]}
    if additions:
        cfg["subjects"].update(additions)
        checked(root, cfg["subjects"])
        put(config, yaml.safe_dump(cfg, allow_unicode=True, sort_keys=False))
    for values in cfg["subjects"].values():
        path = _relative(root, f"线上题库/{values['name']}/config.yaml")
        if not path.exists():
            put(path, (PACKAGE / "templates/subject.yaml").read_text(encoding="utf-8"))
    return list(additions)


def initialize(root, agent):
    files, skipped = [], []

    def add(name, text):
        path = _relative(root, name)
        if not path.exists():
            put(path, text)
            files.append(name)
        elif path.read_text(encoding="utf-8") != text:
            skipped.append(name)

    config = _relative(root, ".qbank/config.yaml")
    if not config.exists():
        add(".qbank/config.yaml", "version: 1\nsubjects: {}\n")
    courses(root)
    add(".qbank/.gitignore", "cache/\nwork/\nstate.json\nmanifest.json\n")
    if agent:
        for source in sorted((PACKAGE / "skills").rglob("*")):
            if source.is_file() and source.suffix in {".md", ".yaml", ".json"}:
                add(
                    ".agents/skills/" + source.relative_to(PACKAGE / "skills").as_posix(),
                    source.read_text(encoding="utf-8"),
                )
        path = _relative(root, "AGENTS.md")
        old = path.read_text(encoding="utf-8") if path.exists() else ""
        if "<!-- qbank:start -->" not in old:
            text = (PACKAGE / "templates/AGENTS.md").read_text(encoding="utf-8")
            put(path, old + ("\n\n" if old else "") + text)
            files.append("AGENTS.md")
    return dict(created=files, preserved=skipped)
