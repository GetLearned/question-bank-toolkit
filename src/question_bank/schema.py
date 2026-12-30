"""The JSON files shipped in the wheel are also the runtime contract."""

import json
from pathlib import Path

from jsonschema import Draft202012Validator


def get_schema(name):
    if name not in ("subject", "workspace", "question"):
        raise ValueError(f"未知数据格式 {name}")
    return json.loads(
        (Path(__file__).parent / "schemas" / f"{name}.schema.json").read_text(encoding="utf-8")
    )


def enforce(name, obj):
    for violation in Draft202012Validator(get_schema(name)).iter_errors(obj):
        field = ".".join(map(str, violation.absolute_path)) or "root"
        raise ValueError(f"{name} [{field}] {violation.message[:200]}")
