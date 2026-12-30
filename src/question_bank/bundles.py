"""Package only the artifacts explicitly selected by the current export."""

from __future__ import annotations

import re
import shutil
import unicodedata
from collections import defaultdict
from pathlib import Path
from tempfile import mkdtemp
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from .workspace import _relative

READING = "阅读版"
WORD = "正式导入-Word"
EXCEL = "正式导入-Excel"
TRIAL = "临时库试导"
KINDS = (READING, WORD, EXCEL, TRIAL)
MARKER = b"question-bank-toolkit"


def archive_path(kind, subject=None):
    if subject is not None:
        return Path("打包") / f"{subject}-{kind}.zip"
    if kind == READING:
        return Path("阅读版合集/全部学科-阅读版.zip")
    return Path("刷刷题导入包") / f"{kind}.zip"


class Bundles:
    """A manifest shared by the per-course and all-course ZIP writers."""

    def __init__(self):
        self.members = defaultdict(list)

    def add(self, kind, source, name=None):
        self.members[kind].append((source, name or source.name))

    def include(self, course, stage, dest):
        # The aggregate reads the published originals, never a directory glob or a nested ZIP.
        for kind, files in course.members.items():
            for source, name in files:
                self.add(kind, dest / source.relative_to(stage), name)

    def write(self, stage, subject=None):
        for kind in KINDS:
            if kind not in self.members:
                continue
            target = stage / archive_path(kind, subject)
            target.parent.mkdir(parents=True, exist_ok=True)
            seen = set()
            with ZipFile(target, "x", compression=ZIP_DEFLATED) as out:
                out.comment = MARKER
                for source, name in self.members[kind]:
                    key = unicodedata.normalize("NFC", name).casefold()
                    if (
                        not name
                        or name in {".", ".."}
                        or re.search(r'[\\/:*?"<>|\x00-\x1f]', name)
                        or key in seen
                    ):
                        raise ValueError(f"压缩包内文件名不安全或重复 {name}")
                    if source.is_symlink() or not source.is_file():
                        raise ValueError(f"打包来源不是普通文件 {source}")
                    seen.add(key)
                    out.write(source, name)
            with ZipFile(target) as check:
                if check.testzip() is not None or len(check.infolist()) != len(seen):
                    raise ValueError(f"压缩包校验失败 {target.name}")

    def publish(self, stage, dest, subject=None):
        """Finish every archive before touching the last successful export."""
        self.write(stage, subject)
        staged = [p.relative_to(stage) for p in sorted(stage.rglob("*")) if p.is_file()]
        obsolete = []
        if WORD in self.members and TRIAL not in self.members:
            # An explicit empty trial list retires only a ZIP previously made by this tool.
            trial = archive_path(TRIAL, subject)
            previous = _relative(dest, trial.as_posix())
            if previous.is_file():
                try:
                    with ZipFile(previous) as old:
                        if old.comment == MARKER:
                            obsolete.append(trial)
                except BadZipFile:
                    pass
        _publish_files(stage, dest, staged, obsolete)
        return [path.as_posix() for path in staged]


def _publish_files(stage, dest, staged, obsolete):
    """Preflight all targets, replace one file at a time and roll back failed batches."""
    targets = {}
    for path in staged + obsolete:
        target = _relative(dest, path.as_posix())
        if target.exists() and not target.is_file():
            raise ValueError(f"目标不是安全的普通文件 {target}")
        target.parent.mkdir(parents=True, exist_ok=True)
        targets[path] = target

    backup_dir = Path(mkdtemp(prefix=".qbank-backup-", dir=dest))
    keep_backup = False
    backups = {}
    changed = []
    try:
        for path, target in targets.items():
            if target.exists():
                previous = backup_dir / path
                previous.parent.mkdir(parents=True, exist_ok=True)
                backups[path] = shutil.copy2(target, previous)
        for path, target in targets.items():
            if path in obsolete:
                target.unlink()
            else:
                (stage / path).replace(target)
            changed.append(path)
    except BaseException as exc:
        # Also undo an interrupted export. Keep a usable copy if recovery itself fails.
        keep_backup = True
        errors = []
        for path in reversed(changed):
            try:
                if path in backups:
                    backups[path].replace(targets[path])
                else:
                    targets[path].unlink(missing_ok=True)
            except OSError as failure:
                errors.append(f"{path} {failure}")
        if errors:
            raise RuntimeError(f"发布失败，未恢复的备份位于 {backup_dir}。{'，'.join(errors)}") from exc
        keep_backup = False
        raise
    finally:
        if not keep_backup:
            shutil.rmtree(backup_dir, ignore_errors=True)
