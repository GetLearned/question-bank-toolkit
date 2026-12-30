"""Check publication failures using real ZIP files and disposable directories."""

import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from question_bank.bundles import EXCEL, READING, TRIAL, WORD, Bundles, archive_path


class BundleTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()
        self.dest = self.root / "导出"
        self.dest.mkdir()
        self.source = self.root / "题库.md"
        self.source.write_bytes(b"new content")

    def stage(self):
        return Path(tempfile.mkdtemp(dir=self.root))

    def test_reject_linked_file_and_linked_directory_before_any_replace(self):
        outside = self.root / "外部"
        outside.mkdir()
        original = outside / "原件"
        original.write_bytes(b"external")
        for directory in (False, True):
            with self.subTest(directory=directory):
                dest = self.stage()
                target = dest / archive_path(READING)
                link = target.parent if directory else target
                link.parent.mkdir(parents=True, exist_ok=True)
                link.symlink_to(outside if directory else original, target_is_directory=directory)
                stage = self.stage()
                (stage / "a.txt").write_bytes(b"must not publish")
                bundles = Bundles()
                bundles.add(READING, self.source)
                with patch.object(Path, "replace") as replace, self.assertRaises(ValueError):
                    bundles.publish(stage, dest)
                replace.assert_not_called()
                self.assertTrue(link.is_symlink())
                self.assertEqual(list(outside.iterdir()), [original])
                self.assertEqual(original.read_bytes(), b"external")

    def test_reject_unsafe_and_normalized_duplicate_names(self):
        for name in (
            "..",
            "x\x00y",
            "C:x",
            "../题库.md",
            "dir/题库.md",
            r"dir\题库.md",
            "É.md",
            "e\u0301.MD",
        ):
            with self.subTest(name=name):
                bundles = Bundles()
                bundles.add(READING, self.source, "É.md")
                bundles.add(READING, self.source, name)
                with self.assertRaises(ValueError):
                    bundles.publish(self.stage(), self.dest)
                self.assertEqual(list(self.dest.iterdir()), [])

    def test_second_replace_failure_restores_first_file_and_removes_backups(self):
        bundles = Bundles()
        for kind in (EXCEL, WORD):
            bundles.add(kind, self.source)
        first, second = sorted(self.dest / archive_path(kind) for kind in (EXCEL, WORD))
        first.parent.mkdir()
        first.write_bytes(b"previous")
        replace = Path.replace

        def fail_second(source, target):
            if target == second:
                self.assertNotEqual(first.read_bytes(), b"previous")
                raise OSError("second target unavailable")
            return replace(source, target)

        with patch.object(Path, "replace", fail_second), self.assertRaisesRegex(OSError, "second target"):
            bundles.publish(self.stage(), self.dest)
        self.assertEqual(first.read_bytes(), b"previous")
        self.assertCountEqual(self.dest.rglob("*"), [first.parent, first])

    def test_only_retire_tool_generated_trial_archive(self):
        trial = self.dest / archive_path(TRIAL)
        previous = Bundles()
        previous.add(TRIAL, self.source)
        previous.publish(self.stage(), self.dest)
        self.assertTrue(trial.is_file())
        current = Bundles()
        current.add(WORD, self.source)
        current.publish(self.stage(), self.dest)
        self.assertFalse(trial.exists())
        with ZipFile(trial, "x") as user_zip:
            user_zip.writestr("用户文档.md", b"keep")
        before = trial.read_bytes()
        current.publish(self.stage(), self.dest)
        self.assertEqual(trial.read_bytes(), before)
