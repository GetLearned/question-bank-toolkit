"""Workspace configuration tests use disposable material repositories."""

import tempfile
import unittest
from pathlib import Path

import yaml

from question_bank.workspace import checked, initialize, register, settings


class WorkspaceTests(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name).resolve() / "期末 复习"
        self.root.mkdir()
        self.config = self.root / ".qbank/config.yaml"
        self.skill = self.root / ".agents/skills/question-bank/SKILL.md"
        self.agents = self.root / "AGENTS.md"
        self.ml = {"name": "机器学习", "source": "02-机器学习"}
        self.compiler = {"name": "编译原理", "source": "01-编译原理"}

    def write(self, filename, value):
        path = self.root / filename
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(value, encoding="utf-8")
        return path

    def test_settings_require_a_safe_mapping(self):
        path = self.write("config.yaml", "sample_size: 5\ntrial_ids: [A001, J001]\n")
        self.assertEqual(settings(path), {"sample_size": 5, "trial_ids": ["A001", "J001"]})
        for value in ("", "42", "- 机器学习\n- 编译原理"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                settings(self.write("config.yaml", value))
        with self.assertRaises(yaml.YAMLError):
            settings(self.write("config.yaml", "key: !!python/tuple [1, 2]"))

    def test_checked_isolates_bank_paths_and_options(self):
        self.write("线上题库/机器学习/config.yaml", "sample_size: 2\ntrial_ids: [S001]\n")
        self.write("线上题库/编译原理/config.yaml", "sample_size: 4\ntrial_ids: [S001, T002]\n")
        result = checked(self.root, {"ml": self.ml, "compiler": self.compiler})
        self.assertEqual(result["ml"]["bank"], "线上题库/机器学习/题库.xlsx")
        self.assertEqual(result["compiler"]["bank"], "线上题库/编译原理/题库.xlsx")
        self.assertEqual(result["ml"]["sample_size"], 2)
        self.assertEqual(result["compiler"]["sample_size"], 4)
        self.assertEqual(result["ml"]["trial_ids"], ["S001"])
        self.assertEqual(result["compiler"]["trial_ids"], ["S001", "T002"])
        self.assertNotIn("bank", self.ml)

    def test_checked_rejects_course_aliases_and_overlapping_sources(self):
        for slug, name, source in [
            ("stats", "机器学习", "第三门"),
            ("机器学习", "统计学", "第三门"),
            ("stats", "ML", "第三门"),
            ("Ml", "统计学", "第三门"),
            ("stats", "统计学", "02-机器学习"),
            ("stats", "统计学", "02-机器学习/习题"),
        ]:
            with self.subTest(slug=slug, name=name, source=source), self.assertRaises(ValueError):
                checked(self.root, {"ml": self.ml, slug: {"name": name, "source": source}})

    def test_checked_rejects_unsafe_paths(self):
        for source in ("../课程", "/外部", "线上题库/输出", ".agents/skills", ".qbank/cache", ".git/info"):
            with self.subTest(source=source), self.assertRaises(ValueError):
                checked(self.root, {"ml": dict(self.ml, source=source)})
        for change in ({"bank": "线上题库/编译原理/题库.xlsx"}, {"name": "../外部"}, {"name": ".git"}):
            with self.subTest(change=change), self.assertRaises(ValueError):
                checked(self.root, {"ml": {**self.ml, **change}})
        with self.assertRaises(ValueError):
            checked(self.root, {"../ml": self.ml})
        outside = self.root.parent / "外部"
        outside.mkdir()
        (self.root / "线上题库").symlink_to(outside, target_is_directory=True)
        with self.assertRaises(ValueError):
            checked(self.root, {"ml": self.ml})
        self.assertEqual(list(outside.iterdir()), [])

    def test_checked_rejects_invalid_local_options(self):
        for malformed in (
            "sample_size: 0",
            "trial_ids: S001",
            "legacy_ids: [1]",
            "overrides: [x]",
            "source_aliases: true",
            "unexpected_option: true",
        ):
            with self.subTest(malformed=malformed), self.assertRaises(ValueError):
                self.write("线上题库/机器学习/config.yaml", malformed)
                checked(self.root, {"ml": self.ml})

    def test_register_adds_only_new_courses_and_preserves_customizations(self):
        initialize(self.root, False)
        self.assertEqual(register(self.root, {"ml": {**self.ml, "files": [{"path": "例题"}]}}), ["ml"])
        self.assertEqual(settings(self.config)["subjects"], {"ml": self.ml})
        local = self.write("线上题库/机器学习/config.yaml", "# 自定义配置\nsample_size: 3\n")
        custom = local.read_bytes()
        discovered = {"ml": {"name": "新名", "source": "另一个目录"}, "compiler": self.compiler}
        self.assertEqual(register(self.root, discovered), ["compiler"])
        self.assertEqual(settings(self.config)["subjects"], {"ml": self.ml, "compiler": self.compiler})
        self.assertTrue((self.root / "线上题库/编译原理/config.yaml").is_file())
        self.assertEqual(local.read_bytes(), custom)
        before = self.config.read_bytes()
        self.assertEqual(register(self.root, discovered), [])
        self.assertEqual(self.config.read_bytes(), before)
        with self.assertRaises(ValueError):
            register(self.root, {"duplicate": {"name": "机器学习", "source": "其他课程"}})
        self.assertEqual(self.config.read_bytes(), before)
        self.assertFalse((self.root / "线上题库/新名").exists())

    def test_init_without_agent_is_opt_in_and_idempotent(self):
        first = initialize(self.root, False)
        self.assertIn(".qbank/config.yaml", first["created"])
        self.assertEqual(settings(self.config), {"version": 1, "subjects": {}})
        self.assertFalse(self.agents.exists())
        self.assertFalse(self.skill.exists())
        self.assertIn("cache/", (self.root / ".qbank/.gitignore").read_text(encoding="utf-8"))
        self.assertEqual(initialize(self.root, False)["created"], [])

    def test_agent_init_preserves_existing_instructions_and_user_skill(self):
        original = "# 课程约定\n\n保留现有手写题号。"
        self.write("AGENTS.md", original)
        self.write(".agents/skills/question-bank/SKILL.md", "本仓库的自定义规则")
        self.write(".qbank/.gitignore", "原有规则\n")
        first = initialize(self.root, "codex")
        self.assertIn(".agents/skills/question-bank/SKILL.md", first["preserved"])
        self.assertIn(".qbank/.gitignore", first["preserved"])
        self.assertEqual(self.skill.read_text(encoding="utf-8"), "本仓库的自定义规则")
        self.assertEqual((self.root / ".qbank/.gitignore").read_text(encoding="utf-8"), "原有规则\n")
        directives = self.agents.read_text(encoding="utf-8")
        self.assertTrue(directives.startswith(original))
        self.assertEqual(directives.count("<!-- qbank:start -->"), 1)
        self.write("AGENTS.md", directives + "\n附加约定\n")
        saved = self.agents.read_bytes()
        self.assertEqual(initialize(self.root, "codex")["created"], [])
        self.assertEqual(self.agents.read_bytes(), saved)

    def test_agent_init_writes_only_to_selected_repository(self):
        other = self.root.parent / "另一仓库"
        other.mkdir()
        initialize(self.root, "codex")
        self.assertTrue(self.skill.is_file())
        self.assertIn("<!-- qbank:start -->", self.agents.read_text(encoding="utf-8"))
        self.assertEqual(list(other.iterdir()), [])
        (other / ".qbank").symlink_to(self.root / ".qbank", target_is_directory=True)
        with self.assertRaises(ValueError):
            initialize(other, "codex")
        self.assertFalse((other / "AGENTS.md").exists())

    def test_init_does_not_replace_linked_instructions(self):
        external = self.root.parent / "外部指令.md"
        external.write_text("只读", encoding="utf-8")
        self.agents.symlink_to(external)
        with self.assertRaises(ValueError):
            initialize(self.root, "codex")
        self.assertEqual(external.read_text(encoding="utf-8"), "只读")
        self.assertTrue(self.agents.is_symlink())
