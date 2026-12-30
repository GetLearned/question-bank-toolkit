# 两道题的离线示例

从工具仓库根目录运行。示例只写入新建的临时目录，安装好工具后不需要网络或模型。

```bash
demo="$(mktemp -d)"
cp -R examples/01-集合 "$demo/"
.venv/bin/qbank --root "$demo" init --agent codex
.venv/bin/qbank --root "$demo" scan --register
.venv/bin/qbank --root "$demo" extract 集合
.venv/bin/qbank --root "$demo" ingest 集合 --input examples/questions.json
.venv/bin/qbank --root "$demo" validate --all
.venv/bin/qbank --root "$demo" export --all --no-pdf
.venv/bin/qbank --root "$demo" status
```

预期有 1 道判断和 1 道填空，待复核 0 道。手工整理的 questions.json 演示 Agent 在提取与建表之间应提供的记录。实际使用时替换为自己的题目和来源。

示例会在 `$demo/线上题库/集合/导出/打包/` 生成单科 ZIP。因为使用了 `--all`，还会生成[跨科合集](../docs/workflow.md#分包和验收)。用以下命令查看本次阅读包和正式卷，阅读包只含 Word 和 Markdown。

```bash
.venv/bin/python -m zipfile -l "$demo/线上题库/阅读版合集/全部学科-阅读版.zip"
.venv/bin/python -m zipfile -l "$demo/线上题库/刷刷题导入包/正式导入-Word.zip"
```
