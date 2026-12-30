# Question Bank Toolkit

把课程资料整理成可以长期维护的 Excel 母表，按学科生成带来源的复习资料和刷刷题 Word、Excel，并按用途自动打包。工具运行在本地。Python 负责扫描、提取原文、查重、检查和排版，Agent 或维护者负责理解题目、对齐不同版本、判断答案。使用已有母表导出时无需模型或 API 密钥。

## 第一次使用

需要 Python 3.10 及以上、Bash 和能安装依赖的环境。PDF 另需 LibreOffice Writer 和中文字体。假设本工具与资料仓库在同一层，先在本目录运行前两行，再进入自己的资料仓库。

```bash
bash scripts/setup.sh
export PATH="$PWD/.venv/bin:$PATH"
cd ../你的课程仓库
qbank init --agent codex
qbank scan
qbank scan --register
qbank subjects
```

只查看候选用 `scan`。确认课程目录后用 `scan --register` 登记所有新科目，或直接编辑 [配置示例](docs/workflow.md)。不使用 Agent 时运行 `qbank init`。也可以在其他项目的虚拟环境内执行 `python -m pip install -e ../question-bank-toolkit`。

初始化会在当前资料仓库安装 [AGENTS.md 片段](src/question_bank/templates/AGENTS.md)和 [5 个 Skills](src/question_bank/skills/)，保留已有自定义文件。若 Codex 已打开这个仓库，建议新开会话读取新增项目指令。没有写入个人全局技能目录。安装时仅进行项目初始化，不会扫描、上传或提交资料。

## 使用 Agent

在资料仓库中输入下面的请求。大批量资料可先运行 `$question-bank-scan`，只盘点范围。

> $question-bank 先分析本仓库的课程资料，再逐科提取已有题目、对照答案。保留原题号和所有出处，冲突未解的题留在待复核。每科建立 Excel 母表，导出复习版与刷刷题版。已有母表只提交增量候选。最后汇总题数和缺失材料。

| 技能 | 适用情况 |
|---|---|
| [question-bank](src/question_bank/skills/question-bank/SKILL.md) | 整库构建、逐科更新、恢复中断流程 |
| [question-bank-scan](src/question_bank/skills/question-bank-scan/SKILL.md) | 文件变化、重复资料和未支持格式 |
| [question-bank-extract](src/question_bank/skills/question-bank-extract/SKILL.md) | 按原题语义整理记录和对齐来源 |
| [question-bank-review](src/question_bank/skills/question-bank-review/SKILL.md) | 查重、答案冲突和证据核对 |
| [question-bank-export](src/question_bank/skills/question-bank-export/SKILL.md) | 母表导出、分包与验收 |

## 使用命令行

下例假设已登记“编译原理”。`extract` 将原文和位置写入 .qbank/cache。按[记录规范](src/question_bank/skills/question-bank-extract/references/records.md)准备对应的 questions.json，然后运行 ingest。也可以用 `qbank template 题库.xlsx` 创建空白 Excel，填写后放到相应学科目录。

```bash
qbank extract 编译原理 --json
qbank ingest 编译原理 --input .qbank/work/compiler-principles/questions.json
qbank dedup 编译原理
qbank validate --all
qbank export 编译原理 --reading
qbank export 编译原理 --online
qbank export --all --json
qbank status --json
```

- 不装 LibreOffice 时运行 `qbank export --all --no-pdf`，仍能得到 Word、Markdown、Excel 和校验报告。指定转换程序可设置环境变量 `SOFFICE`。若中文缺字，请检查渲染环境的中文字体。
- `--platform shuashuati` 只生成在线导入件。兼容早期尾答模板可加 `--legacy`。临时试跑指定 `--out 另存目录`。切换母表时使用 `--book 文件.xlsx --out 独立目录`。
- 每个命令支持 `--root` 和 `--json`。多科批量失败会返回非零退出码，已成功的其他科目保留结果。查看 `qbank schema question`、`subject`、`workspace` 获取机器可读约定。
- 原题、来源和冲突记录在 Excel 中维护，候选表和原文缓存不替代母表。工具不会上传文件。

## 取用导出包

每科的 ZIP 在 `线上题库/<学科>/导出/打包/`。运行 `qbank export --all` 且全部成功后，还可从以下位置取用跨科合集。

| 用途 | 合集路径 |
|---|---|
| 自用复习 | `线上题库/阅读版合集/全部学科-阅读版.zip` |
| 正式导入，任选一种格式 | `线上题库/刷刷题导入包/正式导入-Word.zip` 或 `线上题库/刷刷题导入包/正式导入-Excel.zip` |
| 仅在临时库检查识别效果 | `线上题库/刷刷题导入包/临时库试导.zip` |

**先解压，再逐科导入。** 同一学科的正式 Word 和正式 Excel 覆盖同一批题，二选一。试导样本已包含在正式卷中。单科重导或批量部分失败时，保留上次的跨科合集。请按本次命令返回的 `archives` 取包，详见[分包和验收](docs/workflow.md#分包和验收)。

## 运行验证

```bash
.venv/bin/python -m unittest discover -s tests -v
.venv/bin/python -m pip wheel --no-deps -w dist .
```

[开发约定](AGENTS.md) · [工作区与增量更新](docs/workflow.md) · [完整示例](examples/README.md) · [CI](.github/workflows/test.yml)
