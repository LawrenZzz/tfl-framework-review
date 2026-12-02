# AGENTS.md

这个仓库是一个 **agent skill**，本体是 `SKILL.md`。

- 需要按最新 SAP 与批注意见修订 TFL 框架（表格/清单 mock 稿 docx）时，先完整读一遍 `SKILL.md`，按其中的铁律和流程执行。
- 格式规则在 `references/template-format-rules.md`；脚本在 `scripts/`，用绝对路径或仓库内相对路径调用。
- 依赖：Python 3.10+、`lxml`、officecli；批注抽取复用 `sap-comment-review` 的 `scripts/extract.py`、`scripts/verify.py`。
- 产物命名 `<原文件名>-<缩写><YYYYMMDD>.docx`，源文件只读；过程文件按 `ai-workfile-hygiene` 放到工作区根 `_AI过程文件/`。

装成技能：把本目录放到 `~/.agents/skills/tfl-framework-review`（Codex）或对应 agent 的 skills 目录。
