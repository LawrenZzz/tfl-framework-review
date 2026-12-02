# tfl-framework-review

一个给统计师用的 agent 技能：把临床研究的 **TFL 框架稿**（每张表/清单的 mock 稿 docx）按**最新 SAP** 和**本轮批注意见**修一遍，产出带修订痕迹的框架稿和一页逐表核对记录。

TFL 框架是统计师交给程序员的施工图。SAP 改一版，框架就得跟着改一版——删掉作废的分层、补上新加的症状、去掉不做统计推断的 P 值行、把表注补全。活不难，烦在量：一百多张表，改哪几张、哪行、哪个字，改完还得能跟对方交代清楚为什么改。

## 它做什么

| 步骤 | 做的事 | 产出 |
| --- | --- | --- |
| 1 列清单 | 目录里所有 `*TFL*.docx` / `*附件TFL*.docx` 全部列出，逐份对上它的上级 SAP；SAP 有几份，框架就改几份 | 待改清单 |
| 2 清点 | 抽批注线程 + 抽全部表格与表题，建立「批注 → 表/行」的落点表 | dump.json / 表清单 |
| 3 对表 | 逐条批注落到具体表、行、单元格；同时拿最新 SAP 反查「SAP 改了但框架没跟上」的漏网 | 改动台账 |
| 4 改稿 | officecli 修订模式，最小改动：删一行就删一行，改一个词就改一个词；新行从同组既有行克隆，格式不动 | 带痕迹 docx |
| 5 回复 | 按 `parentId` 挂到对应批注线程下，开头 `【统计-YYYY-MM-DD】`，只陈述改了什么 | 线程回复 |
| 6 校验 | `officecli validate` + 修订/回复计数 + 时间不倒挂 + 回复是否挂上线程 | PASS / 失败清单 |
| 7 出记录 | 逐表 md：表号标题 → 批注人日期 → 改动前 → 改动后 → 依据 → 待确认 | 核对记录 md |

## 关键判据来自实践

- **产物命名**：`<原文件名>-<缩写><YYYYMMDD>.docx`，源文件只读不改名。一轮里改了几份 SAP，就交几份框架。
- **分层先判生死**：SAP 撤掉某个分层（比如青少年并入＜65 岁），框架里该层的表、图、K-M 曲线、注解要一起删，不能只改表题。判法是拿最新 SAP 搜关键词，0 命中就是作废。
- **新增分层照块克隆**：找同构的既有分层块（9 行：项目名 + 8 行指标）整块深拷贝，按 SAP 顺序插入；原型药和代谢物各重复一遍。
- **不写批注编号**：正文和回复里都不许出现「落实申办方 C70 澄清」这种溯源措辞，改了什么就直接写原因。

## 依赖

- Python 3.10+，`lxml`
- officecli（docx 读写、修订留痕、批注线程）
- 配套：批注抽取脚本复用 `sap-comment-review` 的 `scripts/extract.py` 与 `scripts/verify.py`，一并装或改路径

## 安装

一个目录三种装法，`SKILL.md` 与 `agents/openai.yaml` 都是通用格式，不需要改文件。

| Agent | 装到哪 | 命令 |
| --- | --- | --- |
| Codex（用户级，所有仓库可用） | `~/.agents/skills/tfl-framework-review` | `git clone https://github.com/LawrenZzz/tfl-framework-review.git "$env:USERPROFILE\.agents\skills\tfl-framework-review"` |
| Codex（仓库级，团队共享） | `<repo>/.agents/skills/tfl-framework-review` | 装到仓库里，Codex 从 CWD 向上扫 `.agents/skills` |
| Claude Code | `~/.claude/skills/tfl-framework-review` | 同上，换路径即可 |
| DSH | `~/.dsh/skills/tfl-framework-review` | 同上，换路径即可 |

PowerShell 版（Codex 用户级）：

```powershell
git clone https://github.com/LawrenZzz/tfl-framework-review.git "$env:USERPROFILE\.agents\skills\tfl-framework-review"
```

也可以让 Codex 自己装：`$skill-installer` 然后说「从 https://github.com/LawrenZzz/tfl-framework-review 装这个技能」。装完 Codex 自动识别；没出现就重启。

更新：`git -C <安装目录> pull`。

其它 agent：把 `SKILL.md` 挂进 `AGENTS.md` / 系统提示，`references/` 与 `scripts/` 用绝对路径引用。

## 怎么用

给它框架文件和对应的 SAP，说清三件事：署名用谁、从哪个时间点开始算、这轮改哪些意见。

```
@某研究-TFL框架-V0.3.docx 按刚修订的 SAP 改一遍框架，署名用文档里已有的统计师，
只看 11-27 之后没回复的批注，能直接改的直接改，最后出一份逐表核对 md。
```

它会先报一份待改清单给你确认，再动稿。

## 目录

```
SKILL.md                              主文件：铁律 9 条 + 流程 + 脚本 + 常见坑
AGENTS.md                             兜底：被 clone 成普通仓库时，Codex 靠它找到 SKILL.md
agents/openai.yaml                    Codex/ChatGPT 桌面端的展示名、简介、默认提示语
references/template-format-rules.md   模版库格式规则（表头、框线、字号、注释）
scripts/
  tfl_dump.py      抽表与表题
  tfl_comments.py  批注线程与落点
  tfl_packet.py    生成待处理清单
  tfl_edit.py      底层 XML 手术（officecli 表达不了的场景）
  tpl_rules.py     模版格式对照
```

## License

MIT
