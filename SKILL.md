---
name: tfl-framework-review
description: 按最新 SAP 与批注意见修订临床研究的 TFL 框架（表格/清单 mock 稿 docx），以最小改动、模版库格式、只处理未解决批注为原则，输出带修订痕迹的框架稿与逐表核对记录。用于"按 SAP 改 TFL 框架""TFL 批注回复""表头框线对齐模版库"这类请求。
---

# TFL 框架修订

把一份带批注的 **TFL 框架**（每张表/清单的 mock 稿）按 **最新 SAP** 与 **本轮批注** 修订。产物是 `<原名>-<缩写><YYYYMMDD>.docx` 加一份逐表核对 md。

## 铁律（用户 2026-12-01 定，违反即返工）

1. **最小修改**：除非整表新插入，一律在原表上改字——`中心`→`研究中心` 这种只加两个字，就不要删整句重打；删一行只删那一行，不重排全表。参照 SAP 修订的字符级标准。
2. **模版库优先**：所有表都要能在公司标准宏模版库（`TFL模版库*.docx`）里找到格式对应的表；表头合并方式、框线位置、字号、注释写法都照模版库。规则见 `references/template-format-rules.md`。
3. **严格照 SAP**：表的结构、分析集、分层因素、统计方法、删失规则以最新 SAP 为准；SAP 没写而批注要求改的，先在 SAP 里确认口径，不要自造。
4. **格式统一**：同一份框架内各表的分组列写法、表头层级、注释编号、字号必须一致；新表向同章节老表看齐。
5. **只看未解决**：首轮只读本轮（最新日期）批注 + 以往未解决且对方明确要求修改的批注；`w15:done="1"` 的已解决线程一律不回复、不改稿。
6. **可续跑**：再次修订时，已被人工改过的段落不要动；脚本按"段落文本 + 修订作者"识别人工改动，跳过。
7. **一切写入走 officecli**；officecli 表达不了的（run 级 ins/del 切分、按行删除）才用 `scripts/tfl_edit.py`，且改完必 `officecli validate`。
8. **产物命名**：`<源文件名去掉扩展名>-zpj<YYYYMMDD>.docx`，与修订 SAP 的命名规则一致（例：`江西青峰-GP681片高危-SAP-TFL框架-V0.3_20261029_sponsor-zpj20261201.docx`）。源文件只读，绝不覆盖；中间工作文件一律放工作区根目录的 `_AI过程文件\<YYYYMMDD>_TFL修订\`（见 `ai-workfile-hygiene` skill），不要建在 `05_SAP & TFLs` 这类业务目录里，交付前确认最终产物在项目目录里且名字带 `-zpj<日期>`。
9. **一个 SAP 对应一份 TFL，有几份 SAP 就改几份 TFL**：主 SAP 对应主框架，PK/POPPK 等附件 SAP 对应各自的「附件TFL」。开工前先把目录里所有 `*TFL*.docx`、`*附件TFL*` 列一遍，逐份确认它的上级 SAP 是哪份、本轮有没有修订；只改主框架算漏交。

## 流程

```
0. 列清单  dir *TFL*.docx / *附件TFL*.docx                 # 主框架 + 各附件 TFL，一份 SAP 对一份 TFL
1. 清点    python scripts/tfl_dump.py <docx> tables        # 121 张表 + 标题
           python scripts/extract.py <docx> dump.json       # 批注/线程（复用 sap-comment-review 的 extract.py）
2. 取件    python scripts/tfl_packet.py dump.json packet.txt 2026-11-01
           只看 RECENT 线程 + OLD 里对方仍要求改的
3. 对表    逐条批注 → 落到具体表/行/单元格；同时对照最新 SAP 找"SAP 改了但框架没改"的漏网
4. 选模版  给每张要动的表标注模版号（F_G1_QUANCOM_01_N_N 等）
5. 改稿    officecli set/add/remove；批量写 batch JSON；修订留痕 revision.author/date
6. 校验    officecli validate + python ../sap-comment-review/scripts/verify.py <docx> --author <本人> --prefix "【统计-" --expect-replies N
7. 出记录  逐表 md：表号+标题 → 批注人/日期 → 改动前 → 改动后 → 依据 → 是否需确认
8. 交付    产物另存为 <原名>-zpj<YYYYMMDD>.docx 放回源文件旁边；工作脚本进 _AI过程文件\<YYYYMMDD>_TFL修订\（ai-workfile-hygiene）
```

**分层/亚组先判生死**：SAP 改掉某个分层（如 12–17 岁并入＜65 岁）时，框架里该层的**表、图、K-M 曲线、注解**要一起删，不能只改表题。判断方法是拿最新 SAP 搜该层关键词（如「青少年」），SAP 里 0 命中就是作废。标题里的括号全角「（成人）」和半角「(成人)」两种写法都要匹配。

**SAP 新增分层时怎么加块**：在表里找到同构的既有分层块（一行的项目名 + 8 行指标 + 1 行间隔），整块 9 行深拷贝作为模板，按 SAP 顺序逐块插入；每块首行写新分层名，其余 8 行清空文字但保留指标名（指标行本来就在第二列，只需清第一列）。两个分析物（原型药与代谢物）要各自重复一遍。

## 该改 / 不该改

| 批注类型 | 处置 |
|---|---|
| "删除 P 值/统计量/统计方法" | 删该表的统计方法行、统计量行、P 值行；表头列同步删；注释里相关说明一起删 |
| "按 SAP 调整分层/人群" | 先改表题括注（如 `（≥65岁）`），再改表头分组列与行标签；与 SAP 逐字对齐 |
| "增加差值及 95%CI" | 在描述统计后增加"率差(95%CI)"行或列，按模版库 `QUALCOM` 结构 |
| "删失原因要写清" | 在表下注释按 SAP 的删失规则逐条列，不新增列 |
| "重复行删除/只保留一处" | 删重复行，保留第一处；表题只保留一条 |
| "全文改某词"（如受试者→参与者） | 全文统一替换，用修订痕迹；先统计条数再执行 |
| 已解决（done）线程 | 不动 |
| 纯提问、无改动要求 | 只回复，不改表 |

## XML 手术清单（只做 officecli 表达式做不到的事）

officecli 能做的（改字、加行、删行、加注释段落）一律先用 officecli；下面几类只能拿 lxml 直改 `word/document.xml`，改完必须 `officecli close` → `officecli validate`：

1. **整行删除留痕**：`w:trPr` 加 `w:del`（排在 `w:trPrChange` 前）。
2. **run 级字符替换留痕**：拆成 `w:del`(delText) + `w:ins`(t)，`rPr` 深拷贝并去掉 `rPrChange`。
3. **跨 run 的整句改写**：先按 run 逐段匹配；匹配不到（文字被拆散）就「整段删光 + 末尾插一条 `w:ins`」。
4. **克隆行/表**：深拷贝后清掉所有 `*Change` 与重复 `w:id`。
5. **批注锚点修复**：`commentRangeEnd` 落到表格元素下 → 移回单元格段落；`w15:paraIdParent` 指错段落 → 改 `commentsExtended.xml`。

## 常见坑

| 现象 | 原因 | 处理 |
|---|---|---|
| 表头分组列错位 | `gridSpan` 改了但 `tblGrid` 列数没改 | 先改 `tblGrid/gridCol`，再改每行 `tcW` 与 `gridSpan` 之和 |
| 新加行后框线断掉 | 新行没拷 `tcBorders` | 新行从同组相邻行整行深拷贝，只改文字 |
| 表头不跨页重复 | 缺 `trPr/tblHeader` | 每个表头行都加 |
| 删行后批注掉锚点 | 行内有 `commentRangeStart` | 保留行、清空内容，或先迁移锚点 |
| 字号被 officecli 改掉 | officecli 存盘重写 styles | 收尾后 `officecli validate`，必要时 `tfl_comments.py` 修 |
| 表格宽度变窄 | 只改了 `tcW` 没改 `tblW pct` | `tblW` 保持 `pct 5000` |
| `validate` 报 `unexpected child element ...:del`（行级） | `w:trPr` 里 `w:del` 排到了 `w:trPrChange` 后面 | OOXML 规定 `w:trPr` 子元素顺序固定，`w:del` 必须在 `w:trPrChange` **之前**；改完统一重排一次 |
| 同上，但报错行是段内文字 | 只写了 `<w:r><w:delText>`，忘了外面包 `<w:del>` | 每个 `delText` run 必须被 `w:del` 包住；批量包一层再 validate |
| `w:id should have unique value` 大面积报错 | 深拷贝 `rPr`/整行时把 `w:rPrChange`、`w:pPrChange`、`w:tcPrChange`、`w:trPrChange` 一起复制了 | 拷贝 `rPr` 后删掉其中的 `*Change`；克隆整行后扫一遍行内所有 `*Change` 清空 |
| 表题按 `w:t` 搜「表14.1.2.15」搜不到 | 表号是 **SEQ 域**（`w:fldSimple`/`instrText`），不在 `w:t` 里 | 用「表格在 body 里的序号」定位（第 N 张 `w:tbl`），再取它前面第一个非空段落当标题 |
| `os.replace()` 报 `PermissionError [WinError 5]` | officecli resident 仍持有文件句柄 | 先 `officecli close <file>`，再用 `shutil.copyfile` + `os.remove` 落盘（别用 `os.replace`） |
| `officecli batch <file> edits.json` 报 `Unrecognized command or argument` | batch 的 JSON 必须走 `--input` | `officecli batch <file> --input edits.json --best-effort` |
| 删除带批注的段落/行后 `extract.py` 崩 `KeyError: 'XXXXXXXX'` | 批注的 `w14:paraId` 指向已被删掉的段落 | 删之前先存一份 dump；报告用的锚点用旧 dump，回复用 officecli 读当前 `anchoredTo` |
| 回复挂上了但 `verify.py` 报「未挂到正文锚点线程上」 | 父批注是多段落时，officecli 写的 `w15:paraIdParent` 指向父批注**第一段**，而 Word/`verify` 认**最后一段** | 直接改 `commentsExtended.xml`：把该回复的 `w15:paraIdParent` 换成父批注最后一个 `w:p` 的 `w14:paraId` |
| 同一处 `commentRangeEnd` 是 `w:tbl` 的直接子元素 | 既往编辑把范围结束符留在表格元素下，Word 里看不到锚点 | 把它移到该表对应单元格段落里、紧跟 `commentReference` 的 run 之后 |
| 克隆行报 `w:id should have unique value` | 整行深拷贝带进了 `rPrChange`/`trPrChange`/`tcPrChange` 及其 `w:id` | 克隆后遍历一遍，凡标签名以 `Change` 结尾的整条删除；剩下的 `ins`/`del` 重新分配 `w:id` |
| 克隆行报 `unexpected child element w:ins` | 模板块里原本就有 `w:del`，克隆后 `trPr` 里出现 `del` 在 `ins` 之前 | `w:trPr` 顺序固定为 …`cantSplit`,`jc`,`hidden`,`ins`,`del`,`trPrChange`；克隆时先清空 `ins`/`del`/`trPrChange` 再追加一条 `ins` |
| 连续插入 5 个分层块，顺序倒过来了 | 每次都插在「模板块最后一行之后」这个固定元素位置，后来的插到前面 | 用整数游标：先算一次插入点索引，每插一行 `cursor += 1`，按顺序插 |

## 脚本

| 脚本 | 用途 |
|---|---|
| `scripts/tfl_dump.py <docx> heads\|tables\|all <lo> <hi>` | 结构、表清单、区间明细 |
| `scripts/tfl_packet.py <dump.json> <out.txt> <since>` | 把未解决线程按文档顺序摊成可读文本（含锚点所在表与前后行） |
| `scripts/tpl_rules.py <模版库.docx>` | 从模版库实测格式规则与分布 |
| `scripts/tfl_edit.py <docx> <edits.py>` | 批量字符级 ins/del、整行删除、整段插入（带修订痕迹） |
| `scripts/tfl_check.py <docx> [--tpl 模版库]` | 表数/表头/框线/字号一致性 + 修订与批注点数 |
| `scripts/tfl_comments.py` | 批注计数、孤儿修复、时区统一、已解决线程识别 |
