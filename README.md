# 项目 Office 工作助手

这是 XXTX-TOP 维护的跨项目 OfficeCLI 和 Codex 插件。每个项目可以单独保留正式名称、别名、Word 信纸、Excel 台账和 PowerPoint 模板。已有的融泽府专用脚本与历史检查记录继续用于该项目。

## 在不同项目中使用

安装并启用插件后可以直接说“按项目模板起草采购请示，文号留空”“用这个项目的信纸起草函件”“按专业把原始照片整理成台账”“把两期数据做成可编辑的汇报图”。初次安装命令、项目设置和可运行示例见[跨项目使用说明](docs/project-office.md)。

| 场景 | 命令 |
| --- | --- |
| 查看文件夹使用哪个项目 | `officecli project show --dir 项目目录 --json` |
| 用登记的模板生成新的 Word、Excel 或 PPT | `officecli project render 函件 --dir 项目目录 --data 字段.json --out 新函件.docx` |
| 从明细做带原始行号、分类分表及照片的台账 | `officecli project ledger 记录.csv --group 专业 --photo-column 照片 --out 台账.xlsx` |
| 对照保存后的结构、模板字段、公式或图片锚点 | `officecli project check 成稿.xlsx --json` |

## 当前分支版本

`1.0.116-rzf.20261205.1` 基于本仓库的 OfficeCLI 源码。进入本仓库执行 `scripts/rzf-install-local`，再用 `command -v officecli` 和 `officecli --version` 核对活动版本。融泽府构建通过此仓库更新，保留项目校验修复及内嵌技能。

| 工作场景 | 查看内嵌规则 | 本版核对内容 |
| --- | --- | --- |
| 照片台账、五方对讲复测 | `officecli load_skill excel` | 原始行与原图、重复点位、实际通话、整改与复测佐证 |
| 业主装修手册、函件、签收表 | `officecli load_skill word`、`officecli load_skill word-form` | 签收与阅读分项确认、版本附件、签约方与经办部门、费用依据 |
| 查验图册、进度汇报 | `officecli load_skill pptx` | 图片旁标注位置与问题、历次记录、交付影响与时间节点 |

## Word 排版、台账比较与可编辑汇报

macOS / Linux 在本仓库运行 `scripts/rzf-install-engines` 安装本地引擎，再运行 `scripts/rzf-install-local` 构建 OfficeCLI。引擎安装需要 Python 3.11+。可用 `OFFICECLI_PYTHON` 指定解释器。Windows 可在虚拟环境中执行 `python -m pip install -r integrations/requirements.txt`，将 `OFFICECLI_TOOLS_BIN` 指向其 Scripts 目录，并用 `OFFICECLI_FOFFICE` 指向 F-Office v0.4.2 的 Windows 可执行文件。

| 用途 | 命令示例 | 输出 |
| --- | --- | --- |
| 查看 Word 分页 | `officecli view 函件.docx layout --json` | 总页数、段落/表格地址及页码范围。可用 `--page 2-3` 或 `--at t1/r2/c1` 缩小范围 |
| 比较两版签收页 | `officecli view 原稿.docx layout --compare 修订.docx --out 差异图 --json` | 新增、删除、变化的页码和变化区域。指定目录时输出局部 PNG |
| 导出版式样本 | `officecli view 修订.docx pdf --render foffice --out 签收页.pdf` | 本地生成全页 PDF，目标文件须为新路径 |
| 把分页结果写入项目 QA | `scripts/rzf-office-qa 函件.docx --layout --json` | 页数、跨页表格、字体提示，以及排版检查是否完成 |
| 比较台账 | `officecli diff 上期.xlsx 本期.xlsx --sheet 总表 --header-row 2 --key 编号 --html 对照.html --json` | 工作表、行、列和单元格变化，带前后地址，可搜索的并排报告 |
| 启动 Excel MCP | `officecli mcp excel --allow-dir "/path/to/workbooks"` | 标准输入输出协议，供 MCP 客户端连接。可加 `--read-only`，或用 `--tools` 选择工具组 |
| 从提纲生成 PPT | `officecli deck 汇报.json --out 工程汇报.pptx` | 16∶9 可编辑页面，支持逐页讲稿、照片图注和 PowerPoint 表格 |

Word 使用 [F-Office v0.4.2](https://github.com/osolmaz/f-office/releases/tag/v0.4.2) 在已保存的文件上按 `word-win` 目标排版。编辑中的文件请先保存。优先使用 `--fonts 字体目录`，其次读取 `OFFICECLI_FONTS`。标准安装的 macOS Word 会提供本机 DFonts 字体目录，OfficeCLI 自动将其传给排版引擎。复核中文合同和签收页时，将字体替换提示与实际 Word/WPS 打印版对照。OfficeCLI 原有的 OpenXML 结构校验继续单独报告。`view ... layout --compare` 成功完成比较时退出码为 0，即使两版存在差异。

台账比较借鉴 [ExcelMerge](https://github.com/skanmera/ExcelMerge) 的行列和单元格对照方式。两版按同名工作表及表头匹配；无主键时，先按两边共有列的相同行寻找对应关系，再在相邻区间内配对。建议用稳定且唯一的编号比较调序台账。第一行默认为表头，纯数据可设 `--header-row 0`。支持 XLSX/XLSM、XLS、UTF-8 CSV/TSV。比较 OOXML 工作簿的公式文本和常量，旧 XLS 读取已保存的公式结果。空白行、单元格样式、图片及宏不在数据差异范围内。HTML 报告保存在指定位置，含工作簿原值。

Excel MCP 使用 [excel-mcp-server v2.3.9](https://github.com/haris-musa/excel-mcp-server/releases/tag/v2.3.9)。客户端配置的 command 填本机 `officecli` 绝对路径，args 填 `["mcp","excel","--allow-dir","工作簿目录的绝对路径"]`。无目录参数或环境配置时，使用启动时的当前目录。该入口可直接调用上游工作簿、公式、表格和图表工具。

PPT 借鉴 [LandPPT 的结构化内容与版式匹配](https://github.com/sligter/LandPPT/tree/041147dcdf515ba1d57354d44e30854cd3a8c96d/src/landppt/services/template_package)。由 Codex 或用户先拟定提纲，导出时在本地按内容选版式。以下示例保存为 UTF-8 JSON 即可生成。照片页使用相对提纲文件的本地 `image`、`caption` 和可选 `points`。也可显式指定 `layout` 为 `cover`、`points`、`photo` 或 `table`。内容超出版式容量时会提示拆页并给出页号。

```json
{
  "slides": [
    {"title": "工程交付复核", "subtitle": "本周现场工作安排"},
    {"title": "复测安排", "points": ["逐梯核对通话与来电位置", "保留复测日期与证据"], "notes": "说明本次复测范围。"},
    {"title": "现场记录", "table": [["点位", "复测结果"], ["示例点位", "待复测"]]}
  ]
}
```

### 整页图与 Codex PPT 工程

按照 [Codex PPT Skill 的工程目录约定](https://github.com/ningzimu/codex-ppt-skill)，`officecli deck 项目目录 --out 视觉汇报.pptx` 读取 `origin_image/slide_01.png` 等已定稿页面，按数字顺序组装，并将 `speech.md` 中 `## Slide 1: 标题` 或 `## 第1页：标题` 下的讲稿写入对应页的演讲者备注。支持 PNG、JPEG、GIF 和 BMP，忽略样张及草稿文件。首图为 4∶3 时采用 4∶3，否则使用 16∶9。图片等比居中，页码必须连续。单页图片中的文字随整图编辑。JSON 提纲也可以加入 `{"layout":"full-image","title":"交付流程","image":"流程图.png","notes":"说明流程节点。"}`，与原生可编辑表格混排。图像生成和样张校对由 Codex 按内嵌 PPT 技能完成，组装命令只读取本地定稿。

整套联测请在 [GitHub Actions 的 Project Office integration](https://github.com/XXTX-TOP/officecli-rongzefu/actions/workflows/project-office.yml) 运行。托管环境里构建 OfficeCLI，用合成资料创建 Word、Excel、PowerPoint 样例，重开核对并在摘要中记录插件提交和文书引擎版本。本机只做轻量检查与必要的私有原稿复核。

## 融泽府项目的维护规则

融泽府后续所有 Word、Excel、PowerPoint 文件，默认先用本仓库的 OfficeCLI 工作流处理。

- 能用 OfficeCLI 读取、校验、预览、导出、分析的，先走 OfficeCLI。
- 处理过程中遇到的问题要记录到 `.officecli-rzf/issues.jsonl`，不要只做一次性口头备注。
- 重复出现的问题要转成三类改进：OfficeCLI 源码、融泽府生成脚本、技能或 README 文档。
- 同一文件的重复 QA 记录和跨文件重复样式告警，都要通过 `scripts/rzf-summarize-issues` 显式识别。
- 对同一文件重复复检但状态未变化的情况，也要在摘要里单独标出，避免把“重复确认”误看成“新增进展”。
- 摘要里的 `Automated Improvement Plan` 会把写文件过程中暴露的问题自动转成优先级、修复归属和下一步动作，维护时先按这里分流。
- 用户历次指出并补充的十二类文档编写风险已纳入 `docs/rongzefu/document-writing-correction-scope.md`；后续文档修订必须按该范围检查，不只修技术报错。
- 摘要里的 `Actionable records` 代表历史日志中出现过的可处理记录总数，不等于当前仍待处理的文件数；判断现状要优先看 `Current actionable files`。
- 摘要里的 `Historical known project warning count` 是历史累计信号，会随 no-delta 重复 QA 增长；判断当前项目样式告警规模要看 `Latest-state known project warning count`。
- 摘要里的 `P1 OfficeCLI source install/regression` 表示历史日志仍来自旧活动二进制，但本分支源码已准备好相应修复；下一步是授权安装后用活动二进制回归，不要重复开同一个源码修复。
- `Current Actionable Clusters` 会把当前待处理文件按最新失败信号聚合，先看这里能更快分清是“同一类问题扩散到多个文件”，还是“确实有多类新问题并行出现”。
- `Current actionable files` 只保留最新状态下仍需真实修复的文件；已被识别为 `Historical Regeneration Candidates` 的稳定历史失效件不再混入这里。
- 对持续 `fail-validation` 且多次复检无变化的历史文件，也要在摘要里单独标成 `Historical Regeneration Candidates`，优先提示按当前生成器或最新可编辑源重生成，而不是直接怀疑 OfficeCLI 源码。
  这里的“历史”要按文件本身是否已经陈旧判断，不能把昨天刚生成、今天第二次复检仍失败的文件直接移出当前待办。
  如果同路径存在同名 `.md`，摘要应直接带出该可编辑源路径，减少人工追溯。
- 如果某个文件在“该路径最后一次 QA 记录”之后超过脚本 60 秒容差又被修改，摘要也要单独列到 `Files Modified Since Latest QA`；这类文件在补跑 `scripts/rzf-office-qa` 之前，不能把旧日志状态当成当前事实。补跑后必须重新运行 `scripts/rzf-summarize-issues --print`，确认 `P0 QA coverage` 不再提示该文件。
- 如果 `validate` 报 `Required Types tag not found`，但包内实际存在 `[Content_Types].xml`，先按 OfficeCLI 解析边界处理，不要直接把它归为源文件已损坏。本分支源码会在该错误出现时把 `<ns0:Types>` 这类 OPC manifest 根节点窄范围标准化后重试；只读命令走临时副本，不应改动原文件 mtime；在用户授权安装前，本机活动二进制仍可能继续记录旧信号。
- 如果 Excel `xl/styles.xml` 在 `font` 下因 `color` 子元素顺序触发 schema 失败，先按 OfficeCLI validator 兼容边界处理。本分支源码会只在校验用 clone 上规范化 SpreadsheetML font 子节点顺序，不改原始工作簿；在用户授权安装前，本机活动二进制仍可能继续记录旧信号。
- 工作区里新生成但尚未写入 QA 日志的 Office 文件，也要通过 `scripts/rzf-summarize-issues` 显式标出，避免把“没检”误看成“没问题”。
- 如果最新日志时间点之前几天内已经产出了不少 Office 文件，但它们从未进入 QA 日志，也要在摘要里的 `Recent Unlogged Backlog` 单独提示，避免把“卡在 QA 截止线前的积压”误看成“当前工作区很干净”。
- `Recent Unlogged Office Files`、`Recent Unlogged Backlog` 和当前修复队列只看融泽府工作区真实交付物，不把仓库内技能样例 `.pptx`、`~$` Word 临时锁文件、`自动审核备份/` 里的 QA 备份副本、`.before_*`、`.pre_ooxml_repair`、`_pre_xmlfix` 修复前备份、明确标注为紫樾府等非融泽府项目的 Office 输出，或 `tmp[a-z0-9_]{6,}` 这类临时解包目录混进待办噪音里；若这类备份或非交付样本已入日志，摘要只保留总数提示，不把它计入 live 队列。
- 本地 `officecli` 可执行文件要来自这个分支，但替换 `~/.local/bin/officecli` 前必须得到明确授权。
- GitHub 仓库和本地工具链要一起迭代，不能只停留在临时文件。

## 当前环境

- GitHub 仓库：`https://github.com/XXTX-TOP/officecli-rongzefu`
- 本地仓库：`/Users/xiongshijie/Documents/融泽府问题汇总/officecli-rongzefu`
- 当前本机 OfficeCLI：`/Users/xiongshijie/.local/bin/officecli`
- 用户级 .NET SDK：`/Users/xiongshijie/.dotnet/dotnet`
- 项目规则文档：`docs/rongzefu/office-file-policy.md`
- 文档编写改正范围：`docs/rongzefu/document-writing-correction-scope.md`
- 维护说明：`docs/rongzefu-maintenance.md`
- 短板审计：`docs/rongzefu/officecli-gap-audit.md`

## 日常使用

检查一个 Office 文件：

```bash
scripts/rzf-office-qa "/path/to/file.docx"
```

检查多个文件：

```bash
scripts/rzf-office-qa "/path/to/a.docx" "/path/to/b.xlsx" "/path/to/c.pptx"
```

生成问题汇总：

```bash
scripts/rzf-summarize-issues --print
```

默认会把 Markdown 摘要写到 `officecli-rongzefu/.officecli-rzf/issue-summary.md`，并先在终端打印该路径；加 `--print` 会同时把摘要正文打印出来。

也可以从仓库外直接调用，默认仍会写回本仓库的 `.officecli-rzf/`：

```bash
/Users/xiongshijie/Documents/融泽府问题汇总/officecli-rongzefu/scripts/rzf-summarize-issues --print
```

构建并安装本分支到本机：

```bash
scripts/rzf-install-local
```

注意：安装脚本会替换 `~/.local/bin/officecli`。这一步影响后续所有 Office 文件处理，必须先确认。

## 迭代闭环

1. 先用 OfficeCLI 处理或检查真实 Office 文件。
2. 用 `scripts/rzf-office-qa` 记录校验、问题列表和文本样本。
3. 用 `scripts/rzf-summarize-issues` 汇总近期问题，重点看 `Automated Improvement Plan`、`Current Actionable Clusters`、`Current actionable files`、重复检查、稳定重复检查、`Historical Regeneration Candidates` 和重复警告模式。
   顶部历史项目样式告警数用于判断长期噪音规模，最新状态告警数才用于判断当前工作区风险面。
   同时关注“Recent Unlogged Office Files”和“Recent Unlogged Backlog”段落，补齐最新产物和 QA 截止线附近的未入库文件。
   若出现 `Files Modified Since Latest QA`，先对这些路径补跑 QA，再重新生成摘要确认 `P0 QA coverage` 清零，之后才决定它们应留在当前队列还是进入历史重生成判断；少于 60 秒的日志写入/文件关闭时间差按脚本容差处理，不单独触发 stale 队列。
   若 `Current actionable files` 为空但仍存在 `Historical Regeneration Candidates`，先按当前生成器或最新可编辑源重生成，不要直接开 OfficeCLI 源码修复。
   若出现 `P1 OfficeCLI source install/regression`，说明源码修复已在分支中，下一步是取得安装授权并用活动二进制重跑对应样本。
4. 判断问题归属：
   - 文件结构无效、解析失败、工具误报：改 OfficeCLI 源码或 QA 规则。
   - 函件格式、措辞、编号、落款、台账字段：改融泽府生成脚本。
   - 结构层级、事实证据、责任边界、标准依据、整改闭环、语言口径、台账字段、Word/PPT/Excel 联动、培训、风险、版式和版本控制问题：纳入文档编写改正范围。
   - 经常忘记的操作口径：改技能文档、README 或维护文档。
5. 本地验证通过后提交到 GitHub。
6. 需要投入使用时，再构建并替换本机 `officecli`。

## 已沉淀的经验

- `SKILL.md` 和 `skills/officecli/SKILL.md` 必须字节一致，否则仓库检查会失败。
- Word 生成脚本要保留或规范化 `mc:Ignorable`，否则 `officecli validate` 会报结构问题。
- Word `document.xml` 根节点若在 `mc:Ignorable` 中引用未声明的 `w14`/`wp14` 等兼容前缀，应按生成器或修复副本的 OOXML 规范化问题处理；这通常是 `<ns0:Types>` manifest 源码修复生效后暴露出来的下一层结构问题。
- Word `settings.xml` 里的 `mc:Ignorable` 若引用了未声明的 `w14`/`w15`/`w16*` 等兼容前缀，或 `w:zoom` 等设置子节点顺序触发 schema 失败，应按生成器或修复副本的 OOXML 规范化问题处理：补齐命名空间声明、移除不再使用的 ignorable 前缀，或按 schema 调整 settings 子节点顺序，不归为 OfficeCLI 解析 bug。
- 如果 `officecli validate` 报 `Required Types tag not found`，但包内实际存在 `[Content_Types].xml`，要优先按 OfficeCLI 解析问题排查，不要直接把锅甩给融泽府生成脚本；本分支源码已准备好对 `<ns0:Types>` manifest 根节点做失败后标准化重试，且只读命令应在临时副本上完成该重试。
- 中文正式函件里，文件编号行、发文时间、公司落款、中文正文夹带楼栋户号和 Excel 文件名，会触发上游通用的格式提示。这些不一定是错误，要在融泽府 QA 规则里单独归类。
- Word 页码域若仅被标记为 dirty/cached result（如 `{ PAGE }`），也先按项目样式噪音处理；这类提示通常只表示 Word 打开后会重算字段，不默认视为待修复缺陷。
- Word 表格属性若出现 `w:tblBorders`/`w:shd` 顺序或 `w:shd` 缺少 `w:val` 的 schema 失败，先按融泽府生成器或模板 OOXML 结构问题处理。
- Excel 出现 `text overflow` 并带有 `suggest.rowHeight`、`customHeight=false`、`height=auto` 或 `autoFit=true` 自动适配建议时，属于真实版式修复信号，应路由到生成器或表格行高设置，不归入项目样式噪音；非合并单元格固定行高可用 `officecli set <file> '/Sheet/row[N]' --prop customHeight=false`、`--prop height=auto` 或 `--prop autoFit=true` 清除固定行高。
- Excel `xl/styles.xml` 若在 `font` 下因 `color` 子元素顺序触发 schema 失败，先按 OfficeCLI validator 对常见 XLSX 字体顺序过严处理；本分支源码只规范化校验副本中的 SpreadsheetML font 子节点，常见 `name/family/color/sz/scheme` 默认字体会在 clone 上按 `sz/color/name/family/scheme` 校验，不改原文件。
- 非交互终端不一定加载 `~/.zshrc`，脚本里要显式查找 `/Users/xiongshijie/.local/bin/officecli`。
- `scripts/rzf-office-qa` 和 `scripts/rzf-summarize-issues` 的默认日志与摘要路径现在按仓库自身定位，不再依赖调用时的当前目录。
- 本仓库已经裁掉上游大体积展示素材，所以 README 不能再引用 `assets/` 里的宣传图。

## 自动化方向

本仓库配合 Codex 自动化持续巡检：

- 汇总 `.officecli-rzf/issues.jsonl`，标出同一文件重复检查和高频问题模式。
- 自动生成 `Automated Improvement Plan`，把写文件中遇到的问题归入 QA 覆盖、OfficeCLI 源码、融泽府生成器、QA profile 或人工确认。
- 每次摘要同时输出 `Document Writing Correction Scope`，确保用户指出并补充的十二类写作质量问题进入改正范围。
- 审核 README、技能文档、脚本和实际输出是否脱节。
- 识别重复问题并给出低风险修复。
- 修复后运行基本校验并推送到 GitHub。
- 不在未授权时替换本机 `officecli`。

## 当前短板

最新审计见 `docs/rongzefu/officecli-gap-audit.md`。核心问题是：上游通用规则对中文物业函件有噪音，本地二进制安装需要明确确认，README 和技能文档必须持续同步，QA 日志要从“有问题”升级成“该由哪一层修”。
