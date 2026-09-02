# OfficeCLI Rongzefu gap audit

本审计用于持续记录当前 OfficeCLI 分支相对融泽府实际工作的不足。后续自动化会参考这里的规则，把真实文件中重复出现的问题转成工具链改进。

## 本次发现

### README 仍是上游通用版

旧 README 主要介绍上游 OfficeCLI，并引用了本分支已经裁掉的 `assets/` 展示素材。它不能指导融泽府项目的日常文件处理，也不能说明 QA、日志、自动化和本地安装规则。

处理：根 README 已改为融泽府专用说明，后续每次工具链规则变化都要同步更新。

### 中文正式函件会触发通用格式噪音

`officecli view issues` 对中文正式函件会提示空段落、首行缩进、连续空格、CJK/Latin 混合标点等问题。对融泽府函件来说，其中一部分是正常版式，例如文件编号行、发文时间、落款对齐、楼栋户号、Excel 文件名和编号列表。

处理：`scripts/rzf-office-qa` 已增加项目化分类，把这类提示归到 `project-style-warning`，避免误判为 OfficeCLI 源码问题。

### 合同签章栏对齐空格曾被误判为待处理问题

2026年6月30日补跑 `outputs/contracts_20260630/` 下两份电梯合同文档时，`officecli view issues` 把 `甲方(盖章) :                 乙方(盖章):` 和 `签订日期：                    签订日期：` 这类签章栏对齐空格判成 `review`，导致摘要把合同初稿误列入 `Current Actionable Files`。这类空格属于合同签章栏的排版占位，不应默认升级为源码或生成器缺陷。

处理：融泽府 QA profile 已把合同签章栏、签订日期、法定代表人/委托代理人等对齐占位纳入 `project-style-warning` 识别范围；后续若同类文档再次出现，仅在存在真实交付风险时再转为可处理问题。

### Word 页码脏字段会把已知样式噪音重新抬成待处理问题

2026年7月6日补跑 `融泽府项目_电梯使用安全管理及维保监督作业指导书_A3困人处置增强版.docx` 时，`officecli view issues` 新出现了 `Field marked dirty with cached result`，上下文为 `{ PAGE }`。这和此前已归类的 `Field written but not evaluated` 属于同一类 Word 字段待重算信号，通常只表示文档在 Word 打开或更新目录/页码后会重渲染，不应默认升级为 `pass-with-actionable-review`。

处理：融泽府 QA profile 已把 `{ PAGE }` 页码域上的 `Field marked dirty with cached result` 也纳入 `project-style-warning`；后续只有在真实页码渲染失败、分页异常或交付成品字段结果错误时，才转为可处理问题。

### Word 表格属性 schema 失败缺少生成器归属

2026年7月7日补跑 `融泽府二期大面积停电突发事件事故报告_精简版_20260707.docx` 时，`officecli validate` 报 22 个结构错误，集中在 `w:tblBorders` 出现在 schema 不接受的位置、`w:shd` 出现在错误顺序或缺少 `w:val`。这不是正文内容判断问题，也不是中文函件样式噪音，而是 Word 表格属性 OOXML 写法需要由生成器或模板规范化。

处理：`scripts/rzf-office-qa` 和 `scripts/rzf-summarize-issues` 现在会把这类表格属性 schema 失败归入 `validation-schema` / `rongzefu-generator`，摘要会继续保留在当前修复队列，但下一步指向生成器或模板，而不是泛化成人工复核。

### Excel 行高溢出应进入版式生成器队列

2026年7月7日补跑 `融泽府毛坯装修分工表_20260706.xlsx` 时，`officecli view issues` 发现 H12:J12、H13:J13 合并单元格行高不足，并给出 `suggest.rowHeight`。这类问题会影响交付表格可读性，不能像正式函件的文件编号、落款空格一样归为项目样式噪音。

处理：融泽府 QA 分类器已把 `text overflow` 且带 `suggest.rowHeight`、`customHeight=false`、`height=auto` 或 `autoFit=true` 自动适配建议的问题归为 `format-review` / `rongzefu-generator`，提示后续生成分工表、台账或照片表时设置足够行高或放开行高自动适配。2026年7月25日源码侧新增 `xlsx row` 自动行高入口：`officecli set <file> '/Sheet/row[N]' --prop customHeight=false`、`--prop height=auto` 或 `--prop autoFit=true` 会清除 `Row @ht/@customHeight`，让 Excel/WPS 打开时重新按内容适配非合并单元格行高。摘要展示层会把旧日志里的 `clear customHeight` 口径归并到当前可执行命令，但不改写 `.officecli-rzf/issues.jsonl` 原始记录。

### 当前失败簇曾优先显示验证通过结论

2026年7月12日补跑设备房标准化改造文件后，`Current Failure Clusters` 仍保留 `融泽府毛坯装修分工表_20260706.xlsx` 的 `view issues: Found 2 issue(s)`。该文件 `validate` 已通过，但 `view issues` 的合并单元格溢出仍是当前可处理问题；旧摘要在失败簇说明里优先读取 `validate_analysis`，因此把该簇显示成 `none` / `validation passed`，和 `format-review` / `rongzefu-generator` 的真实修复归属不一致。

处理：`scripts/rzf-summarize-issues` 现在会先使用可处理的验证失败；若验证通过但 `view issues` 仍有 actionable findings，则用第一条可处理 issue 的 `fix_layer` 和 `reason` 说明当前失败簇，避免把版式生成器问题误写成无修复层。

### 问题日志原来缺少修复归属

早期日志只能看到 `format-review` 或 `review`，不能判断该改 OfficeCLI 源码、生成脚本、QA 规则，还是只需要人工确认。

处理：QA 日志现在记录 `qa_status`、`actionable`、`known_project_warning_count`、`issue_analysis` 和 `fix_layer`。

### 重复问题识别之前不完整

近期真实日志里，同一份 `2026-06-21` 保温板函件被重复 QA 记录过，且 `2026-06-22` 的烟道函也重复出现同类正式函件样式告警。旧摘要脚本对早期缺少 `qa_status`、`issue_analysis` 的日志行回退不足，容易低估重复度。

处理：`scripts/rzf-summarize-issues` 现在会从旧 `view issues` 输出回推分类，并在摘要中显式标出同一文件重复检查和跨文件高频问题模式。

### 重复问题不够醒目

同一份函件多次复查、不同函件反复出现相同的中文正式函件警告时，如果汇总只看总量，就很难区分“新问题”与“已知噪音”。

处理：`scripts/rzf-summarize-issues` 现在额外汇总重复文件检查和高频问题模式，优先帮助自动化判断是否只是重复的项目警告。

### 重复复检缺少“状态未变化”提示

同一文件多次进入 QA 日志时，旧摘要虽然能显示重复次数，但还不能直接看出这些复检是否带来了状态变化。自动化据此回看时，容易把“再次确认同样结果”误当作新增处理进展。

处理：`scripts/rzf-summarize-issues` 现在额外输出 `Stable Repeated File Checks`，把多次复检且验证状态、QA 状态、可操作问题数、项目警告数都未变化的文件单独列出来。

### 历史项目样式告警总量会被重复复检抬高

2026年7月23日补跑 A4 电梯作业指导书主文件和 `...完整版 2.docx` 时，两份文件最新状态均为 `pass-with-project-warnings`，且属于 no-delta 重复复检。旧摘要顶部只有 `Known project warning count`，这个数字会随重复 QA 继续累计，容易被误读成当前工作区新增了同等规模的风险。

处理：`scripts/rzf-summarize-issues` 顶部现在同时输出 `Historical known project warning count` 和 `Latest-state known project warning count`。前者用于观察历史噪音和重复模式，后者才用于判断各文件最新状态下的项目样式告警规模。

### 历史失效件缺少“优先重生成”提示

像 `关于定期函告融泽府项目电梯前期问题统计情况的函_20260621.docx` 这类旧批次文件，可能会稳定停留在 `fail-validation`，但当前生成器已经能够在隔离目录重建出可通过 `officecli validate` 的同名函件。若摘要仍把它列进 `Current actionable files`，自动化就容易先去怀疑 OfficeCLI 源码，而不是先执行重生成核验。

处理：`scripts/rzf-summarize-issues` 现在会把这类文件单独保留在 `Historical Regeneration Candidates`，并从 `Current actionable files` 中剔除，明确提示先按当前生成器或最新可编辑源重生成，再决定是否需要源码修复。
如果该历史文件在同路径下存在同名 `.md`，摘要还会直接带出可编辑源路径，减少维护时的二次追链。

### 新失败件会被过早挪进“历史重生成候选”

2026年7月4日补跑 7 月 3 日新增的垃圾桶点位函件后，摘要一度把这些“昨天刚生成、今天复检仍失败”的文件也挪进 `Historical Regeneration Candidates`，导致 `Current actionable files` 被错误清空。根因是旧规则只看“重复失败且状态未变化”，没有再判断文件本身是否已经进入历史状态。

处理：`scripts/rzf-summarize-issues` 现在只有在文件本身已陈旧的前提下，才会把稳定 `fail-validation` 文件转入 `Historical Regeneration Candidates`；新近生成且仍失败的文件继续留在 `Current actionable files`。

### 历史阈值临界提示曾出现四舍五入误读

2026年7月13日汇总时，`关于定期函告融泽府项目电梯前期问题统计情况的函_20260621.docx` 和 `关于督促融泽府项目消防安全问题限期整改的函_20260616.docx` 已接近 7 天历史阈值，但实际年龄仍略低于 7 天。旧摘要把年龄显示为一位小数，出现了 `age 7.0d < 7d historical threshold` 这种看似自相矛盾的提示。

处理：`scripts/rzf-summarize-issues` 的临界年龄提示改为两位小数，保留原有 7 天判定逻辑，但避免把 6.97 天四舍五入成 7.0 天后误导维护判断。

### `Required Types tag not found` 会把疑似解析边界误判成源文件损坏

2026年7月4日复检 3 份垃圾桶点位函件时，`officecli validate` 继续报 `Required Types tag not found`，但 ZIP 包内实际存在 `[Content_Types].xml`。这说明至少这组样本不能简单归类为“源文件丢件损坏”，而应优先视作 OfficeCLI 对某类 OOXML 根节点写法的解析边界。

处理：`scripts/rzf-office-qa` 现在会把这类信号单独标记为 `officecli-parse-bug` / `officecli-source`；`scripts/rzf-summarize-issues` 也会在摘要里显示该分类，避免维护时先去改融泽府可编辑源。2026年7月24日源码侧补充失败后重试逻辑：当 SDK 报该错误且包内 manifest 是 `<ns0:Types>` 这类命名空间等价写法时，仅标准化 `[Content_Types].xml` 根节点再重开文件。2026年9月2日复核发现，只读回归不应在原文件上执行该标准化；源码已改为用临时副本重试，避免 `validate` 推新交付物 mtime。本分支源码构建产物已经能越过该 manifest，但同一组旧文件随后暴露 `word/document.xml` 根节点 `mc:Ignorable="w14 wp14"` 引用未声明前缀的 schema 失败；该后续失败应归为 `validation-schema` / `rongzefu-generator`，避免在安装 manifest 修复后继续误开 OfficeCLI 源码任务。

### 历史可处理记录容易被误读成当前待办

摘要顶部原有 `Actionable records` 统计的是整个日志历史中出现过多少条可处理记录，不区分这些记录对应的文件当前是否已经恢复正常。随着同一文件被重新 QA 或旧问题被后续版本覆盖，这个数字会高于“当前仍待处理的文件数”，容易让自动化把历史问题误判成现状。

处理：`scripts/rzf-summarize-issues` 现在额外输出 `Current Actionable Files`，只列各文件最新一条记录里仍处于 `fail-validation` 或 `pass-with-actionable-review` 的文件；README 和 policy 也同步改成优先依据该段落判断当前问题面。

### 同类当前失败会挤占待办视野

2026年7月3日新增的一批垃圾桶点位函件变体里，有 3 份文件共享完全相同的 `Required Types tag not found` 损坏 OOXML 信号；如果摘要只平铺 `Current actionable files`，维护时会先看到“7 个待办文件”，却不容易第一眼判断其中不少只是同一失败模式的扩散。

处理：`scripts/rzf-summarize-issues` 现在额外输出 `Current Actionable Clusters`，按最新失败信号把当前待处理文件聚合展示；README、policy 和技能文档同步要求先看该段，再决定是修单一生成链路还是分别逐文件排查。

### `Required Types tag not found` 会混淆“文件损坏”和“工具解析缺陷”

2026年7月3日那 3 份垃圾桶点位函件变体在 `officecli validate` 下都报了 `Required Types tag not found`。但实际解包后，这 3 份文件都存在 `[Content_Types].xml`，而且根元素就是 `Types`。如果仍统一记成 `source-or-generator`，自动化会把更像 OfficeCLI 包根解析问题的信号错记成生成器坏件。

处理：`scripts/rzf-office-qa` 现在会在 `Required Types tag not found` 且包内确有 `[Content_Types].xml` 时，把 `validate_analysis.kind` 标成 `officecli-parse-bug`、`fix_layer` 标成 `officecli-source`；`scripts/rzf-summarize-issues` 会优先读取这层分析，后续维护可以先按 OfficeCLI 源码/解析链路复核。本分支源码已补上 `<ns0:Types>` manifest 根节点的窄范围标准化重试；如果本机活动二进制尚未安装，历史 QA 日志仍会保留旧失败记录作为安装前证据。

### 新文件未进入 QA 日志时不够明显

工作区里会持续新增函件、制度文件和审阅版文档。如果这些文件尚未运行 `scripts/rzf-office-qa`，旧摘要只会展示历史日志，容易让自动化误以为“当前没有新情况”。

处理：`scripts/rzf-summarize-issues` 现在会扫描工作区内晚于最新日志时间的 `.docx`、`.xlsx`、`.pptx` 文件，并在摘要里单列 `Recent Unlogged Office Files`，提醒先补 QA 再判断是否有新缺口。

### QA 截止线前的近期未入库文件容易被漏看

如果一批 Office 文件集中在最新一次日志写入前几天生成，但后来没有补跑 `scripts/rzf-office-qa`，旧摘要不会把它们列入 `Recent Unlogged Office Files`。这会让自动化误以为“没有新文件”，但实际上只是这些文件卡在 QA 截止时间点之前，尚未进入日志。

处理：`scripts/rzf-summarize-issues` 现在额外输出 `Recent Unlogged Backlog`，单列最新日志前 7 天内修改、但从未进入 QA 日志的工作区 Office 文件，便于优先补齐近期待办。

### 已入日志文件在最后一次 QA 后被改动时，旧状态会继续误导当前判断

像 `关于定期函告融泽府项目电梯前期问题统计情况的函_20260621.docx` 这类路径，虽然已经在 `.officecli-rzf/issues.jsonl` 里有多次 `fail-validation` 记录，但文件本身后来又被改动过。旧摘要只按“是否已入日志”区分，既不会把它列进未入库段落，也容易让人直接沿用旧 QA 结论。

处理：`scripts/rzf-summarize-issues` 现在额外输出 `Files Modified Since Latest QA`。凡是文件修改时间超过 60 秒容差后仍晚于该路径最后一次 QA 记录的，都先提示补跑 `scripts/rzf-office-qa`，并且在补 QA 前不把它纳入 `Historical Regeneration Candidates`。

### 已修改文件补 QA 后需要二次汇总确认

2026年7月17日巡检时，`融泽府项目_电梯使用安全管理及维保监督作业指导书_A4附件表单完整版.docx` 因文件修改时间晚于最后一次 QA，被摘要列入 `Files Modified Since Latest QA`。补跑 `scripts/rzf-office-qa` 后，该文件最新状态为 `pass-with-project-warnings`，没有新增可处理缺陷；再次运行 `scripts/rzf-summarize-issues --print` 后，`P0 QA coverage` 变为当前日志覆盖无新缺口。

处理：维护规则补充为闭环步骤：只补跑 QA 不够，必须再生成一次摘要并确认 `P0 QA coverage` 不再提示该文件，之后才能采信 `Current Actionable Files`、`Current Actionable Clusters` 和历史重生成队列。

### QA 日志时间与文件 mtime 只有数秒差时不应误报

2026年7月21日巡检时，`融泽府项目_电梯使用安全管理及维保监督作业指导书_A4附件表单完整版.docx` 的文件 mtime 比最新 QA 日志时间晚约 8 秒，但仍处在脚本的 60 秒写入/文件关闭容差内。旧摘要的空列表文案写成“没有晚于 QA 的修改”，容易让人误以为脚本做的是严格时间比较。

处理：摘要空列表和 P0 文案改为明确说明 60 秒容差；README、维护说明、文件政策和技能文档同步该口径。

### Word settings.xml schema 失败不应停留在泛化分流

2026年7月28日复检 `融泽府项目_电梯使用安全管理及维保监督作业指导书_A4附件表单完整版.docx` 时，`officecli validate` 对 `word/settings.xml` 一度报压缩读取异常，随后稳定到 settings schema 问题：`mc:Ignorable` 引用了未声明的 `w14`、`w15`、`w16*` 等兼容前缀，或 `w:zoom` 设置子节点顺序不符合 schema。这类错误表示文档设置部件需要 OOXML 规范化，不是中文项目样式噪音，也不能默认归为 OfficeCLI 解析 bug。

处理：`scripts/rzf-office-qa` 和 `scripts/rzf-summarize-issues` 现在会把无效 `mc:Ignorable` 前缀、未声明前缀和 `w:zoom` 设置顺序错误归入 `validation-schema` / `rongzefu-generator`，提示在生成器或修复副本中补齐 settings 命名空间声明、移除未使用的 ignorable 前缀，或按 schema 调整 settings 子节点顺序。

### 仓库内技能样例会污染未入库文件扫描

仓库 `skills/` 下保留了不少参考 `.pptx` 样例，它们不是融泽府当前交付物。如果把仓库目录整体算进“未入库 Office 文件”，摘要会混入大量和真实工作无关的噪音。

处理：`scripts/rzf-summarize-issues` 现在在未入库文件扫描和 live summary 队列中排除仓库自身路径，并忽略 `~$` Word 临时锁文件、`自动审核备份/` 里的 QA 备份副本、`.before_*` 快照、`.pre_ooxml_repair` 和 `_pre_xmlfix` 修复前备份，只保留融泽府工作区里的真实 Office 产物；若备份样本已写入 JSONL，摘要仅保留排除数量提示，不把它继续抬入 `Current Actionable Files`。

### 临时解包目录会污染未入库文件扫描

2026年7月28日巡检 A4 电梯作业指导书时，工作区根目录短暂出现 `tmpb7dkhdpx/融泽府项目_电梯使用安全管理及维保监督作业指导书_A4附件表单完整版.docx`，随后又被清理；同时还保留了 `tmpt_c02nxj/src/...` 这类临时解包目录。旧扫描规则会把这种 `tmp[a-z0-9_]{6,}` 临时路径误列进 `Recent Unlogged Office Files`。

处理：`scripts/rzf-summarize-issues` 现在会忽略路径任意部分匹配 `tmp[a-z0-9_]{6,}` 的临时目录，避免把解包/复制 scratch 当成新的融泽府交付物。

### 其他项目输出不应污染融泽府 QA 覆盖

2026年8月29日巡检时，最新 QA 截止时间仍停留在 2026年8月1日，`outputs/紫樾府会议纪要物业工作清单_20260803/` 下 4 个 Word/Excel 文件被列入 `Recent Unlogged Office Files`。这些文件路径和文件名均明确标注为紫樾府，不属于融泽府 OfficeCLI 维护队列；如果按融泽府 P0 补跑，会把跨项目材料混进本项目 QA 日志。

处理：`scripts/rzf-summarize-issues` 现在会在工作区扫描和 live summary 队列中排除路径任意部分明确包含 `紫樾府` 的 Office 文件。跨项目文件应转入对应项目流程检查，不再作为融泽府 QA 覆盖缺口。

### Excel styles.xml font 顺序失败不应停留在泛化分流

2026年7月31日复检设备房施工报价单补项建议表时，`officecli validate` 对 `xl/styles.xml` 报 1 个 schema 错误：`font` 下的 `color` 子元素顺序不被 SDK validator 接受。样本默认字体顺序为常见的 `name/family/color/sz/scheme`，Excel 可读取，`view issues` 也为 0；用副本实测后，将默认字体在校验链路中规范化为 `sz/color/name/family/scheme` 可通过验证。这不是中文项目样式噪音，也不应继续停留在泛化生成器分流。

处理：OfficeCLI 源码现在只在 `validate` 的 throwaway clone 上规范化 SpreadsheetML font 子节点顺序，不改原始工作簿；`scripts/rzf-office-qa` 和 `scripts/rzf-summarize-issues` 会把该类旧活动二进制日志归入 `officecli-validation-bug` / `officecli-source`，在摘要中进入 `P1 OfficeCLI source install/regression`，安装授权后再用活动二进制回归。

### QA 脚本默认路径曾依赖当前目录

自动化有时会从融泽府工作区根目录直接调用仓库里的 `scripts/rzf-office-qa` 或 `scripts/rzf-summarize-issues`。旧实现把 `.officecli-rzf/issues.jsonl` 和 `issue-summary.md` 解析为当前目录相对路径，导致脚本能运行但会读到空日志，或者把摘要写到仓库外，误导后续判断。

处理：两个脚本的默认日志、摘要和工作区根路径已改成按仓库自身定位；从仓库外调用时也会继续读写 `officecli-rongzefu/.officecli-rzf/`。其中 `scripts/rzf-summarize-issues` 还新增了 `--print`，便于自动化直接读取 Markdown 正文而不是只看到输出路径。

### 写文件问题缺少自动改进方案

过去摘要能列出失败文件、重复检查和修复归属，但维护者仍需要人工把这些信号整理成“先补 QA、改 OfficeCLI 源码、改融泽府生成器、调 QA 规则还是人工确认”。这一步如果每次靠临场判断，容易漏掉未入库文件、把历史记录当成当前待办，或把项目样式噪音误升级成源码问题。

处理：`scripts/rzf-summarize-issues` 现在会在摘要中生成 `Automated Improvement Plan`，把写文件过程中遇到的问题自动转成优先级、当前失败簇、重复问题和建议接入层，作为后续集成到 OfficeCLI 源码或融泽府工作流的固定入口。

### 用户指出的文档编写问题未纳入固定改正范围

以往自动化更容易记录结构校验、解析失败和样式告警，但用户反复指出并继续补充的文档质量问题同样需要进入改正范围：结构层级跳跃、事实/判断/推测混写、责任边界过泛、标准依据不落条款、整改闭环像口号、语言口径摇摆、台账字段不能闭环、Word/PPT/Excel 不联动、培训对象和动作标准不清、风险未分类、版式可读性不足、默认校验清单缺失等。

处理：扩展 `docs/rongzefu/document-writing-correction-scope.md`，并让 `scripts/rzf-summarize-issues` 在 `Automated Improvement Plan` 中输出十二类 `Document Writing Correction Scope`。后续脚本、技能和生成器维护都要把这些写作质量问题视为待改正范围。

### 本机投入使用需要明确授权

构建和推送源码不等于已经替换本机 `officecli`。替换 `/Users/xiongshijie/.local/bin/officecli` 会影响后续所有 Office 文件处理，因此必须在当前对话中得到明确授权后执行。

处理：`scripts/rzf-install-local` 保留为入口，但自动化和日常修复不得绕过确认直接替换。

### 非交互终端 PATH 不稳定

Codex 或自动化运行时不一定读取用户 shell 配置，直接调用 `officecli` 可能找不到本机二进制。

处理：脚本显式查找 `OFFICECLI` 环境变量、PATH 和 `/Users/xiongshijie/.local/bin/officecli`。

### 技能文件有同步风险

根 `SKILL.md` 和 `skills/officecli/SKILL.md` 必须保持字节一致，否则 GitHub 检查会失败。

处理：提交前需要继续跑技能一致性检查，或者在修改技能时同时复制两份。

### 旧批次函件可能滞后于当前生成器修复

2026年6月23日补跑 `scripts/rzf-office-qa` 时，`关于定期函告融泽府项目电梯前期问题统计情况的函_20260621.docx` 暴露了真实 `fail-validation`：`mc:Ignorable` 引用了未在 `word/document.xml` 根节点声明的前缀。该问题不是中文正式函件样式噪音，而是旧批次生成结果与当前生成器状态脱节的结构问题；同批电梯函件需要优先复查。

处理：摘要脚本需要把 `validate` 失败单独抬升为结构问题；对出现该报错的历史函件，应优先按当前生成脚本重新生成并重新 QA，再判断是否仍需改 OfficeCLI 源码。

## 当前改进队列

- 为中文正式函件继续补充 QA profile，减少通用英文规则带来的误判。
- 保持重复问题检测可见，避免同一份文件反复 QA 却被误认为“新问题”。
- 保持稳定重复复检可见，避免“无状态变化的再次检查”被误读成新增进展。
- 保持“历史可处理记录”和“当前仍待处理文件”分开显示，避免旧问题数量掩盖当前真实风险面。
- 保持 `Automated Improvement Plan` 可读，把日志里的写文件问题稳定转成下一步修复层级。
- 保持 `Document Writing Correction Scope` 可见，把用户指出并补充的十二类文档写作质量问题纳入后续修复。
- 保持未入日志的新 Office 文件可见，避免“未检查”被误读成“无新增问题”。
- 保持 QA 截止线附近的未入日志积压可见，避免“不是最新文件”被误读成“无需补 QA”。
- 将重复出现的 Word/Excel 结构问题优先转成 OfficeCLI 校验或生成器修复；`Required Types tag not found` / `<ns0:Types>` manifest 样本和 Excel `xl/styles.xml` font 顺序样本已有源码修复，下一步是授权安装后用活动二进制回归。
- 为 Excel 照片水印、整改台账、PPT 汇报分别积累最小真实样例。
- 把 README、维护文档、脚本行为保持同步，避免工具已变但说明没变。
- 在得到明确授权后，用本分支构建结果替换本机 `officecli`，再用真实 Office 文件回归验证。
