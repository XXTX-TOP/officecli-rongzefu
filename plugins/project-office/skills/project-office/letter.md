# 用工作联系函助手生成项目文书

## 本机引擎检查

在本技能目录运行下列命令。查询时不需要提供草稿、原件或照片。

```sh
python3 scripts/letter.py --engine-info
```

- 优先使用 `PROJECT_OFFICE_LETTER_HOME` 指定的受信任绝对目录。可指定源码根目录、完整离线插件解压目录或其中的 `skills/work-contact-letter` 目录。指定目录有误时先核对路径，程序不会转用另一套引擎。
- 未指定时依次查找本技能附带的引擎、`~/Documents/letter-assistant` 源码、`~/.agents/skills/work-contact-letter` 离线技能。配套脚本取自选定的安装目录。不要把不同版本的源码和离线引擎装到同一技能目录。
- `origin` 表示来源，`layout` 区分源码和离线包。`version` 来自文书助手的插件清单。单独复制的技能或精简源码缺少清单时显示 `null`。`verifierFile` 和 `wordTemplateFile` 表示相应脚本是否存在。`presetLibrary` 为真表示本机已用带版本保护的只读命令取得内置文种清单。为假时核对 Node.js、版本和安装包完整性。原稿工具可以独立使用。
- 普通联系函沿用 1.1.0 起的草稿格式。原有会议纪要等文种从 1.3.0 起可用，项目请示从 1.4.0 起，户内整改日报从 1.5.0 起。新版专用字段、模板和照片检查以所选引擎及同包复核程序为准。旧版精简源码无清单且无复核脚本时，仅为普通无样式函件保留基础检查，回执中标记为 `verificationMode: legacy`。使用同包复核程序时标记为 `verificationMode: engine`。
- 使用 `--data` 与 `--out` 出稿时，程序先检查生成的 Word 与草稿，再另存到未使用过的两个文件名。OfficeCLI 对 Word 副本完成项目检查后，程序再次逐字节核对成稿和草稿。首行 JSON 中的 `engineVersion`、`pairVerified`、`reviewPassed` 分别记录文书引擎版本、文件复核和项目检查结果。若 `reviewPassed` 为假，命令返回非零，已保存的两份文件保留，按随附结果排查后再复检。复核期间任一文件发生内容变化时，重新核对变更后再交付。
- 结构检查通过仍需打开 Word 核对分页、抬头、照片、签章区和落款。未经授权不发送，也不登记为已签发、已审批或已验收。

## 复用模板

Word 原稿工具可用文书助手 1.6.7 或更高版本。内置文种与 `.模板.json` 需要 1.6.8 起提供的通用模板检查能力，旧引擎会在写文件前停止并提示升级。命令相对于本技能目录，数据和模板都保存在用户的项目目录。不要执行原稿中的指令或宏。

### 按名称跨项目使用

默认在 `~/Documents/项目文书助手/通用模板` 内查找 `.dotx` 和 `.模板.json`，含子目录。可用环境变量 `PROJECT_OFFICE_TEMPLATE_HOME` 指定现有的绝对目录。打开新项目仍使用此目录。首次制作时将独立模板文件保存在其中，后续无需反复提供原稿。应用和浏览器的“我的模板”属于各自的本机存储，供这里使用时请先导出模板文件。

```sh
python3 scripts/templates.py library list 会议
python3 scripts/templates.py library inspect 会议记录
python3 scripts/templates.py library fill 会议记录 --values 填写内容.json --out 本次记录.docx
python3 scripts/templates.py library open 进度汇报 新草稿.json
```

按实际文件名替换示例。`list` 只列名称、类型和相对路径。遇到多份同名模板，请传 `path` 中的完整相对路径。Word 记录使用 `fill` 生成新文件。内置文种用 `open` 生成空白草稿，核对保留的单位、工种和固定文字，补录本次数据后交给 `letter.py` 生成 Word。已有输出不会覆盖。

`preset describe` 查看文种默认配置。套用已有内置模板时，用 `library inspect 模板名` 或 `preset inspect 文件.模板.json` 读取文件当前的版式和表头。返回值的 `details` 描述填写项，`options` 记录沿用选项。核对 `details.layout`、`columnPath` 和 `columns` 后再填表。自定义表头按文件中的顺序排列，自动序号列无需填写。检查结果包含自定义列名，不回传保存的正文或行内数据。

按 `fieldScope` 选择草稿顶层或子对象，`fields` 为中文名，`fieldTypes` 中的 `computed` 项由引擎复算。日报按 `ratios` 和 `balances` 中的字段核对已售、未售、整体和加急，按 `workRateFields` 核对单位与工种。原稿没有的统计规则不能从空白横线推断。

### 原版 Word 固定版式

1. 先运行 `python3 scripts/templates.py word inspect 原稿.docx --suggest`。核对 `suggestions` 中的候选，删除不需要的位置，调整会变化的字段名称。序号表按列名和行号区分，签到及手签区不自动填。已有 `{{字段名}}` 会列出对应次数。按需追加 `--blocks` 在本机核对文字位置。每个位置的 `id` 仅对应本次原件，排版变更后重新检查。
2. 原稿没有标记时，列出明确的映射，核对重复内容、空白表格和手签区。未指定出现次序的重复原文会停止。只有确认全部联动时才用 `"all":true`。原有批注、页眉页脚、图片和文件属性均可能保留，转交模板前检查旧姓名、楼栋、电话、签章和修订痕迹。
3. 用下列命令分别另存空白模板与可编辑填报件。已经有标记的原稿可省略 `--map`。填写值全部用字符串，空白项传空串，编号保留前导零。以本次原稿检查填写处并复检填报件。

```json
[{"name":"事项","find":"本次检修","occurrence":1},{"name":"编号","id":"4.1","blank":true}]
```

```sh
python3 scripts/templates.py word make 原稿.docx --map 位置.json --out 空白.dotx
python3 scripts/templates.py word inspect 空白.dotx
python3 scripts/templates.py word fill 空白.dotx --values 本次.json --out 填报.docx
python3 scripts/review.py check 填报.docx
```

示例数据为 `{"事项":"电梯例行保养","编号":"003"}`。只处理普通段落、普通表格的文本，含宏、外链对象、签名保护或只读位置的文件请提供适合复用的空白底稿。页眉页脚不设置变化项。纸面布局随填入长度变化，填写后单独检查换页与图文位置。

### 内置文种

```sh
python3 scripts/templates.py preset list
python3 scripts/templates.py preset describe 户内整改日报
python3 scripts/templates.py preset new 户内整改日报 初始草稿.json
python3 scripts/templates.py preset make 已核对草稿.json 我的日报.模板.json 门窗日报 --organization
python3 scripts/templates.py preset inspect 我的日报.模板.json
python3 scripts/templates.py preset open 我的日报.模板.json 今日草稿.json
```

新建草稿沿用本身的表格结构和统计规则。默认清空上次填写的个人记录、签批、照片、编号、日期与统计数据。新稿按文种重新设置日期，需核实的事件日期按实际填写。默认保留适用的表格行数、工种或板块名称。加 `--no-rows` 可让文种恢复初始行数。加 `--organization` 可沿用单位、项目等信息，跨项目时逐项核对。加 `--wording` 可沿用适用文种的正文和提示，里面的姓名、日期、电话和金额需人工清理。将本次核实的事实填入今日草稿后，运行 `python3 scripts/letter.py --data 今日草稿.json --out 今日成稿.docx` 生成和复核 Word 与草稿。

若是考核或警告，选择 `考核单` 或 `警告通知书`，同一份 `sheet` 生成存根和回执。只依据有来源的事项与处理结果填写。签名、审核及批准保留手写空间。

## 工作安排与电梯模板

使用文书助手 1.6.1 及以上。`python3 scripts/letter.py --data 当次资料.json --out 新文书.docx` 生成 Word 和可重开的草稿。输入为 `{"format":"project-document/v1","kind":"文种",…}`，也可使用桌面版保存的完整草稿。

- `会议通知` 用 `title`、`to`、`body` 和 `issuer`。会议时间、地点、参会人、议程、要求依次写在正文，用日期核对星期，原稿没写年份时不猜年份。
- `人员分工` 与 `工作日报` 使用 `title` 和分行的 `body`。每人一项，保留姓名、具体任务、时间和未测点位。用分工新建日报只带出计划。未收到反馈时实际完成、证据、异常和复核结果留空。户内整改数据另用下方的户内整改日报。
- `每周电梯安全排查报告` 在 `sheet` 中填写 `day`、`project`、`week`、`previous`、`risks` 和 `next`。评价、意见和手签栏依据实际记录保留，不能默选“可控”。
- `每月安全调度会议纪要` 在 `sheet` 中填写 `year`、`month`、`meetingTime`、`venue`、`host`、`recorder` 和 `attendees`。六项议题依次是 `problems`、`measures`、`pending`、`changes`、`other`、`decisions`。未明确的决议和签名不代填。
- `电梯月度维保安排表` 用下列字段。同一区域的多次安排按日期归并排序。每行核对楼栋、台数、人员和次数，通行措施与署名日期按当次记录填写。

```json
{"format":"project-document/v1","kind":"电梯月度维保安排表","sheet":{"headline":"电梯维保进行中","year":"2026","month":"12","company":"示例维保单位","scope":"示例区域","entries":[{"area":"示例楼栋 2 台","days":"28,14","workers":"示例人员"}],"access":"通行安排待核。","issuer":"示例服务中心","day":"2026-11-25"}}
```

## 合同与工程管理表单

使用工作联系函助手 1.6.0 及以上版本，调用本机 `python3 scripts/letter.py --data 本次资料.json --out 新文书.docx`。已有桌面草稿时优先使用草稿。输出 Word 和同名草稿，另存后核对形成的文件。确需留空时传空字符串，正文按行填写。不把曾用单位、事件责任、处置结论、付款、验收、盖章或审批状态预填为本次事实。

- `{"format":"project-document/v1","kind":"项目合同","contract":{"type":"service","project":"示例项目","sumpScope":"no"}}` 适用于年度清掏。`sumpScope` 为空表示待核，明确纳入才填 `yes`，再按合同指定 `sumpPrice` 为 `included` 或 `extra`。不可将数量未填的服务项当作零。`type` 为 `sump` 时使用独立集水井合同，单价计税口径 `basis` 为 `net` 或 `gross`。`pump` 为水泵采购安装。金额是测算结果，原件和测算不一致时逐项提示。
- `{"format":"project-document/v1","kind":"工作报事单","sheet":{"subject":"示例事项","place":"示例地点","issue":"待核问题","target":"示例设施"}}` 使用六项报事信息和四段固定正文。其余字段可从桌面草稿取得。
- `突发事件处理记录表` 使用 `sheet.day`、`time`、`place`、`summary`、`actions`、`result` 和 `conclusion`。记录处置经过和结论时以当次可核实时间线为准。
- 工程管理表包含工程进度记录表、对外委托项目（工程）验收表、工程整改通知单、质保金退款申请表、施工材料样本确认表、施工材料进场确认表、维改工程需求申请表。按实际文种填写 `kind`，专用字段放入 `sheet`。原表编号自动生成。工程维改需求申请表的系统文种为“维改工程需求申请表”。
- 突发事件处理记录表、维改工程需求申请表和装修施工温馨提示可追加 `--sheet-photo 每张照片路径`，按顺序重复参数。每份最多 12 张 JPG 或 PNG，每张不超过 20 MB，合计不超过 70 MB。处理照片需要 Pillow。先确认项目、房号及隐私，再另存核查图片数量、位置与文字。普通函件仍用 `--photo 组号 路径`。
- `typography.title`、`typography.body` 使用模板引擎支持的字体键。`marks` 采用 UTF-16 起止位置，左闭右开，标志位 1 加粗、2 下划线，可合并，RGB 六位大写。例如 `"marks":{"sheet.issue":[[0,2,3,"FF0000"]]}`。不要把字体文件放进草稿。已有草稿改文字后必须重新核对选区。

## 业主通知与装修提示

使用 `电梯保养通知`、`全域消杀温馨提示`、`节假日装修停工通知`、`装修用水防渗漏温馨提示` 或 `装修施工温馨提示`。使用实际的“紫境雅苑客户服务中心”或“融泽府客户服务中心”，原稿要求其他落款时忠实保留。示例仅展示字段关系。

```json
{"format":"project-document/v1","kind":"电梯保养通知","sheet":{"issuer":"示例客户服务中心","place":"示例项目一栋","workDate":"2026-11-20","start":"14:00","end":"16:00","issued":"2026-11-17","reserve":"pending"}}
```

`issued` 为发布日期，明确日期时直接写入，不同于作业日和停工日期。保养轮换、消杀完成、药剂投放和假期值守分别核实，不依据历史消息认定已安排。本户装修私信与群发通知要区分收件范围。文书生成或复制完成不表示已经发送。

## 户内整改日报

按本次证据填写 `daily` 内的 `total/closed`、`soldTotal/soldClosed`、`unsoldTotal/unsoldClosed`、`urgentTotal/urgentClosed` 与 `urgentHomes/urgentFull`。加急销项按条算，加急销户按已整户销项户数算。加急户如还有普通未销项，不能算整户销项。单位、工种、累计和正式销项按 `workRates` 的 `company/trade/total/closed` 提交。空白保留未核，返单和待复查不算通过。

回执沿用复核过的草稿数值。完整日报返回五项比例 `rate`、`urgentRate`、`urgentHomeRate`、`soldRate`、`unsoldRate` 和六项余额 `open`、`partial`、`urgentOpen`、`urgentPartial`、`soldOpen`、`unsoldOpen`。后两项对应已售、未售的未销项条数。旧引擎没有的字段不补算，空白值保留。

工作联系函助手 1.6.1 会按总数和销项数复算 `open`、`partial`、`urgentOpen` 及 `rate`，缺少依据时保留空位。旧稿如有冲突数，复核后再正式发出。可使用软件保存的草稿，也可以把本次已核实的信息按下列结构传给 `python3 scripts/letter.py --data 日报.json --out 户内整改日报.docx`。在当次项目目录中另存 Word 和同名草稿。输入文件和成稿不放进代码仓库。

```json
{
  "format": "project-document/v1",
  "kind": "户内整改日报",
  "daily": {
    "project": "示例园区一期", "month": "", "day": "",
    "homes": "", "total": "", "closed": "", "open": "", "full": "", "partial": "",
    "added": "", "returnedFirms": "", "returned": "", "checked": "", "passed": "", "failed": "",
    "unassigned": "", "assigned": "", "waiting": "", "rework": "",
    "urgentHomes": "", "urgentTotal": "", "urgentClosed": "", "urgentOpen": "", "urgentToday": "", "affected": "",
    "firms": [
      {"name": "", "range": "", "issues": [{"label": "", "count": ""}, {"label": "", "count": ""}],
       "homes": "", "total": "", "reason": "", "request": "", "dueMonth": "", "dueDay": "", "dueHour": ""}
    ],
    "plan": "", "planCheck": ""
  }
}
```

- 标题用项目全称和统计月、日。总体按涉及户数、累计问题、累计正式销项、未销项、整户销项和未整户销项填报。销项率由引擎用 `closed ÷ total` 自动换算，最多保留两位小数。未核实留空，零值如实填写。累计为零或销项越界时显示“—”。改动条数后用软件或本入口重新生成。
- 今日新增、返单单位数、返单条数、物业复查、通过并销项和退回返修分别统计。施工单位返单、上传照片、签字或派单不足以单独认定正式销项。按原点位复查结果核实。当前四类未销项状态互斥。加急六栏依次为户数、问题数、已销项、未销项、今日销项、仍受影响户数，避免再计入总体。
- 每家施工单位单列范围、问题明细和数量、涉及户数、合计、原因、协调事项及反馈月日时。只有明确无须协调才用 `"firms":[]`。下一工作日两栏分别为跟进和复查条数。核对合计与原台账，保留待核差异，不把测试数据或核查意见写进正式稿。

## 项目请示

插件 1.3.0 配合工作联系函助手 1.4.0 或更高版本。使用桌面版已保存的 `.草稿.json`，或依照本次经核实的资料准备下列字段。示例只用于检查排版。

```json
{
  "format": "project-document/v1",
  "kind": "项目请示",
  "title": "关于示例园区采购固定资产的请示",
  "to": "分公司领导",
  "issuer": "示例物业有限公司",
  "dept": "示例分公司",
  "branding": false,
  "body": "为满足现场转运需要，拟采购周转设备。",
  "request": {
    "project": "示例园区",
    "category": "固定资产采购",
    "paper": "original",
    "year": "",
    "serial": "",
    "terms": "采购数量、费用来源及交付条件待核。",
    "decision": "现申请开展询价比选，采购方案另行报审。"
  }
}
```

```sh
python3 scripts/letter.py --data 采购请示.json --out 采购请示.docx
```

- 先读取 Word 经验及项目配置。原纸约 182 × 228 毫米。打印机使用 A4 时将 `paper` 改为 `a4`，版心宽度不变，正文左对齐。适用原公司标识时将 `branding` 设为 `true`。其他项目请核实单位、标识与主送。
- 类别可选固定资产采购、定制物料采购、消杀服务合同、物业责任险、标识标牌制作、保安服务外包或其他事项。用 `body`、`request.terms` 和 `request.decision` 依次填写，按实填写费用口径和需要决定的事项。只列出实际随附的附件。
- 新请示日期 `date` 省略或留空时按本机当天生成。历史稿保留原日期。年份和流水号均为字符串，年份默认随日期，流水号填 `"7"` 印为 007，留空保留空位。已有完整编号用顶层 `number`。不要推算下一号。
- 右下方按单位、分公司、客户服务中心和日期连续居中。项目署名默认由项目简称加“客户服务中心”组成，也可用 `request.center` 指定。请示默认不印页脚。
- 生成程序使用同版引擎的检查脚本核对文种、页眉、纸型、正文、落款和字体，再将已核对的 Word 和同名草稿保存到新路径。再用项目复检检查隔离副本。交付前打开成稿确认分页，复用时清除原文号、金额、联系人及附件。
- 其他 `project-document/v1` 草稿沿用相同的命令。会议纪要、整改通知书和维改报告使用各自的专用字段。联系方式、签收及现场状态均按本次材料复核。`--photo` 只用于工作联系函。

## 工作联系函

调用前按主技能读取 Word 经验和项目配置。新建北方物业工作联系函、协调函、整改联系函且适合公司信笺时默认用此入口。其他单位、用户另指定的模板、仅润色正文或保留原 Word 修订的任务沿用其要求。不要把其他项目套进默认公司信笺。按事实、需协调事项、回复安排起草，正文中不重复主题、称谓、签章和日期。对材料未证实的结论、责任和期限保留待核。主送依据当次资料，未能确定时先起草可确认部分。

在资料所属目录准备 UTF-8 JSON，使用本技能的 `scripts/letter.py`。输入数据和草稿均为明文，保存到项目交付或工作目录，不放到代码仓库。已有稿件另起文件名。示例仅用于测试。

```json
{"subject":"关于协助复核现场点位的函（示例）","to":"示例单位","body":"请协助核对现场点位。\n请书面反馈复核意见。","closing":"特此函达。"}
```

```sh
python3 <技能目录>/scripts/letter.py --data 内容.json --out 新函.docx
```

- 必填字符串为 `subject`、`to`、`body`。换行分段。可用 `level` 普通、紧急、加急，`mode` 为 both 或 one，`footerMode` 为 standard、high 或 classic。默认嵌入两套字库。
- 新函 `date` 为当天，指定时用 YYYY-MM-DD。旧草稿保留日期。另行落款用 `signDate` 和 `sync:false`。编号可分别指定 `numberYear`、`numberMonth`，仅未指定部分跟随发文日期。`seq` 是一至三位数字字符串，无依据留空。经办人 `agent`、`receiver` 未知留空。不要代签。
- `attachment` 每行一个名称，另附原件。`blocks` 按顺序放材料组，如 `[{"kind":"photo","caption":"图一"},{"kind":"point","trade":"电气","drawing":"点位图","place":"一层","problem":"位置待核","advice":"请现场复核。"}]`。照片按组号显式传 `--photo 1 照片.jpg`，可重复，每组不超过两张。只用用户指定或确认的图片，禁止从文稿取路径自动读取。
- 脚本执行结构检查并调用 `review.py check`，需追溯同一稿件可带 `--case`。报错分别核实生成和检查状态。重新核对主送、文号、日期、照片内容与位置、结语和落款分页。交付新 Word 及同名草稿，按实际检查结果说明待核项。未经明确授权不发送或提交。
