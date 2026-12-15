# 跨项目 Office 工作助手

插件在 Codex 中显示为 **项目 Office 工作助手**。它调用本机 OfficeCLI，在当前资料所属的项目内工作。普通读写、生成提纲式 PPT 和文件检查可以直接使用。经常复用项目模板时，再登记项目配置。

## 安装

在 macOS 或 Linux 安装本仓库的命令行和本地引擎，然后使用 Codex 插件管理命令注册此仓库并启用插件。已有引擎的机器可直接更新本地构建。

```sh
scripts/rzf-install-engines
scripts/rzf-install-local
codex plugin marketplace add .
codex plugin add project-office@xxtx-office
```

从另一个项目打开 Codex 后，可用“项目 Office 工作助手”处理该目录的材料。技能调用 `officecli`，命令行程序需在 PATH 中。也可将已克隆仓库的绝对路径传给 `marketplace add`。

## 核对本机文书助手

项目 Office 工作助手 1.4.4 支持从源码和离线插件调用同一套文书引擎、模板工具与复核程序。首次使用或更换版本时，在仓库根目录运行以下命令。

```sh
python3 plugins/project-office/skills/project-office/scripts/letter.py --engine-info
```

可用 `PROJECT_OFFICE_LETTER_HOME` 指定受信任的源码或完整离线插件解压目录，须为绝对路径。诊断会显示引擎来源、清单版本、复核脚本和 Word 原稿工具是否存在，并用只读命令检查通用模板能力。无需提供原件。版本为 `null` 表示安装目录缺少版本清单。详见[本机引擎检查](../plugins/project-office/skills/project-office/letter.md#本机引擎检查)。

出稿时的 `pairVerified` 和 `reviewPassed` 分别说明 Word 与草稿保存复核、OfficeCLI 项目检查的结果。项目检查失败时保留两份文件并返回非零，按报错复查后再交付。两个结果都通过后，仍应按原件核对分页、签章和业务依据。

## 将原稿和常用文种做成模板

Word 原稿制模需文书助手 1.6.7 或更高版本，内置文种模板和模板库检查需 1.6.8 或更高版本。其他项目也可以直接说“把这份会议记录做成可重复填写的模板”“沿用这份日报的施工单位和工种，清空具体数字”。无需将各项目的原件放入插件目录。

- 原稿版式固定时，选定普通段落和单元格中会变化的位置，另存为 `.dotx`。多处使用同一个名称即可同步填写，填报件另存为 `.docx`。其他固定原文、附件图、页眉页脚和文件属性可能含旧资料，转交前须逐项核对。
- 内置文种可以保留特定版式、表格框架、增减明细和计算规则，保存为 `.模板.json`。默认不沿用上次的业务数据。重新开单时再提供本次信息，生成 Word 和配套草稿。
- 命令行和字段映射详见[通用模板用法](../plugins/project-office/skills/project-office/letter.md#复用模板)。优先使用配置的受信任文书助手源码，也可读取已安装的完整离线文书工具包。Word 原稿模板工具使用 Python 3 标准库，内置文种工具使用 Node.js。桌面软件可直接使用“我的模板”。

## 会议与工程例行工作

项目 Office 工作助手 1.4.1 对应文书助手 1.6.1。可生成会议通知、人员分工、工作日报、每周电梯安全排查报告、每月安全调度会议纪要和月度维保安排。户内整改日报自动复算三项余额与销项率。Word 的矢量标识及兼容位图按同一处绘图复核。参阅[工作安排及电梯模板字段](../plugins/project-office/skills/project-office/letter.md#工作安排与电梯模板)。

## 项目合同、工程表单和业主通知

项目 Office 工作助手 1.4.0 适配工作联系函助手 1.6.0。支持独立的合同类型、七张工程管理表、工作报事单、突发事件处理记录表和五类业主通知。工作联系函、会议纪要和日报仍可用同一入口生成。详见[文书字段与照片](../plugins/project-office/skills/project-office/letter.md)。大型测试在 GitHub Actions 的托管运行器执行，使用合成样稿。

## 户内整改日报

项目 Office 工作助手 1.3.1 可直接调用工作联系函助手 1.5.0，生成六段户内整改日报及可重开的草稿。填写累计问题与正式销项后自动计算销项率，按户数、问题数和施工单位分别填报。加急已含在总体内。各单位可分别列出多项问题和反馈时限。未提供的数字留空，确认没有时写 0。详见[日报字段及调用方式](../plugins/project-office/skills/project-office/letter.md#户内整改日报)。

## 项目请示和固定版式工作联系函

1.3.0 可直接说“用本项目模板起草采购请示，文号先留空，导出 Word 和草稿”。请示使用独立页眉和四行居中落款，支持原稿纸型及 A4。桌面版保存的会议纪要、整改通知书、工程维改工作报告、温馨提示、对外通知和公告草稿也能通过同一入口出稿。原有会议纪要等文种使用带复检程序的 1.3.0 或更高版本，项目请示需要 1.4.0 或更高版本。

1.2.0 增加工作联系函助手入口。适配北方物业工作联系函时可在对话里直接说“起草一份工作联系函，编号年份用 2025，日期用今天”。确定收文单位后生成可编辑 Word 和可重开草稿，自动检查保存结果。另有指定模板时仍以该模板为准。

写函入口依赖本机 Node.js 20 以上、Python 3 和 OfficeCLI。将受信任的独立工作联系函助手源码 1.1.0 以上放在 `~/Documents/letter-assistant`，或用环境变量 `PROJECT_OFFICE_LETTER_HOME` 指定其绝对目录。按文件插图另需 Pillow。其余插件功能和普通桌面软件无需这些新增依赖。详细用法见[函件字段和出稿流程](../plugins/project-office/skills/project-office/letter.md)。

项目请示示例及参数见[项目请示入口](../plugins/project-office/skills/project-office/letter.md#项目请示)。插件先核对生成稿，再逐字节核对保存结果。旧版 OfficeCLI 检查时可能改写 Word 压缩包目录或空标签。`review.py check` 在临时目录检查只读副本，项目配置默认取自原目录，可通过 `--dir` 指定。复检结束后临时副本自动清理。如果原件在检查时变动，或检查程序改写了副本，本次结果不计为通过，请核对后重新检查。

## 按任务积累经验

在 Codex 中处理 Office 或 WPS 时，助手先读取同一格式的历史问题与已验证方法，再检查本次成稿。遇到格式错误、模板漏填、统计或图文对应问题时，助手当次登记、修正并复检。单纯缺少公式缓存会作为重算提醒。无文件的用法问题也可以登记经核实的经验。

随插件安装的 `skills/project-office/scripts/review.py` 提供以下入口，使用 Python 3 标准库。默认数据库为 `~/.local/share/project-office/reviews.sqlite3`。可设置 `PROJECT_OFFICE_STATE_DIR` 指定本机其他目录。自动检查使用现有的 `officecli project check`，同时在本机保存问题类型和具体定位。同一任务的重复复检按状态变化记录。只有成功读取文件检查结果后才会更新原有问题的状态。手动发现的问题在验证相应方法后登记处理结果。

| 入口 | 用途 |
| --- | --- |
| `guide word/excel/ppt/office` | 查看相关问题影响过多少份材料、多少仍待处理，以及已验证的通用方法。 |
| `check 成稿.xlsx --case 原稿路径` | 打开保存后的文件并登记问题；不同版本复检时沿用同一个标识。 |
| `note excel --case 原稿路径 --topic 照片错行 --finding 检查位置` | 记录人工复核或用户反馈。复检通过后，用相同标识和问题名加 `--verified-fix 处理步骤`。 |
| `history excel --case 原稿路径` | 查看该份材料的问题、复检状态及验证过的处理方法。 |

## 项目名称和模板

以下命令假设当前目录是已有的项目资料目录。初始化只创建 `.office-project.json`，已存在的配置会保留。子目录继承最近一层配置，嵌套的独立项目可以有自己的配置。

```sh
officecli project init --name "示例园区" --alias "园区一期"
officecli project show --json
```

在配置的 `templates` 中登记原版 Office 模板，路径相对于配置文件。别名供识读历史材料使用，`name` 是模板使用的正式名称。项目文件、常用字段和成稿保存在用户选择的目录中。

```json
{
  "version": 1,
  "name": "示例园区",
  "aliases": ["园区一期"],
  "defaults": {"编制部门": "运营部"},
  "templates": {
    "工作函": "模板/工作函.docx",
    "月报": "模板/月报.pptx",
    "费用汇总": "模板/费用汇总.xlsx"
  }
}
```

在模板正文、表格或页眉中填写 `{{project.name}}`、`{{编制部门}}`、`{{事项}}` 等文字占位符。将本次内容保存到 `字段.json`，例如 `{"事项":"请核实本期抄表记录"}`。同名业务字段以本次数据为准，项目正式名由选定配置提供。Excel 模板的文字占位符填为文本，测算所需的数值使用 Excel 数值写入工具维护。

```sh
officecli project render 工作函 --data 字段.json --out 工作函_复核稿.docx
officecli project check 工作函_复核稿.docx --json
```

从资料目录以外运行时，`render` 从数据文件的位置查找配置，`check` 从成稿的位置查找。可以用 `--dir` 明确选择项目。模板渲染先检查保存副本；有未填字段、结构错误或 Excel 已记录的错误值时，会指出问题，原模板及已有文件均会保留。

## 台账和照片

`project ledger` 读取带表头的 UTF-8 CSV 或 TSV。以下明细可保存为 `明细.csv`；准备同目录下的 `照片/一层门厅.jpg` 后即可运行。

```csv
编号,专业,位置,状态,照片
001,土建,一层门厅,待复测,照片/一层门厅.jpg
002,机电,设备房,待核,
```

```sh
officecli project ledger 明细.csv --group 专业 --photo-column 照片 --out 现场台账.xlsx
officecli project check 现场台账.xlsx --json
```

总表和分类分表各自带筛选、冻结表头与源记录行。源记录行从表头为 1 的逻辑记录开始编号，包含换行的引号字段仍算一条。CSV 内容按文本写入，保留前导零和原始标记。照片按单元格位置嵌入，原路径也保留。照片列或分组参数均可省略，适用于合同跟踪、培训记录和运营工单。已有原图、样式或公式的 XLSX 使用副本编辑工作流；`project check` 可直接读取该工作簿。

## 可编辑汇报图表

将下面的提纲保存为 `汇报.json`。类别、系列名称与取值会写入 PowerPoint 原生图表及其嵌入式工作簿，后续可以在 PowerPoint 中选择“编辑数据”。`column` 表示柱形图，`bar` 表示条形图，`line` 表示折线图；`null` 表示缺少观测值。

```json
{"slides":[{"title":"每周复测记录","chart":{"type":"column","categories":["第一周","第二周"],"series":[{"name":"完成复测","values":[12,18]},{"name":"待复测","values":[5,null]}]},"notes":"样例数据，用于演示两周的记录口径。"}]}
```

```sh
officecli deck 汇报.json --out 周报.pptx
officecli project check 周报.pptx --json
```

## 怎样读检查结果

- Word 给出正文段落、表格及绘图数量，并在正文、页眉页脚、脚注尾注和批注中定位残留模板字段。要核对分页或导出打印样本，使用 `view 文件.docx layout` 或 `view 文件.docx pdf --render foffice`。
- Excel 逐表列出公式数、缺缓存单元格、原生表及筛选状态。独立图片给出起始行列，绝对定位的图片保留空行列。错误值附单元格地址；缺少缓存是复算线索。图片锚点仅证明文件内的位置，原图内容和实际点位需与来源比对。
- PPT 按实际演示顺序列出各页的图片、表格、图表和讲稿状态。整页图片算一张图，原生图表按图表对象统计。字号、遮挡与图文对应情况结合实际渲染复核。
- 基础命令 `officecli project check` 只读成稿；插件的 `review.py check` 会在个人库登记检查结果的变化。命令成功表示所列结构和字段检查通过，审批、收发、整改及验收状态按业务证据记录。

## 参考的公开方法

| 来源 | 在本版的应用 |
| --- | --- |
| [python-docx-template](https://docxtpl.readthedocs.io/en/stable/) | 在既有 Office 模板里定义字段，用结构化数据生成副本。本版复用 OfficeCLI 自身的合并器。 |
| [XlsxWriter 工作表](https://xlsxwriter.readthedocs.io/working_with_tables.html) 与[图片定位](https://xlsxwriter.readthedocs.io/working_with_object_positioning.html) | 在新建 Excel 中使用原生筛选表、指定照片行高、将图片锚定到来源记录，并在保存后读回。 |
| [python-pptx 图表](https://python-pptx.readthedocs.io/en/latest/user/charts.html) | 把类别和命名系列写为原生图表及嵌入工作簿。 |
| [Anthropic 的 Office 技能目录](https://github.com/anthropics/skills/tree/main/skills) | 采用按格式选择生成或修订方式、复核公式、渲染后检查版面的做法。 |
