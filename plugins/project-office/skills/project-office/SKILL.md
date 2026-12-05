---
name: project-office
description: 在不同项目中制作、修订和验收 Word、Excel、PowerPoint。适用于有正式名称或既有模板的项目函件、手册、预算、物业和工程查验、照片台账、领导汇报，也适用于研发、运营和培训资料。
---

# 项目 Office 工作助手

从用户给出的原稿、目标受众和交付要求开始。对正式文件，在资料所在目录执行 `officecli project show --dir 资料目录 --json` 读取最近的项目配置。没有配置也能使用普通 OfficeCLI 及 `project check`。按用户给出的名称、模板与口径工作。多个项目并列时，分别定位每项输入和成稿的归属。跨项目汇总注明来源项目和统计期间。

## 项目和模板

用户要求持久复用项目设置时，用 `officecli project init --dir 已存在的项目目录 --name 正式名称 --alias 别名` 建立 `.office-project.json`。将用户指定的模板路径放进 `templates`，常用字段放进 `defaults`。使用 `officecli project render 模板键 --data 字段.json --out 新文件.docx` 从原模板生成副本。支持 DOCX、XLSX 和 PPTX。数据文件所在目录决定项目，可显式指定 `--dir`。`{{project.name}}` 取正式名称；需要沿用原稿称谓时使用独立字段。每份文件的主送、结论、日期、金额和责任主体以这次任务的依据为准。

## 按成品选工具

| 用户需要的成品 | 制作与复核 |
| --- | --- |
| 函件、报告、手册与签收页 | 加载 `officecli load_skill word` 或 `word-form`。有原稿时保留样式、原编号和未要求修改的段落。逐段核对事项、执行人、办理条件和提交材料。对外版使用已核实的名称、数量及附件。用 `view 文件.docx layout` 查签字区和跨页表，必要时将 PDF 与参考样张逐页对照。 |
| 查验、资产、整改或运营台账 | 加载 `officecli load_skill excel`。对 UTF-8 CSV/TSV 使用 `officecli project ledger 明细.csv --group 专业 --photo-column 照片路径 --out 台账.xlsx`。对既有 XLSX 直接保留并核对原图及其锚点，在副本上编辑。按稳定编号用 `officecli diff` 对照增删和公式变化。分别说明原始记录数、问题出现次数及当前状态。 |
| 预算、费用测算、数据分析 | 对齐合同、计量记录、单价和期间，区分输入、公式、测算情景及实际数。加载 `officecli load_skill financial-model`，检查公式引用、错误单元格和缓存状态。在表格软件重算后复核重要金额，说明取整口径。 |
| 管理汇报、技术方案、培训课件 | 加载 `officecli load_skill pptx`。先列每页要回答的问题和证据，再选原生图表、表格、照片和整页视觉稿。用 `officecli deck 提纲.json --out 汇报.pptx` 导出。图表输入类别和带名称的数值系列，照片标注位置和来源，备注写清讲解重点。将原始数据变化同步到相关页面。 |

## 交付

重新打开保存的文件，用 `officecli project check 文件 --json` 定位模板残留、结构错误和 Excel 错误值。Excel 的 `pictures` 提供工作表及照片起始行列；`missingCachedResult` 提示需打开重算的公式。PPT 的 `slides` 列出各页原生图表、表格、图片及备注。对照原稿检查照片、结论、页序、打印和投影效果。报告实际完成的文件检查；发送、回复、整改、复测与验收分别按各自证据登记。

输入为扫描 PDF、图纸或图片时核对可读文字、比例及图号。图纸上的标注、现场实测和效果图分开记录。用内容可核实的文字、数据或照片作依据，缺失处标出待确认事项。
