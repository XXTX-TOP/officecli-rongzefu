# OfficeCLI Rongzefu gap audit

本审计用于持续记录当前 OfficeCLI 分支相对融泽府实际工作的不足。后续自动化会参考这里的规则，把真实文件中重复出现的问题转成工具链改进。

## 本次发现

### README 仍是上游通用版

旧 README 主要介绍上游 OfficeCLI，并引用了本分支已经裁掉的 `assets/` 展示素材。它不能指导融泽府项目的日常文件处理，也不能说明 QA、日志、自动化和本地安装规则。

处理：根 README 已改为融泽府专用说明，后续每次工具链规则变化都要同步更新。

### 中文正式函件会触发通用格式噪音

`officecli view issues` 对中文正式函件会提示空段落、首行缩进、连续空格、CJK/Latin 混合标点等问题。对融泽府函件来说，其中一部分是正常版式，例如文件编号行、发文时间、落款对齐、楼栋户号、Excel 文件名和编号列表。

处理：`scripts/rzf-office-qa` 已增加项目化分类，把这类提示归到 `project-style-warning`，避免误判为 OfficeCLI 源码问题。

### 问题日志原来缺少修复归属

早期日志只能看到 `format-review` 或 `review`，不能判断该改 OfficeCLI 源码、生成脚本、QA 规则，还是只需要人工确认。

处理：QA 日志现在记录 `qa_status`、`actionable`、`known_project_warning_count`、`issue_analysis` 和 `fix_layer`。

### 重复问题识别之前不完整

近期真实日志里，同一份 `2026-06-21` 保温板函件被重复 QA 记录过，且 `2026-06-22` 的烟道函也重复出现同类正式函件样式告警。旧摘要脚本对早期缺少 `qa_status`、`issue_analysis` 的日志行回退不足，容易低估重复度。

处理：`scripts/rzf-summarize-issues` 现在会从旧 `view issues` 输出回推分类，并在摘要中显式标出同一文件重复检查和跨文件高频问题模式。

### 重复问题不够醒目

同一份函件多次复查、不同函件反复出现相同的中文正式函件警告时，如果汇总只看总量，就很难区分“新问题”与“已知噪音”。

处理：`scripts/rzf-summarize-issues` 现在额外汇总重复文件检查和高频问题模式，优先帮助自动化判断是否只是重复的项目警告。

### 本机投入使用需要明确授权

构建和推送源码不等于已经替换本机 `officecli`。替换 `/Users/xiongshijie/.local/bin/officecli` 会影响后续所有 Office 文件处理，因此必须在当前对话中得到明确授权后执行。

处理：`scripts/rzf-install-local` 保留为入口，但自动化和日常修复不得绕过确认直接替换。

### 非交互终端 PATH 不稳定

Codex 或自动化运行时不一定读取用户 shell 配置，直接调用 `officecli` 可能找不到本机二进制。

处理：脚本显式查找 `OFFICECLI` 环境变量、PATH 和 `/Users/xiongshijie/.local/bin/officecli`。

### 技能文件有同步风险

根 `SKILL.md` 和 `skills/officecli/SKILL.md` 必须保持字节一致，否则 GitHub 检查会失败。

处理：提交前需要继续跑技能一致性检查，或者在修改技能时同时复制两份。

## 当前改进队列

- 为中文正式函件继续补充 QA profile，减少通用英文规则带来的误判。
- 保持重复问题检测可见，避免同一份文件反复 QA 却被误认为“新问题”。
- 将重复出现的 Word 结构问题优先转成 OfficeCLI 校验或生成器修复。
- 为 Excel 照片水印、整改台账、PPT 汇报分别积累最小真实样例。
- 把 README、维护文档、脚本行为保持同步，避免工具已变但说明没变。
- 在得到明确授权后，用本分支构建结果替换本机 `officecli`，再用真实 Office 文件回归验证。
