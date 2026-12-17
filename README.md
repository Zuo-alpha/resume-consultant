# resume-consultant

一个不绑定具体模型或 Agent 的中文简历顾问 Skill：先确认你的真实身份与经历，再按目标 JD 的证据逐条定制简历，并保留评审与投递后的反馈闭环。

核心是 Markdown 指令、模板和本地 Python 脚本。本仓库按 **DeepSeek Harness（DSH）的原生 Skill 目录布局**封装，并已在 DSH 中实测加载；方法与文件结构不依赖 DSH，其他 Agent 也可以直接读取 `SKILL.md` 并按需加载引用文件（见[其他 Agent 或手动加载](#其他-agent-或手动加载)）。

> 个人履历、JD、照片、确认记录和反馈只应保存在你自己的私有工作区。本仓库不包含任何真实简历或联系方式。

## 它解决什么问题

- **不从默认模板开始。** 加载后第一问直接询问你的求职身份和履历结构；得到回答后才选择、调整并确认模板。
- **不把“岗位名称”当匹配。** 匹配依据是 JD 原文的具体条目和已确认的个人证据，重点看工作对象、核心动作与交付物、范围与个人权责、情境与深度。
- **不美化事实。** 未确认的数字、职责、技能和成果不写成经历；不把“参与”写成“主导”，不用关键词堆砌掩盖核心缺口。
- **不让材料失控。** 通用底稿兼素材库是持续更新的唯一事实源；新增已确认素材必须回写底稿并升版，JD 定制稿独立另存。
- **不把评审和反馈当命令。** 多视角意见、猎头和面试官反馈都要对照事实与 JD 核实，由你决定是否采纳。

## 六道确认门

1. **模板设计与确认** — 先询问身份，再给出按身份适配的模板与填写指引。
2. **分模块采集** — 基本信息与教育 → 工作经历 → 项目经历 → 技能与其他；每个模块复述并确认。
3. **通用底稿确认** — 把已确认内容整理为同一份“通用底稿/素材库”，确认后进入待命和维护。
4. **JD 解析与定制** — 逐条提取硬门槛、核心职责、加分项，映射到证据；缺口针对性补采；另起定制稿并交你确认。
5. **独立多视角评审** — 至少两个视角独立审阅，按 JD 匹配度、措辞专业性、结构合理性、量化数据充分性、风险点汇总；由你决定采纳。
6. **投递后反馈** — 记录来源、版本、原话和上下文，核实后采纳/部分采纳/暂不采纳/待核实/持续观察，并驱动有版本记录的回写。

核心硬规则：**明示硬门槛无直接已确认证据，标为阻断；主要工作内容整体不同，判结构性不匹配，不给出“建议主投/更匹配”。** 约面和拒信是流程信号，不能单独证明全部要求都已满足或都不满足。

## 安装与加载

### 在 DSH 中安装（已实测）

本版本按 DSH `0.3.0-rc.3` 的原生 Skill 布局测试。将本仓库克隆到 DSH 的用户技能目录。默认目录通常是 `~/.dsh/skills`；如果设置了 `DSH_HOME`，则使用 `$DSH_HOME/skills`。


**PowerShell（Windows）**

```powershell
$skills = if ($env:DSH_HOME) { Join-Path $env:DSH_HOME 'skills' } else { Join-Path $env:USERPROFILE '.dsh\skills' }
New-Item -ItemType Directory -Force $skills | Out-Null
$target = Join-Path $skills 'resume-consultant'
git clone https://github.com/Zuo-alpha/resume-consultant.git "$target"
```

**Bash（macOS / Linux）**

```bash
mkdir -p "${DSH_HOME:-$HOME/.dsh}/skills"
git clone https://github.com/Zuo-alpha/resume-consultant.git "${DSH_HOME:-$HOME/.dsh}/skills/resume-consultant"
```

也可以下载 ZIP，解压后把文件夹放到 `<skills目录>/resume-consultant/`，确保该目录下直接有 `SKILL.md`。安装或更新后，建议**新建一个会话**以重新加载技能目录。

### 其他 Agent 或手动加载

把仓库放在 Agent 可读的工作区，让它先完整读取 [SKILL.md](SKILL.md)，再按其中指引按需读取 `references/`、`assets/`；脚本用本地 Python 运行。支持 `SKILL.md` 约定的宿主可按其文档放入技能目录或配置自定义指令路径。不同宿主的自动发现、斜杠命令和权限模型并不相同，本仓库只在 DSH 中做了端到端安装加载验证，不能保证每个宿主的调用语法一致。

## 使用

在 DSH 输入框键入 `/`，选择 `resume-consultant`，或直接输入 `/resume-consultant`（DSH 的 Skill 引用符是 `/`，不是 `@`）：

```text
/resume-consultant 我想整理简历
```

它会先问你身份与履历情况。若你希望一次提供，可以写：

```text
/resume-consultant 我想整理简历，资料在 <你的私有目录>。我已毕业 X 年，有 N 段全职工作经历。
```

也可以直接用自然语言说明简历需求；技能描述可让模型在相关任务中自动加载它。

示例流程：

```text
你：/resume-consultant
顾问：为了给您设计合适的简历模板，请先告诉我您的求职身份和履历情况……
你：……
顾问：按你的身份，我建议使用……请确认模板，或指出需要修改的地方。
```

请始终把真实履历放在外部私有目录，不要提交到本仓库或公开粘贴。项目的 [工作区种子](assets/workspace-seed/state.example.json) 和 [分析模板](assets/jd-matching-analysis-template.md) 只提供结构和占位符。

## 目录结构

```text
.
├── SKILL.md                              # Agent 无关的 Skill 入口与六阶段硬规则
├── references/
│   ├── workflow-and-data.md              # 确认门、异常分支、版本与隐私边界
│   ├── jd-tailoring.md                   # JD 条目分析、证据映射、阻断规则、反馈校准
│   ├── review-and-feedback.md            # 独立评审与投递后反馈
│   └── output-and-preflight.md           # 版式、ATS 提醒、交付预检
├── assets/
│   ├── resume-template-v1.0.md           # 按身份适配的通用模板
│   ├── jd-matching-analysis-template.md  # 私有匹配分析骨架
│   └── workspace-seed/                   # 外部工作区状态/反馈台账/构建配置示例
├── scripts/
│   ├── md_to_docx.py                     # 参数化 Markdown → DOCX，无硬编码个人数据
│   └── preflight.py                      # DOCX/PDF 发布前只读检查
├── tests/                                # 11 项单测与纯虚构夹具
├── CHANGELOG.md
└── LICENSE
```

## 可复用脚本

脚本需要 Python 3.10+，以及：

```text
python-docx
pypdf
```

```bash
python -m pip install python-docx pypdf
```

- `md_to_docx.py`：把对外正文 Markdown 转为 A4 DOCX；支持标题、粗体、项目符号和可选页眉照片。默认从外部配置读取元数据，不含个人资料；拒绝覆盖已有输出，除非显式 `--force`。文档头（第一个 `##` 前）的 `>` 元数据不会导出，正文中的 `> ` 会按内容导出。
- `preflight.py`：检查 A4、页数、最小字号、边距、页眉版式表、占位符/内部标记、DOCX 元数据、PDF 文本可抽取性和 DOCX/PDF 字符覆盖；只输出检查码与统计，不回显正文。若提供 PDF，脚本依赖 `pypdf`。
- PDF 渲染由本机可用的 Word/LibreOffice 等完成，本仓库不内置渲染引擎。预检不替代真实性核对、人工视觉检查或用户确认。

示例：

```powershell
python scripts/md_to_docx.py --input <私有目录>/resume.md --output <私有目录>/build/resume.docx --profile standard
python scripts/preflight.py --docx <私有目录>/build/resume.docx --pdf <私有目录>/build/resume.pdf --max-pages 2
```

外部构建配置示例见 [build.example.json](assets/workspace-seed/build.example.json)。不要把填好的真实配置写回本仓库。

## 测试

```bash
python -m unittest discover -s tests -v
```

仓库内 11 项测试只使用明显虚构的占位信息，覆盖 Skill 结构、身份第一问、素材回写规则、JD 匹配规则、DOCX 构建和预检。真实简历回归由使用者在自己私有环境运行。

## 隐私与边界

- **不在仓库内保存真实履历。** Skill 只提供通用说明、模板和脚本；真实资料存在外部私有工作区。
- **不自动外传。** 脚本只在本地读写文件，不含网络请求或 API 密钥。使用任意 Agent/模型时，对话与工具调用仍受你所配置的宿主、模型和权限策略约束。
- **不保证录用。** 匹配分析是对纸面证据的投递建议，不是录用概率；约面/拒信只作受范围限制的校准信号。
- **多模型从实。** 只有会话实际提供并启用的模型才算多模型；否则只做诚实的多视角评审。
- **预检不等于实质正确。** 机器检查无法证明每条内容真实、措辞不夸大或视觉完美；最终投递由你审阅决定。

## 许可证

[MIT](LICENSE) © 2026 Zuo-alpha
