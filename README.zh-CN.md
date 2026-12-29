<div align="center">

# Agent Skills

**面向 AI 编程与科研 Agent 的精选可复用技能仓库。**

[English](./README.md) | **简体中文**

[![Skills](https://img.shields.io/badge/Skills-3-1B4F72?style=flat-square)](#技能目录)
[![Format](https://img.shields.io/badge/规范-SKILL.md-2E86C1?style=flat-square)](#仓库结构)
[![Python](https://img.shields.io/badge/辅助工具-Python_3.10+-3776AB?style=flat-square)](#courseware-pptx-studio)
[![QA](https://img.shields.io/badge/课件质检-PowerPoint_%2B_WPS-0F766E?style=flat-square)](#courseware-pptx-studio)

[技能目录](#技能目录) · [核心工作流](#核心工作流) · [快速安装](#快速安装) · [仓库结构](#仓库结构)

</div>

---

本仓库中每个 Skill 均独立存放于根目录 `<skill-name>/SKILL.md`，采用**渐进式披露（Progressive Disclosure）**架构：主指令文件保持精炼，将详细规范与可执行工具分别沉淀至 `references/` 与 `scripts/`。

## 技能目录

| Skill | 适用场景 | 核心能力 | 入口 |
| :--- | :--- | :--- | :--- |
| **`courseware-pptx-studio`** | 高校课程与专业教学 PPTX 工程化交付 | 双模式工作流：可复用规范构建/迭代加固 + 四阶段门控 `python-pptx` / 原生 OMML / 代码配图生产 + PowerPoint & WPS 双端像素级防溢出质检 | [`SKILL.md`](./courseware-pptx-studio/SKILL.md) |
| **`feishu-workflow`** | 飞书 / Lark 全业务域自动化 | 基于官方 `@larksuite/cli`（`larksuite/cli`）的轻量单入口路由：按需加载内嵌的 25 个 `lark-*` 模块文档，内置认证与高风险确认护栏 | [`SKILL.md`](./feishu-workflow/SKILL.md) |
| **`research-depth`** | 深度技术调研与科研探索 | 单方向深挖方法论：先通过文献与专利锁定真实前沿边界，围绕可证伪假设层层推进，仅汇报有证据支撑的实质推进 | [`SKILL.md`](./research-depth/SKILL.md) |

---

## 核心工作流

### `courseware-pptx-studio`

面向高校教学与技术讲座场景的 16:9 原生可编辑 PPTX 规范构建、生产与质检套件，专门针对 **Microsoft PowerPoint** 与 **WPS 演示** 之间的渲染差异（WPS 行盒膨胀、OMML 双端兼容、中英数分体字号锁定、卡片底边压线溢出）提供端到端工程防线。

<p align="center">
  <img src="./courseware-pptx-studio/assets/workflow-overview.zh-CN.png" alt="courseware-pptx-studio 双模式架构总览" width="100%" />
</p>

#### 模块组成
- **渐进式参考规范（[`references/`](./courseware-pptx-studio/references/prompt-architecture.md)）**：
  - [`prompt-architecture.md`](./courseware-pptx-studio/references/prompt-architecture.md) — 六段式参数化项目 Spec 骨架与「观察 → 量化 → 泛化 → 入检」迭代加固闭环。
  - [`academic-visual-preset.md`](./courseware-pptx-studio/references/academic-visual-preset.md) — 可覆盖的纯白清透学术风预设、16:9 锁定安全区坐标与四类不混用语义容器。
  - [`omml-and-typography.md`](./courseware-pptx-studio/references/omml-and-typography.md) — 形状级 `<mc:Choice>`/`<mc:Fallback>` 双端 OMML 封装、`<m:degHide>` 与矩阵内 `<m:grow>` 控制、WPS `+15%–25%` 行高余量。
  - [`diagram-and-paper-module.md`](./courseware-pptx-studio/references/diagram-and-paper-module.md) — `matplotlib`/`Pillow` 原理图绘图质量护栏与学术论文/工程案例专题适配协议。
  - [`notes-and-qa-checklist.md`](./courseware-pptx-studio/references/notes-and-qa-checklist.md) — 固定四段式演讲者备注协议（含零门槛【配图说明】）与 11 项终检清单。
- **可执行脚本工具（[`scripts/`](./courseware-pptx-studio/scripts/slide_qa.py)）**：
  - [`omml_helper.py`](./courseware-pptx-studio/scripts/omml_helper.py) — 可直接 `import` 的双端 OMML XML 构建库（`m_run`、`m_frac`、`m_rad`、`m_nary`、`m_matrix`、`m_accent`、`append_mixed_runs`、`wrap_shape_with_fallback`）。
  - [`slide_qa.py`](./courseware-pptx-studio/scripts/slide_qa.py) — 统一质检与脚手架 CLI：

| 子命令 | 功能说明 |
| :--- | :--- |
| `init-spec` | 生成脱敏参数化的项目级 PPT 规范模板（支持 `--preset academic\|minimal` 与 `--modules omml,diagram,paper`） |
| `audit` | 静态 OOXML 合规审计：16:9 比例、安全区越界、OMML 封装与标签、中英字体漂移、易回退 Unicode 符号及四段式演讲者备注 |
| `render` | 调用本机 PowerPoint COM、WPS COM 及/或 LibreOffice 导出高清 PNG，缺失单一引擎时显式告警未验证端 |
| `scan` | 将卡片底板坐标映射到实渲 PNG，扫描底边内外带是否存在深色文字/公式像素（灰度 `< 150`）压线碰撞并测算底部留白 |
| `contact-sheet` | 将实渲 PNG 拼装为带页码标签的 `<= 2×2` 高清审查拼图 |

<details>
<summary>CLI 快速使用示例</summary>

```bash
# 1. 初始化项目级 PPT 制作规范模板
python courseware-pptx-studio/scripts/slide_qa.py init-spec --output ./course_spec.md --preset academic --modules omml,diagram

# 2. 执行静态 OOXML 合规审计
python courseware-pptx-studio/scripts/slide_qa.py audit --pptx deck.pptx --output qa/audit.json

# 3. 导出实渲 PNG（Windows 自动探测 PowerPoint + WPS；其他系统回退 LibreOffice）
python courseware-pptx-studio/scripts/slide_qa.py render --pptx deck.pptx --out-dir qa/renders --engines auto --output qa/render.json

# 4. 执行卡片底边像素级防溢出扫描，并生成 2x2 目视复核拼图
python courseware-pptx-studio/scripts/slide_qa.py scan --pptx deck.pptx --png-dir qa/renders/wps --output qa/scan_wps.json --annotated-dir qa/annotated
python courseware-pptx-studio/scripts/slide_qa.py contact-sheet --png-dir qa/renders/wps --out-dir qa/sheets --grid 2x2 --output qa/sheets.json
```

</details>

---

### `feishu-workflow`

面向飞书 / Lark 全业务域操作的轻量单入口 Skill，基于官方 [`larksuite/cli`](https://github.com/larksuite/cli)（`@larksuite/cli`）构建，避免在 Agent 提示词中平铺 25+ 个 `lark-*` Skill 造成上下文膨胀：
- **按需读取官方内嵌文档** — 通过 `lark-cli skills read lark-<module>` 实时加载与本地 CLI 版本同步的官方文档，覆盖日历、任务、消息、云文档/知识库/云空间、多维表格、表格/幻灯片、邮箱、会议妙记、审批、考勤、OKR、通讯录与妙搭应用。
- **认证与高风险安全护栏** — 强制区分 `--as user` / `--as bot` 身份、原样转发授权 URL 并配 `lark-cli auth qrcode` 二维码、按 JSON `ok == true` 判成败、限制相对路径，并将退出码 `10` 视为高风险人工确认门禁。
- **零私钥与零二进制入库** — 仅依赖本地 `PATH` 中的 `lark-cli`，不在仓库中存放任何凭证、二维码或 `node_modules`。

> 配套上游官方工具 [`larksuite/cli`](https://github.com/larksuite/cli) 使用，详见 [`feishu-workflow/SKILL.md`](./feishu-workflow/SKILL.md)。

---

### `research-depth`

面向深度技术调研、文献/专利查新与实验验证循环的研究纪律：
- **先找真实边界** — 提出方向前先通过文献与专利核实最接近的已有工作及其局限，不凭模型印象做创新性判断。
- **单点深挖验证** — 围绕一个核心想法主动尝试证伪，用实验或反例推动下一步，不横向摊大饼。
- **只报实质推进** — 以新增结论与可核验证据领衔汇报，明确说明调研范围与阻塞下一层的瓶颈。

> 改编自 `vtrivedy/skills`（`skills/research-depth`，`main` 分支），详见 [`research-depth/SKILL.md`](./research-depth/SKILL.md)。

---

## 快速安装

克隆本仓库后，将所需的 `<skill-name>/` 目录复制（或软链）到对应 Agent 平台的 Skills 目录即可：

| 平台 | 全局 Skills 路径 | 项目级路径 |
| :--- | :--- | :--- |
| **Antigravity** | `~/.gemini/config/skills/` | `.agents/skills/` |
| **Codex** | `~/.agents/skills/` | `.agents/skills/` |
| **Claude Code** | `~/.claude/skills/` | `.claude/skills/` |
| **Gemini CLI** | `~/.gemini/skills/` | `.gemini/skills/` |
| **OpenCode** | `~/.config/opencode/skills/` | `.opencode/skills/` |

<details>
<summary>一键复制命令（PowerShell / Bash）</summary>

**Windows PowerShell**（示例：将 `courseware-pptx-studio` 全局安装到 Antigravity）：
```powershell
git clone https://github.com/Sugarcgmade/Skills.git
New-Item -ItemType Directory -Force "$env:USERPROFILE\.gemini\config\skills" | Out-Null
Copy-Item -Recurse -Force ".\Skills\courseware-pptx-studio" "$env:USERPROFILE\.gemini\config\skills\courseware-pptx-studio"
```

**macOS / Linux Bash**（示例：安装至 `~/.agents/skills/`）：
```bash
git clone https://github.com/Sugarcgmade/Skills.git
mkdir -p ~/.agents/skills
cp -R ./Skills/courseware-pptx-studio ~/.agents/skills/
```

</details>

---

## 仓库结构

```text
Skills/
├── AGENTS.md                           # 仓库结构、编辑与发布规范
├── README.md                           # 英文首页说明
├── README.zh-CN.md                     # 简体中文首页说明
├── .gitignore                          # 忽略 Python 缓存与系统临时文件
├── courseware-pptx-studio/
│   ├── SKILL.md                        # 双模式入口与路由
│   ├── assets/                         # 中英文架构总览图
│   ├── references/                     # 5 份渐进式规范与质检模块
│   └── scripts/                        # omml_helper.py + slide_qa.py CLI
├── feishu-workflow/
│   └── SKILL.md                        # 基于 @larksuite/cli 的统一飞书/Lark 路由
└── research-depth/
    └── SKILL.md                        # 深度单向研究工作流
```

仓库协作与发布规则详见 [`AGENTS.md`](./AGENTS.md)。
