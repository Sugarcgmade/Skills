<div align="center">

# Agent Skills

**Curated, self-contained skills for AI coding and research agents.**

**English** | [简体中文](./README.zh-CN.md)

[![Skills](https://img.shields.io/badge/Skills-3-1B4F72?style=flat-square)](#skills-catalog)
[![Format](https://img.shields.io/badge/Spec-SKILL.md-2E86C1?style=flat-square)](#repository-structure)
[![Python](https://img.shields.io/badge/Helper_CLI-Python_3.10+-3776AB?style=flat-square)](#courseware-pptx-studio)
[![QA](https://img.shields.io/badge/Slide_QA-PowerPoint_%2B_WPS-0F766E?style=flat-square)](#courseware-pptx-studio)

[Skills Catalog](#skills-catalog) · [Featured Workflows](#featured-workflows) · [Quick Install](#quick-install) · [Repository Structure](#repository-structure)

</div>

---

Each skill in this repository lives in its own top-level directory (`<skill-name>/SKILL.md`) and uses **progressive disclosure**—keeping the main instruction file concise while placing deep references and executable utilities in `references/` and `scripts/`.

## Skills Catalog

| Skill | Focus | Key Capabilities | Entry |
| :--- | :--- | :--- | :--- |
| **`courseware-pptx-studio`** | Academic & technical slide engineering | Dual-mode spec builder & 4-stage gated PPTX pipeline (`python-pptx` + native OMML + programmatic diagrams) with PowerPoint + WPS pixel-level overflow QA | [`SKILL.md`](./courseware-pptx-studio/SKILL.md) |
| **`feishu-workflow`** | Feishu / Lark full-domain automation | Lightweight single-entry router over official `@larksuite/cli` (`larksuite/cli`) that loads all 25 embedded `lark-*` module docs on demand with auth & exit-10 safety gates | [`SKILL.md`](./feishu-workflow/SKILL.md) |
| **`research-depth`** | Deep technical investigation | Single-direction research methodology: locate the real boundary via literature/patents, test falsifiable hypotheses, and report only verified advances | [`SKILL.md`](./research-depth/SKILL.md) |

---

## Featured Workflows

### `courseware-pptx-studio`

An end-to-end production and quality-assurance studio for editable 16:9 academic and teaching decks, designed to solve real-world rendering drift between **Microsoft PowerPoint** and **WPS Presentation** (line-box expansion, OMML compatibility, CJK/Latin font locking, and card-border clipping).

<p align="center">
  <img src="./courseware-pptx-studio/assets/workflow-overview.png" alt="courseware-pptx-studio Dual-Mode Architecture" width="100%" />
</p>

#### What Is Included
- **Progressive-Disclosure Modules ([`references/`](./courseware-pptx-studio/references/prompt-architecture.md))**:
  - [`prompt-architecture.md`](./courseware-pptx-studio/references/prompt-architecture.md) — 6-section parameterized specification skeleton & iterative defect-hardening loop.
  - [`academic-visual-preset.md`](./courseware-pptx-studio/references/academic-visual-preset.md) — Overridable pure-white academic theme, locked 16:9 safe-zone coordinates, and 4 non-mixing semantic containers.
  - [`omml-and-typography.md`](./courseware-pptx-studio/references/omml-and-typography.md) — Shape-level `<mc:Choice>`/`<mc:Fallback>` OMML rules, `<m:degHide>` & `<m:grow>` controls, and WPS `+15%–25%` height budgeting.
  - [`diagram-and-paper-module.md`](./courseware-pptx-studio/references/diagram-and-paper-module.md) — `matplotlib`/`Pillow` diagram guardrails and academic-paper / case-study adaptation protocol.
  - [`notes-and-qa-checklist.md`](./courseware-pptx-studio/references/notes-and-qa-checklist.md) — Fixed 4-section Speaker Notes protocol (including zero-barrier figure guides) and 11-point final QA checklist.
- **Executable Toolkit ([`scripts/`](./courseware-pptx-studio/scripts/slide_qa.py))**:
  - [`omml_helper.py`](./courseware-pptx-studio/scripts/omml_helper.py) — Importable OOXML/OMML builder (`m_run`, `m_frac`, `m_rad`, `m_nary`, `m_matrix`, `m_accent`, `append_mixed_runs`, `wrap_shape_with_fallback`).
  - [`slide_qa.py`](./courseware-pptx-studio/scripts/slide_qa.py) — Multi-command QA CLI:

| Subcommand | Purpose |
| :--- | :--- |
| `init-spec` | Scaffold a clean, anonymized project-level PPTX specification (`--preset academic\|minimal`, `--modules omml,diagram,paper`) |
| `audit` | Static OOXML check for aspect ratio, safe-zone bounds, OMML wrappers/tags, CJK/Latin font drift, stray Unicode traps, and 4-part Speaker Notes |
| `render` | Export slides to PNG via PowerPoint COM, WPS COM, and/or LibreOffice fallback with explicit missing-engine reporting |
| `scan` | Map card bounding boxes onto rendered PNGs to detect bottom-edge dark-pixel collisions (`gray < 150`) and verify bottom padding |
| `contact-sheet` | Stitch rendered slides into labeled `<= 2x2` grids for crisp visual inspection |

<details>
<summary>Quick CLI example</summary>

```bash
# 1. Generate a reusable courseware specification template
python courseware-pptx-studio/scripts/slide_qa.py init-spec --output ./course_spec.md --preset academic --modules omml,diagram

# 2. Run static OOXML compliance audit
python courseware-pptx-studio/scripts/slide_qa.py audit --pptx deck.pptx --output qa/audit.json

# 3. Export PNGs on available engines (PowerPoint + WPS on Windows; LibreOffice fallback)
python courseware-pptx-studio/scripts/slide_qa.py render --pptx deck.pptx --out-dir qa/renders --engines auto --output qa/render.json

# 4. Run pixel-level bottom-edge overflow scan & generate 2x2 review sheets
python courseware-pptx-studio/scripts/slide_qa.py scan --pptx deck.pptx --png-dir qa/renders/wps --output qa/scan_wps.json --annotated-dir qa/annotated
python courseware-pptx-studio/scripts/slide_qa.py contact-sheet --png-dir qa/renders/wps --out-dir qa/sheets --grid 2x2 --output qa/sheets.json
```

</details>

---

### `feishu-workflow`

A compact single-entry router for operating Feishu / Lark via the official [`larksuite/cli`](https://github.com/larksuite/cli) (`@larksuite/cli`), avoiding prompt bloat from installing 25+ separate `lark-*` skills:
- **On-demand embedded docs** — routes tasks across calendar, tasks, IM, Docs/Wiki/Drive, Base, Sheets/Slides, Mail, Meetings/Minutes, Approvals, OKR, Contacts, and Spark apps via `lark-cli skills read lark-<module>`.
- **Safety & auth guardrails** — enforces `--as user` vs `--as bot` separation, verbatim URL + `lark-cli auth qrcode` authorization, JSON `ok == true` checks, relative-path rules, and exit-code `10` high-risk confirmation gates.
- **Zero vendored secrets/binaries** — relies on your local `lark-cli` installation on `PATH` and keeps credentials outside the repository.

> Built to pair with upstream [`larksuite/cli`](https://github.com/larksuite/cli). See [`feishu-workflow/SKILL.md`](./feishu-workflow/SKILL.md).

---

### `research-depth`

A focused discipline for technical research, literature/patent scoping, and experimental loops:
- **Find the true edge first** — verify the closest published work and limits before proposing directions.
- **Push one idea deeply** — actively try to falsify the current hypothesis instead of spreading across shallow tangents.
- **Report evidence, not tours** — lead with what actually moves the boundary and state what blocks the next layer.

> Adapted from `vtrivedy/skills` (`skills/research-depth`, branch `main`). See [`research-depth/SKILL.md`](./research-depth/SKILL.md).

---

## Quick Install

Clone the repository and copy (or symlink) the desired `<skill-name>/` directory into your agent's skills root:

| Platform | Global Skills Path | Workspace-Local Path |
| :--- | :--- | :--- |
| **Antigravity** | `~/.gemini/config/skills/` | `.agents/skills/` |
| **Codex** | `~/.agents/skills/` | `.agents/skills/` |
| **Claude Code** | `~/.claude/skills/` | `.claude/skills/` |
| **Gemini CLI** | `~/.gemini/skills/` | `.gemini/skills/` |
| **OpenCode** | `~/.config/opencode/skills/` | `.opencode/skills/` |

<details>
<summary>Copy commands (PowerShell / Bash)</summary>

**Windows PowerShell** (example: install `courseware-pptx-studio` globally for Antigravity):
```powershell
git clone https://github.com/Sugarcgmade/Skills.git
New-Item -ItemType Directory -Force "$env:USERPROFILE\.gemini\config\skills" | Out-Null
Copy-Item -Recurse -Force ".\Skills\courseware-pptx-studio" "$env:USERPROFILE\.gemini\config\skills\courseware-pptx-studio"
```

**macOS / Linux Bash** (example: install into `~/.agents/skills/`):
```bash
git clone https://github.com/Sugarcgmade/Skills.git
mkdir -p ~/.agents/skills
cp -R ./Skills/courseware-pptx-studio ~/.agents/skills/
```

</details>

---

## Repository Structure

```text
Skills/
├── AGENTS.md                           # Workspace governance & publishing rules
├── README.md                           # Repository overview (English)
├── README.zh-CN.md                     # Repository overview (Simplified Chinese)
├── .gitignore                          # Excludes Python bytecode & OS metadata
├── courseware-pptx-studio/
│   ├── SKILL.md                        # Dual-mode workflow entry & quick router
│   ├── assets/                         # Bilingual architecture overview visuals
│   ├── references/                     # 5 progressive-disclosure spec & QA modules
│   └── scripts/                        # omml_helper.py + slide_qa.py CLI
├── feishu-workflow/
│   └── SKILL.md                        # Unified Feishu/Lark router for @larksuite/cli
└── research-depth/
    └── SKILL.md                        # Deep single-direction research workflow
```

Workspace conventions and contribution guidelines live in [`AGENTS.md`](./AGENTS.md).
