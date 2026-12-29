---
name: courseware-pptx-studio
description: >-
  End-to-end workflow for building reusable academic/teaching PPTX specifications
  and producing editable 16:9 lecture decks with dual-engine (PowerPoint + WPS)
  pixel-level quality assurance. Use when the user asks to design or harden a
  courseware PPT prompt/spec, turn multi-source teaching materials (outlines,
  textbooks, legacy slides, research papers) into polished editable PPTX files
  via python-pptx + native OMML formulas + programmatic diagrams, or audit and
  visually verify slides for overflow, typography, formula rendering, and
  structured speaker notes.
---

# Courseware PPTX Studio

A dual-mode production studio for university courses, technical lectures, and
specialized teaching slide decks:

- **Mode A — Spec & Prompt Engineering**: Distill course context, multi-source
  material rules, visual skeleton, and hard constraints into a reusable
  project-level specification, and iteratively harden it from real rendering
  feedback.
- **Mode B — 4-Stage Gated Production & Dual-Engine QA**: Generate editable
  16:9 `.pptx` decks with `python-pptx`, native PowerPoint/WPS-compatible OMML
  equations, high-DPI programmatic diagrams, structured 4-part speaker notes,
  and automated static + pixel-level overflow verification.

## Quick Mode Router

Choose the entry mode based on the user's request:

| Situation | Entry Mode | Load References |
| :--- | :--- | :--- |
| Starting a new course series, writing a reusable PPT prompt/spec, or hardening an existing spec after trial runs | **Mode A** | [prompt-architecture.md](./references/prompt-architecture.md), [academic-visual-preset.md](./references/academic-visual-preset.md) |
| Building a slide deck from source materials (outline doc, textbook PDF, legacy slides, paper PDF) | **Mode B** | [academic-visual-preset.md](./references/academic-visual-preset.md), [notes-and-qa-checklist.md](./references/notes-and-qa-checklist.md) |
| Deck contains mathematical equations, technical notation, or strict CJK/Latin typography | **Optional Module 1** | [omml-and-typography.md](./references/omml-and-typography.md) + import `scripts/omml_helper.py` |
| Deck needs programmatic diagrams, multi-panel figures, or adapts academic papers / applied case studies | **Optional Module 2** | [diagram-and-paper-module.md](./references/diagram-and-paper-module.md) |
| Auditing, rendering, or fixing overflow on an existing `.pptx` | **Mode B — Stage 4** | [notes-and-qa-checklist.md](./references/notes-and-qa-checklist.md) + run `scripts/slide_qa.py` |

## Core Non-Negotiable Principles

1. **Multi-source authority & zero silent edits**: Treat the lecture outline
   document as the narrative spine, authoritative textbooks/standards as theory
   truth, legacy slides as layout/depth reference, and cover references as cover
   style only. If sources conflict or contain suspected typos, **list every
   discrepancy explicitly**; never choose or rewrite silently.
2. **Academic textbook register**: Slide body text must be formal, restrained,
   and structured (establish space/context, objects, notation, and applicability
   conditions before formulas or claims). Ban exclamation marks, colloquialisms,
   rhetorical questions, speech-script prose, marketing/summary callout bloat,
   and slide-bottom footnote lines (`注：……`). Move intuitive verbal explanations
   and brief remarks into Speaker Notes.
3. **Zero fabrication**: Never invent formulas, experimental metrics, or data
   charts. List all proposed new diagrams (slide location, content, teaching
   purpose) before drawing.
4. **WPS-first anti-overflow discipline**: Always budget card heights for the
   taller rendering engine (WPS renders OMML/CJK line boxes 15%–25% taller than
   PowerPoint). Never crush font sizes or compress line spacing below `1.08x` to
   force content into a tight box; rebalance cards, switch to two columns, or
   split slides naturally instead.
5. **Dual-compatible native formulas** (when Module 1 is active): All math in
   body text, titles, and table cells must use native OOXML OMML via
   shape-level `<mc:Choice>` + `<mc:Fallback>` (never image equations or bare
   Unicode fallbacks).

---

## Mode A: Spec & Prompt Construction / Iterative Hardening

Use this mode when setting up a reusable prompt specification for a new course
or refining a specification after reviewing draft decks. Read
[prompt-architecture.md](./references/prompt-architecture.md) first.

### A1. Initialize Parameterized Spec
Generate a clean, anonymized baseline specification file:
```bash
python scripts/slide_qa.py init-spec --output ./course_ppt_spec.md --preset academic --modules omml,diagram
```
*(If `uv` is installed, you may also run `uv run scripts/slide_qa.py ...`.)*

### A2. Guided Six-Dimension Alignment
Interview the user concisely (batching 2–4 high-leverage questions at a time) to
fill the spec parameters:
1. **Course & audience profile** (course name, instructor label, audience level,
   target slide range, 16:9 editable `.pptx`).
2. **Source material roles** (outline doc, authoritative theory source, legacy
   slides, cover asset, paper PDFs) and content boundaries (e.g., omit formal
   proofs, limit end-of-deck extensions to open reflection without locking
   future lectures).
3. **Visual system** (adopt default Pure-White Academic preset from
   [academic-visual-preset.md](./references/academic-visual-preset.md) or
   override palette, fonts, cover layout, and semantic containers).
4. **Optional enhancement modules** (OMML math & CJK/Latin typography,
   programmatic diagrams, academic paper / applied case adaptation).
5. **Speaker Notes protocol** (4 fixed sections: brief note, spoken points,
   provenance tags, zero-barrier figure guide).
6. **Gating & QA thresholds** (interactive stage gates vs explicit full-auto
   override; dual-engine rendering and pixel-scan acceptance bar).

### A3. Iterative Hardening Loop
Whenever a trial deck reveals recurring visual, formula, or content defects, do
not rely on ad-hoc chat reminders. Convert each failure into a durable rule:
1. **Diagnose root cause** (e.g., WPS line-box expansion, inline equation wrap,
   degree symbol full-width whitespace, floating subplot titles).
2. **Quantify the constraint** (exact inch bounds, minimum padding, XML flags,
   banned patterns, or pixel threshold).
3. **Patch the matching spec section** and **add a corresponding check** to the
   final QA checklist so every subsequent lecture inherits the fix automatically.

---

## Mode B: 4-Stage Gated Production & Dual-Engine QA

> **Gating Policy**: By default, **do not advance past Stage 1 or Stage 2
> without explicit user approval**. If the user explicitly authorizes a
> full-auto run (e.g., *"无需审查，直接做到最后"* / *"run end-to-end without
> pauses"*), execute every internal check strictly at each stage and place a
> consolidated report of source conflicts, errata, and dual-engine QA results at
> the top of the final summary.

### Stage 1: Material Analysis, Conflict Surfacing & Outline
1. Inventory all input files and map each to its authoritative role (outline
   spine, theory baseline, legacy reference, cover asset, or paper/case PDF).
   If no legacy slides exist, construct directly from the outline document plus
   authoritative textbooks/references.
2. Detect and list:
   - **Source conflicts & suspected errata** (never silently resolve).
   - **Proposed new figures/diagrams table** (slide index, visual content,
     pedagogical purpose, data source or schematic basis).
   - **Complete slide-by-slide outline** (natural slide count driven by density;
     no filler padding or forced splitting; mark semantic container types and
     figure placements targeting ~35%–45% figure coverage when applicable).
3. **Gate 1**: Wait for user confirmation (unless full-auto override is active).

### Stage 2: Cover & Representative Sample Slides
1. Lock the visual skeleton and design tokens (from the project spec or
   [academic-visual-preset.md](./references/academic-visual-preset.md)).
2. Build the **Cover slide** + **2 representative content slides** (ideally one
   dense concept/formula slide and one text+diagram slide) using `python-pptx`
   (importing `scripts/omml_helper.py` whenever equations appear).
3. Run `slide_qa.py audit` and render/inspect the sample slides to verify exact
   header/footer lock, typography, OMML editability, and notes structure.
4. **Gate 2**: Wait for user confirmation of visual style before scaling up.

### Stage 3: Batched Full-Deck Generation
1. Build the remaining slides in **batches of 5–10 slides**, maintaining a
   clean modular Python build script (reusing shared layout, container, header,
   footer, and OMML helper functions).
2. For programmatic figures (`matplotlib` / `Pillow`) and real-world PDF figure
   crops, enforce [diagram-and-paper-module.md](./references/diagram-and-paper-module.md).
3. Populate every slide's Speaker Notes following the exact 4-section structure
   in [notes-and-qa-checklist.md](./references/notes-and-qa-checklist.md).
4. After **each batch**, run `slide_qa.py audit` and fix any static violations
   (overflowing coordinates, missing OMML wrappers, font drift, missing figure
   notes, low-density pages < 60%) before starting the next batch.

### Stage 4: Final Dual-Engine Render, Pixel Scan & Visual Audit
Run the full automated + visual verification pipeline (all command outputs write
to files; inspect only the summary JSON and flagged slide images):

```bash
# 1. Static OOXML compliance audit
python scripts/slide_qa.py audit --pptx deck.pptx --output qa/audit.json

# 2. Dual-engine render (PowerPoint + WPS on Windows; LibreOffice fallback)
python scripts/slide_qa.py render --pptx deck.pptx --out-dir qa/renders --engines auto --output qa/render.json

# 3. Pixel-level card bottom-edge collision & padding scan (run per rendered engine)
python scripts/slide_qa.py scan --pptx deck.pptx --png-dir qa/renders/wps --output qa/scan_wps.json --annotated-dir qa/annotated_wps
python scripts/slide_qa.py scan --pptx deck.pptx --png-dir qa/renders/powerpoint --output qa/scan_ppt.json

# 4. Generate high-res 2x2 contact sheets (max 4 slides per sheet) for visual review
python scripts/slide_qa.py contact-sheet --png-dir qa/renders/wps --out-dir qa/sheets_wps --grid 2x2 --output qa/sheets_wps.json
```

5. **Fix-and-rescan loop**:
   - Inspect every slide flagged by `audit.json` or `scan_*.json` at full single-slide
     resolution, plus review all `2x2` contact sheets against the 11-item checklist
     in [notes-and-qa-checklist.md](./references/notes-and-qa-checklist.md).
   - Resolve layout collisions in strict priority order:
     `(a) Rebalance adjacent card heights inside y = 1.08–7.00 in` ->
     `(b) Switch stacked cards to 2-column layout` ->
     `(c) Split naturally into two balanced slides`.
   - Re-render and re-scan until pixel collisions = `0` on all available engines
     and static hard errors = `0`.

---

## Utility Scripts Reference

Both scripts live in `scripts/` inside this skill directory and support direct
`python` invocation (and `uv run` via PEP 723 metadata).

### `scripts/omml_helper.py`
Reusable library for `python-pptx` generation scripts (add this skill's
`scripts/` directory to `sys.path` and `import omml_helper`):
- `wrap_shape_with_fallback(slide, shape, fallback_text=None)` — wraps a shape
  containing OMML in shape-level `<mc:AlternateContent>` (`<mc:Choice>` +
  `<mc:Fallback>`) for PowerPoint + WPS double-click editability.
- `m_run`, `m_frac`, `m_sup`, `m_sub`, `m_subsup`, `m_rad`, `m_nary`, `m_delim`,
  `m_matrix`, `m_accent`, `m_func` — compliant OMML builders with automatic
  `Cambria Math` binding, `<m:degHide>`, and context-aware `<m:grow>` control
  (`grow=1` for display; `grow=0` + `subSup` inside matrices and table cells).
- `append_omml_to_paragraph(p, omml_nodes, display=False)` &
  `append_mixed_runs(p, segments, size_pt, ...)` — mixes CJK, Latin/digits, and
  inline OMML runs cleanly without font drift.

### `scripts/slide_qa.py`
Multi-command QA & scaffolding CLI (all commands write structured output to
`--output` and exit `1` on execution errors):
- `init-spec`: create an anonymized project-level PPTX spec markdown file.
- `audit`: run static OOXML checks (aspect ratio, skeleton bounds, fonts, OMML
  tags, stray Unicode symbols, register/prohibited terms, 4-part notes).
- `render`: export slides to PNG via PowerPoint COM, WPS COM, and/or LibreOffice.
- `scan`: map PPTX card shapes onto rendered PNGs and detect bottom-edge dark
  pixel collisions (`[y_bot - 6px, y_bot + 14px]`, grayscale `< 150`) and
  insufficient bottom padding.
- `contact-sheet`: stitch slide PNGs into labeled `2x2` grids for visual review.

---

## Error Handling & Graceful Degradation

- **Missing one Windows rendering engine (PowerPoint or WPS)**: Run full render,
  pixel scan, and contact-sheet review on the installed engine(s), and **surface
  a prominent warning** in both `render.json` and the final user summary naming
  the unverified engine. Never claim dual-engine verification if an engine was
  unavailable.
- **Neither PowerPoint nor WPS available (e.g., Linux/macOS)**: Fall back to
  LibreOffice (`soffice --headless --convert-to pdf` + PyMuPDF PNG export) if
  installed, run `scan` and `contact-sheet`, and explicitly advise manual
  verification in PowerPoint/WPS.
- **Missing Python dependency**: Scripts fail cleanly with exit code `1` and
  print the exact missing package name (`python-pptx`, `Pillow`, `pywin32`,
  `lxml`, `PyMuPDF`).

---

## Common Mistakes

1. **Trusting PowerPoint renders alone**: WPS renders OMML equations and CJK
   mixed lines 15%–25% taller; a slide that barely fits in PowerPoint will clip
   card borders or overlap tables in WPS. Always check `scan` on WPS when
   available and reserve `0.22–0.28 in` bottom padding inside formula cards.
2. **Omitting shape-level `<mc:AlternateContent>` or `<m:degHide>`**: Raw
   `<a14:m>` elements without `<mc:Choice>/<mc:Fallback>` or radicals without
   `<m:degHide m:val="1"/>` may display blank boxes or broken roots in WPS or
   older PowerPoint builds. Always build via `scripts/omml_helper.py`.
3. **Leaving stray `°`, `×`, Greek letters, or `⟨⟩` in plain text**: Under CJK
   locales these silently fall back to full-width glyphs, creating ugly gaps
   after the character. Wrap them in OMML runs or lock explicit Latin runs.
4. **Dumping dense prose or notes onto the slide body**: Keep slide text crisp
   and formal; put analogies, teaching cues, provenance tags, and zero-barrier
   figure explanations in Speaker Notes with blank lines between items.
5. **Reviewing `3x3` or `4x4` tiny thumbnails**: Small thumbnails hide clipped
   subscripts and overlapping arrowheads. Never exceed `2x2` (4 slides per sheet)
   for contact-sheet review, and always inspect flagged slides at full size.
