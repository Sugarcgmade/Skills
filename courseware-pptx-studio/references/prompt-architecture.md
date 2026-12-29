# Prompt & Spec Architecture (Mode A)

This reference defines how to construct a reusable, project-level courseware
PPTX specification from scratch and how to iteratively harden it across trial
runs without losing generality.

---

## 1. Six-Section Specification Skeleton

A robust teaching-slide specification separates **immutable governance** from
**project variables** across six sections:

### Section 1: Context Profile & Deliverable Contract
Parameterize all project-specific identity and scope fields so the same spec
architecture transfers cleanly to any course:

| Placeholder | Meaning | Example Pattern |
| :--- | :--- | :--- |
| `{{COURSE_NAME}}` | Course or lecture series title | `"<Course Title>"` |
| `{{INSTRUCTOR_LABEL}}` | Presenter identity displayed on cover | `"<Instructor Name / Title>"` |
| `{{TARGET_AUDIENCE}}` | Student level & disciplinary background | `"Undergraduate / Graduate <Discipline> students"` |
| `{{SLIDE_RANGE}}` | Natural expected slide count | `"35–50 slides (driven by content density; never pad)"` |
| `{{ASPECT_RATIO}}` | Slide canvas geometry | `"16:9 (13.333 × 7.5 in)"` |
| `{{DELIVERY_FORMAT}}` | Editable deliverable format | `"Editable .pptx (native text, tables, OMML)"` |

### Section 2: Multi-Source Material Hierarchy & Conflict Protocol
Explicitly assign a single authority role to every input artifact:

1. **Primary Narrative Spine** (e.g., lecture outline / teaching-flow doc):
   Governs topic order, emphasis, and pacing.
2. **Authoritative Theory Baseline** (e.g., textbook chapters, standards,
   official manuals): Governs rigorous definitions, formulas, notation, and
   verified numerical examples.
3. **Legacy Reference Deck** (optional prior `.ppt`/`.pptx`/`.pdf`): Guides
   depth of coverage and visual reference. When absent, construct directly from
   Role 1 + Role 2.
4. **Cover Style Reference** (optional image or slide): Used strictly for cover
   composition/branding—never dictates body content.
5. **Thematic / Paper Sources** (optional journal articles, theses, or case
   reports): Triggers the Paper & Case-Study Adaptation Protocol (see
   [diagram-and-paper-module.md](./diagram-and-paper-module.md)).

**Hard Conflict Rule**: Whenever two sources disagree on notation, sign
conventions, numerical values, or logic sequence—or when an original file
contains a suspected typo—list every discrepancy in Stage 1 and wait for
confirmation (or highlight prominently in the final report under explicit
full-auto mode). Never silently overwrite source logic.

### Section 3: Content Boundaries & Academic Register
Define positive and negative textual constraints explicitly:
- **Pedagogical scope**: State what to include (definitions, theorems,
  worked examples, conceptual diagrams) and what to omit (e.g., formal proofs,
  redundant derivations, or hardware BOMs).
- **Textbook-style exposition**: Introduce the domain/space, objects, symbols,
  and applicability conditions before presenting formulas or conclusions.
- **Strict register guardrails**:
  - Formal, restrained academic prose; zero exclamation marks (`!` / `！`).
  - No colloquialisms, hype words, mnemonics, rhetorical questions, or
    verbatim speech-script phrasing on slide bodies.
  - No cluttered "Summary / Takeaway / Insight" callout boxes stacked on body
    slides, and no slide-bottom `注：……` lines stealing vertical space.
- **Foreign-language digestion**: Convert English handouts/papers into standard
  target-language academic terminology (retaining classic proper names and
  canonical algorithm names in original form where standard); never paste large
  untranslated paragraphs.
- **Extension boundary**: Optional closing extensions belong under a clear
  "Post-Class Reflection / Discussion" framing tied to the current lecture—never
  prescribe or lock future lecture syllabi or chapter numbering.
- **Structured Speaker Notes**: Mandate the fixed 4-section notes protocol
  (see [notes-and-qa-checklist.md](./notes-and-qa-checklist.md)).

### Section 4: Visual System, Layout Skeleton & Semantic Containers
Lock exact measurable coordinates and tokens rather than vague adjectives:
- **Canvas & chrome**: Background color, top accent bar (`y`, `h`), header
  typography & divider (`y`), safe margins (`left`, `right`, usable width),
  body vertical window (`y_min` to `y_max`), and footer (`y`, `h`, left/right
  text slots).
- **Semantic containers**: Map distinct pedagogical roles (e.g., Definition,
  Theorem, Example, Corollary—or custom humanities/engineering equivalents like
  Concept, Case, Method, Comparison) to distinct, non-overlapping visual
  structures and ban cross-mixing.
- **Dynamic sizing & density**: Require cards to size dynamically around actual
  rendered content (with explicit bottom padding ranges), forbid stretching
  empty containers to the bottom margin, and trigger slide merge or enrichment
  whenever effective content covers `< 60%` of the body window.

### Section 5: Technical Guardrails (Optional Modules)
Enable only the modules relevant to the discipline:
- **OMML & Typography Module** ([omml-and-typography.md](./omml-and-typography.md)):
  Per-run font locking, native OMML encapsulation, no mid-formula wrapping,
  large-operator `<m:grow>` rules, and WPS `+15%–25%` height budgeting.
- **Diagram & Paper/Case Module** ([diagram-and-paper-module.md](./diagram-and-paper-module.md)):
  Target diagram coverage (`35%–45%`), subplot title-to-axes spacing, flowchart
  label anti-occlusion, real-figure PDF cropping vs vector redrawing, and strict
  data provenance.

### Section 6: Gated Production Workflow & Verification Criteria
- Four-stage pipeline: Outline & figure list -> Cover + 2 sample slides ->
  Batched generation (5–10 slides/batch with per-batch checks) -> Final
  dual-engine rendering, pixel-level bottom-edge scanning, and `<= 2x2` visual
  review.
- Explicit gating policy plus optional full-auto escape hatch with mandatory
  consolidated reporting.

---

## 2. Iterative Hardening Loop (Turning Trial Defects into Durable Specs)

Early specifications naturally start underspecified (e.g., "clean academic blue
style, editable equations, check for overflow"). A mature spec is built by
systematically harvesting defects observed during the first 1–3 trial decks:

| Step | Action | Weak (Ad-Hoc) Fix | Hardened (Spec-Grade) Rule |
| :--- | :--- | :--- | :--- |
| **1. Observe** | Inspect real PowerPoint + WPS exports of a trial deck | "Make card 2 slightly taller" | Notice WPS renders OMML/CJK line boxes 15%–25% taller than PowerPoint |
| **2. Quantify** | Turn the defect into an objective coordinate, threshold, or XML attribute | "Don't let equations clip" | Lock body `y ∈ [1.08, 7.00] in`, formula card bottom padding `0.22–0.28 in`, formula net height `>= 0.85 in` |
| **3. Generalize** | Strip lecture-specific nouns so the rule applies to every future deck | "Fix the sum on slide 14" | Mandate `<m:grow m:val="0"/>` + `subSup` for all n-ary operators inside `<m:m>` matrices and table cells |
| **4. Enforce** | Add the rule to both the Spec and the automated/final QA checklist | Rely on memory next time | Add a check in `slide_qa.py audit` / `scan` and require zero pixel collisions before delivery |

### Typical Hardening Milestones
When auditing an existing user prompt to upgrade it, check whether these common
gaps have been closed:
1. **Visual lock gaps**: Are margins, header divider `y`, body `y` bounds, and
   footer `y` numerically locked?
2. **Container ambiguity**: Does every core pedagogical block have a unique,
   non-overlapping visual grammar?
3. **Engine mismatch**: Does height estimation account for WPS rendering
   expansion, not just PowerPoint?
4. **XML & glyph fragility**: Are shape-level `<mc:Choice>/<mc:Fallback>`,
   `<m:degHide>`, `<m:grow>`, and full-width symbol traps (`°`, `×`, Greek)
   explicitly addressed?
5. **Notes usability**: Can an instructor who did not draw the figures explain
   every chart accurately from Speaker Notes alone?
6. **Special-lecture adaptability**: Does the spec stay coherent when a lecture
   has no legacy slides, uses English references, or centers on an applied
   research paper?
