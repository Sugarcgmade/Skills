# Native OMML Equations & Dual-Engine Typography (Optional Module 1)

Load this reference whenever a deck contains mathematical expressions,
scientific notation, or mixed CJK/Latin technical prose. All XML primitives
described here are implemented in `scripts/omml_helper.py`.

---

## 1. Dual-Engine Native OMML Requirements

1. **Native OOXML only**: Every mathematical expression—in body cards, headings,
   and table cells—must be an editable OOXML Math (`OMML`) object. Never embed
   raster equation screenshots, vector-flattened formula images, or third-party
   LaTeX plugin objects.
2. **Shape-level compatibility envelope**: PowerPoint (`a14:m`) and WPS require
   any text shape containing OMML to be wrapped at the **shape level** (`<p:sp>`)
   inside `<mc:AlternateContent>`:
   ```xml
   <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
     <mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">
       <p:sp>
         <!-- normal shape XML with <a14:m><m:oMathPara><m:oMath>...</m:oMath></m:oMathPara></a14:m> -->
       </p:sp>
     </mc:Choice>
     <mc:Fallback>
       <p:sp>
         <!-- matching shape geometry with plain-text fallback runs -->
       </p:sp>
     </mc:Fallback>
   </mc:AlternateContent>
   ```
   Always call `omml_helper.wrap_shape_with_fallback(slide, shape, fallback_text)`
   after populating a shape with OMML.
3. **Radical `<m:degHide>` attribute**: Square roots must explicitly set
   `<m:radPr><m:degHide m:val="1"/></m:radPr>` with an empty `<m:deg/>` element;
   $n$-th roots set `<m:degHide m:val="0"/>` with populated `<m:deg>...</m:deg>`.
   Omitting `<m:degHide>` causes malformed root boxes in WPS.
4. **Context-aware `<m:grow>` on large n-ary operators (`∑`, `∫`, `∏`, `⋃`)**:
   - **Standalone display equations**: Use `<m:limLoc m:val="undOvr"/>` and
     `<m:grow m:val="1"/>` so operator limits stack cleanly and scale to match
     tall integrands/summands.
   - **Inside matrices (`<m:m>`) or table cells**: Force
     `<m:limLoc m:val="subSup"/>` and `<m:grow m:val="0"/>`. Otherwise WPS
     over-stretches operators inside cells and blows out row height.

---

## 2. Formula Layout & Line-Break Guardrails

1. **Inline vs. display placement**:
   - Short inline symbols or brief expressions stay on the same line as
     explanatory text.
   - Complex equations, stacked fractions, matrices, and expressions with large
     operators (`∑`, `∫`) or multi-level scripts should sit on their own
     centered display line so operators are never shrunk inside CJK line height.
   - Multi-line derivations align vertically on `=`, `<=`, `>=`, or logical
     relation symbols, preserving clear human explanatory transitions.
2. **Zero mid-expression line breaks**: Never allow an inline or display formula
   (e.g., coordinate tuples, equalities, integrals) to split across lines mid-expression.
   If a line is too tight, tighten preceding prose, widen the container, or move
   the entire formula to a centered display line.
3. **Zero orphaned trailing punctuation**: Punctuation immediately following an
   inline formula (`)`, `，`, `。`, `；`, `,`, `.`) must never wrap alone onto
   the start of the next line.

---

## 3. Mixed CJK / Latin / Symbol Typography Rules

1. **Per-run explicit font assignment**: For mixed CJK + Latin text, split into
   explicit runs and assign fonts on every run:
   - CJK characters: `<a:ea typeface="楷体"/>` (or spec-configured CJK font).
   - Latin letters & digits: `<a:latin typeface="Times New Roman"/>` and
     `<a:cs typeface="Times New Roman"/>`.
   - Inside OMML `<m:r>`: `<a:latin typeface="Cambria Math"/>`,
     `<a:cs typeface="Cambria Math"/>`, `<a:ea typeface="楷体"/>`. Use
     `<m:rPr><m:sty m:val="p"/></m:rPr>` for upright numbers, operators, units,
     and standard function names (`sin`, `cos`, `lim`, `det`); leave `<m:rPr/>`
     default italic for math variables.
2. **Ban fallback-prone plain-text symbols**:
   - Never leave `°` (degree), `×` (multiply), or Greek letters (`α`, `β`, `λ`,
     `Δ`, `Ω`, etc.) in plain CJK text runs—Chinese locales substitute full-width
     glyphs, creating a huge unintended blank gap to the right of the symbol.
     Wrap them with adjacent numbers/variables inside OMML (`Cambria Math`) or
     lock explicit Latin font runs without extra spaces.
   - Never use raw Unicode mathematical angle brackets (`⟨`, `⟩`) or combining
     diacritical marks (combining overline `\u0304`, tilde `\u0303`, hat
     `\u0302`) in plain text. Build them with `m_delim(..., "⟨", "⟩")` and
     `m_accent(...)` in OMML.

---

## 4. WPS-First Vertical Height Budgeting

WPS Presentation routinely renders OMML inline scripts, stacked fractions, and
large operators **15%–25% taller** (and slightly wider, occasionally pushing
1–2 trailing CJK characters onto an extra line) than Microsoft PowerPoint.

Use this conservative height budget for any card containing standalone large
operators, stacked fractions, or matrices:

```text
card_height >= header_or_title_height
             + wrapped_text_lines * line_height * 1.15
             + display_formula_count * max(0.85 in, estimated_formula_height)
             + 0.25 in  (bottom safety margin)
```

- Maintain line spacing `>= 1.08x` (recommended `1.12x–1.20x`).
- Leave `>= 0.16 in` vertical gap below any card containing display large
  operators/matrices before the next card or table.
- If stacked cards exceed `y = 7.00 in`, resolve in this order:
  1. Rebalance vertical heights with a roomier sibling card on the same slide;
  2. Reflow into a 2-column layout;
  3. Split naturally into two slides.

---

## 5. Quick Usage Pattern with `scripts/omml_helper.py`

```python
import sys
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches

# Replace <SKILL_DIR> with the installed path of courseware-pptx-studio
sys.path.insert(0, str(Path("<SKILL_DIR>/scripts").expanduser()))
import omml_helper as om

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])

tb = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(10.0), Inches(1.6))
tf = tb.text_frame
tf.word_wrap = True

# Mixed CJK + inline OMML sentence
p0 = tf.paragraphs[0]
om.append_mixed_runs(
    p0,
    [
        ("text", "设样本集合为 "),
        ("omml", [om.m_sub(om.m_run("x", 16), om.m_run("i", 16))]),
        ("text", "，其算术平均定义如下："),
    ],
    size_pt=16,
)

# Display equation with large operator (grow=1, undOvr)
p1 = tf.add_paragraph()
eq = [
    om.m_accent(om.m_run("x", 18), "\u0304"),
    om.m_run("=", 18, italic=False),
    om.m_frac([om.m_run("1", 18, italic=False)], [om.m_run("n", 18)]),
    om.m_nary(
        "∑",
        [om.m_sub(om.m_run("x", 18), om.m_run("i", 18))],
        sub=[om.m_run("i", 14), om.m_run("=1", 14, italic=False)],
        sup=[om.m_run("n", 14)],
        in_matrix_or_table=False,
    ),
]
om.append_omml_to_paragraph(p1, eq, display=True)

# Mandatory PowerPoint + WPS dual-compatible shape wrapper
om.wrap_shape_with_fallback(slide, tb, fallback_text="设样本集合为 x_i，其算术平均为 (1/n) sum x_i")
```
