# Default Visual Preset: Pure-White Academic Style

This preset provides a battle-tested, restrained academic design system for 16:9
(`13.333 in × 7.500 in`) courseware decks. Use it directly out of the box, or
override any token (palette, fonts, cover structure, container set) in the
project specification.

---

## 1. Color Palette Tokens

| Token | Hex | Default Usage |
| :--- | :--- | :--- |
| `canvas_bg` | `#FFFFFF` | All content, agenda, and section-transition slides (never tint the full canvas) |
| `primary_accent` | `#1B4F72` | Top edge bar, cover divider, theorem left accent strip, active progress pill, corollary title |
| `header_fill` | `#C6DEF1` | Definition header bar, example badge pill, table header row, cover short rule |
| `soft_fill` | `#EDF5FB` | Definition card body, header section pill, section-transition main card |
| `neutral_fill` | `#F4F7FA` | Theorem/example/corollary/general card body, inactive progress pill, table zebra rows |
| `border_light` | `#DFE8F0` | Corollary & general card border (`0.75–1.0 pt`) |
| `border_chrome` | `#D5E3EE` | Header divider line, header section pill stroke, diagram frame stroke |
| `footer_muted` | `#5D6D7E` | Footer text & page counter |
| `text_primary` | `#000000` | Slide titles, card headings, body text, and equations |

---

## 2. Locked Page Skeleton (`13.333 in × 7.500 in`)

Keep chrome coordinates identical across every slide in a series so advancing
slides never causes visual jitter:

| Zone | Exact Coordinates / Dimensions | Spec |
| :--- | :--- | :--- |
| **Safe horizontal margins** | `x_left = 0.58 in`, `x_right = 12.75 in` | Usable body width = `12.17 in` |
| **Top edge accent bar** | `x = 0.00 in`, `y = 0.00 in`, `w = 13.333 in`, `h = 0.08 in` | Solid `primary_accent` (`#1B4F72`), no border |
| **Header title (left)** | `x = 0.58 in`, `y = 0.18–0.84 in` | Bold `26–28 pt`, `text_primary` (`#000000`), primary CJK/sans/serif font |
| **Section pill (right)** | Right-aligned to `x = 12.75 in`, centered vertically in header | Rounded pill, fill `soft_fill` (`#EDF5FB`), border `border_chrome` (`#D5E3EE`), centered `13–14 pt` |
| **Header divider line** | `x = 0.58 in` to `12.75 in`, `y = 0.92 in` | Thin horizontal rule (`0.75–1.0 pt`), `border_chrome` (`#D5E3EE`) |
| **Usable body window** | `y = 1.08 in` to `y = 7.00 in` (net height = `5.92 in`) | All cards, tables, and diagrams must stay strictly inside this window |
| **Footer breathing gap** | `y = 7.00 in` to `7.16 in` | Minimum `0.16 in` clear white space above footer |
| **Footer bar** | `y = 7.16 in`, `h = 0.24 in` (`0.10 in` from bottom edge) | `11 pt`, `footer_muted` (`#5D6D7E`); left (`x = 0.58 in`): `{{COURSE_NAME}} · {{CHAPTER_TITLE}}`; right (aligned to `x = 12.75 in`): `X / N` |

---

## 3. Cover & Section Transition Layouts

### Cover Slide
- **Upper 40%** (`y = 0.00` to `~3.00 in`): Full-width horizontal banner image
  (e.g., institutional/thematic banner provided by the user, cropped cleanly
  without distortion).
- **Divider strip**: Immediately below banner, `h = 0.07 in`, solid
  `primary_accent` (`#1B4F72`).
- **Lower 60%**: Pure white (`#FFFFFF`), horizontally centered stack:
  1. Course title
  2. Chapter / lecture title
  3. Short horizontal accent rule (`header_fill` `#C6DEF1`)
  4. Optional keywords / lecture metadata
  5. Instructor / presenter block

### Section Transition Slide
- Pure white canvas (`#FFFFFF`) + standard top edge bar (`y = 0.00 in`,
  `h = 0.08 in`).
- **Top horizontal multi-node capsule progress bar**: Current section pill uses
  `primary_accent` (`#1B4F72`) fill with white text; all other sections use
  `neutral_fill` (`#F4F7FA`) with black text.
- **Centered hero card**: Rounded rectangle (`soft_fill` `#EDF5FB`) with a
  vertical left accent strip (`primary_accent` `#1B4F72`), a `PART XX` capsule
  badge (`header_fill` `#C6DEF1`), section title, and 3 concise preview bullets.

---

## 4. Four Core Semantic Containers (Non-Mixing Rule)

When semantic containers are enabled, **never mix styles across categories**.
For non-STEM disciplines, keep the same four distinct visual archetypes and
rename the semantic bindings in the project spec (e.g., Concept / Principle /
Case / Implication).

| Semantic Role | Visual Structure | Colors | Typography |
| :--- | :--- | :--- | :--- |
| **Definition** (`定义 X.Y`) | Rounded card + integrated top header band (~20% height; rounded top corners matching card, square bottom edge flush with body) | Body `#EDF5FB`; header band `#C6DEF1` | Header left-aligned, vertically centered, bold `#000000`, `19–20 pt`; body `17–18.5 pt` |
| **Theorem** (`定理 X.Y`) | Rounded card + thin vertical rounded accent strip hugging left edge (slightly inset top/bottom so it never protrudes past corners) | Body `#F4F7FA`; left strip `#1B4F72` | Title top-left, bold `#000000`, `18–19 pt`; body `16.5–17.5 pt` |
| **Example** (`例 X.Y`) | Rounded card + top-left rounded capsule badge (for label `例 X.Y`) + horizontally aligned bold title to its right + body below | Body `#F4F7FA`; badge `#C6DEF1` | Badge centered bold `#000000`, `15–16 pt`; title bold `#000000`, `18 pt`; body `16–17 pt` |
| **Corollary** (`推论 X.Y`) | Rounded card + thin subtle border (no top band, no left strip, no badge); generous internal vertical breathing room | Body `#F4F7FA`; border `#DFE8F0` (`0.75–1 pt`) | Title top-left, bold `#1B4F72`, `17.5–18 pt`; body `#000000`, `15.5–16.5 pt` with clear gap below title |

### Non-Core Modules
- **General note / recap / method card**: Rounded rectangle, fill `#F4F7FA`, thin
  border `#DFE8F0`, no drop shadow or ornate bevels.
- **Diagram / figure card**: Pure white fill `#FFFFFF` with thin border
  `#D5E3EE` (`0.75–1 pt`).
- **Tables**: Header row `#C6DEF1` (bold black), alternating zebra rows
  `#FFFFFF` and `#F4F7FA`, subtle `#DFE8F0` gridlines.

---

## 5. Dynamic Card Sizing, Spacing & Page Density Rules

1. **Dynamic height, never rigid**: Size every card to fit its real rendered
   text and equations—never hard-code fixed card heights across slides.
2. **Bottom safety padding**:
   - Standard text card: `0.15–0.25 in` clear space between last baseline and
     card bottom border.
   - Heavy-formula card (summations, integrals, stacked fractions, matrices):
     `0.22–0.28 in` bottom safety space (WPS baseline).
   - Minimum automated QA pass threshold: `>= 0.14 in`.
3. **Inter-element gaps**: Keep `>= 0.14 in` between stacked cards/tables, and
   `>= 0.16 in` below any card containing display large operators/matrices so
   subscripts are never clipped by the next block.
4. **No empty stretching & fullness floor**: Never stretch a sparse card down to
   `y = 7.00 in` to fake balance. If effective content covers `< 60%` of the
   body window, merge with an adjacent slide or enrich with a textbook example
   or conceptual diagram.
5. **Restrained finish**: Rounded corners with subtle radius; avoid drop shadows,
   heavy outlines, gradient fills, and decorative clutter.

---

## 6. Default Typography Mapping (Overridable)

| Script / Element | Default Font | Color |
| :--- | :--- | :--- |
| Chinese / CJK body & headings | `楷体` (Kaiti) | `#000000` (footer `#5D6D7E`) |
| Plain Latin letters, digits, short ASCII tokens | `Times New Roman` | `#000000` |
| Native OMML equations | `Cambria Math` | `#000000` |

> If targeting English-only or modern sans-serif decks, override these three
> font slots consistently in the project spec and in `slide_qa.py audit --config`.
