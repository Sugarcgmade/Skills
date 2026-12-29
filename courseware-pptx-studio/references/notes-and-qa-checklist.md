# Speaker Notes Protocol & 11-Point Final QA Checklist

Load this reference during Stage 3 (when authoring Speaker Notes) and Stage 4
(final verification before delivery).

---

## 1. Fixed 4-Section Speaker Notes Protocol

Every content slide must carry structured Speaker Notes following this exact
section order, with a **blank line between every section header and every bullet
item** so an instructor can scan notes effortlessly during live teaching:

```text
【此页简注】

- （承接原本容易挤占正文底部的简短补充、易错提醒或一句话点睛）

【口头讲授要点】

- （通俗直观的口头阐释、启发式类比、课堂提问或节奏提示）

- （本页到下一页的口头衔接过渡语）

【内容溯源】

- 教材原文：……（标明核心定义/定理/例题来源章节或编号）

- 原版PPT/参考课件改进：……（如有结构重组、符号统一或笔误勘误，说明原貌与改法）

- AI自行补充：……（凡教材外的总结对照表、直观解读、类比或新增示意图，必须明示，便于授课人审校取舍）

【配图说明】

- 特例与设定：本图选取的具体特例/参数范围是什么。

- 图元解读：横纵坐标轴、各颜色曲线、虚实线、阴影区、箭头或标注分别代表什么含义。

- 一句话讲清：授课人可直接照读的一句话核心结论（确保未预先接触该图也能零门槛读懂）。
```

### Mandatory Notes Rules
- **`【此页简注】` is always Section 1** on every content slide (replaces
  slide-bottom `注：……` lines so vertical body space stays clean).
- **`【配图说明】` is mandatory on every slide containing a diagram, chart, or
  schematic** (omit on text-only slides).
- **Zero dense walls of text**: Always separate headers and bullet items with
  blank lines.
- **Honest provenance**: Never disguise AI-added analogies, summary tables, or
  errata fixes as textbook originals.

---

## 2. 11-Point Final QA Checklist (Stage 4)

Run automated checks (`slide_qa.py audit`, `render`, `scan`, `contact-sheet`)
and confirm all 11 items before declaring the deck complete:

1. **Content accuracy & logical continuity**: No factual/mathematical errors,
   missing prerequisites, or broken transitions; all source conflicts/errata are
   accounted for.
2. **Zero overflow, overlap, or misalignment**: All body shapes stay strictly
   within `x ∈ [0.58, 12.75] in` and `y ∈ [1.08, 7.00] in`; no text clipping or
   element collision.
3. **Formula & figure clarity**: Zero broken/image equations, zero blurry
   graphics, zero overlapping chart labels or tofu font boxes (`□□`).
4. **Design consistency**: Locked canvas `#FFFFFF`, top bar (`y = 0.00 in`),
   header divider (`y = 0.92 in`), and footer (`y = 7.16 in`) match across every
   slide with zero drift.
5. **Real presentation quality**: Clear visual hierarchy, clean alignment, and
   classroom readability from the back row.
6. **Semantic container integrity**: Core containers (e.g., Definition / Theorem
   / Corollary / Example) are 100% mapped to their intended roles with zero
   cross-mixing.
7. **Formula & symbol micro-typography**: Zero mid-formula line wraps, zero
   undersized large operators (`∑`, `∫`) squeezed inline, zero oversized
   operators inside matrices/tables (`<m:grow m:val="0"/>`), and zero abnormal
   trailing gaps after `°`, `×`, or Greek symbols.
8. **Diagram polish**: Multi-subplot titles hug their own panels without
   crowding neighboring axes; flowchart arrows and labels have zero occlusion.
9. **Slide cleanliness & Notes compliance**: Zero slide-bottom `注：……` lines;
   every content slide opens Notes with `【此页简注】`, has blank lines between
   items, explicit `【内容溯源】`, and zero-barrier `【配图说明】` on every
   figure slide.
10. **Dual-engine render & pixel-level bottom-edge verification**:
    - Export PNGs via both PowerPoint and WPS (or clearly report any missing
      engine).
    - Run `slide_qa.py scan` to verify card bottom bands `[y_bot - 6px, y_bot + 14px]`
      have **0 dark-pixel (`gray < 150`) collisions** and card bottom padding is
      `>= 0.14 in` (with `>= 0.22 in` recommended for heavy-formula cards).
    - Review contact sheets at **max `2×2` (4 slides per image)**; open every
      flagged slide at full single-slide resolution until collisions = `0`.
11. **Fullness & academic register**: Zero empty boxes stretched to the bottom
    margin, zero pages under `60%` density left unmerged/unenriched, zero
    exclamation marks or colloquial/marketing summary cards, and diagram
    coverage near the target (~35%–45% when enabled).

---

## 3. Overflow Remediation Priority

When `slide_qa.py scan` or visual review flags a tight/colliding card, fix in
this strict order—**never** crush font sizes or squeeze line spacing below
`1.08x`:

1. **Rebalance vertical space on the same slide**: Give extra height to the
   tight card by borrowing surplus whitespace from a roomier sibling card inside
   `y ∈ [1.08, 7.00] in`.
2. **Switch stacked layout to 2-column layout**: Place a compact concept/formula
   card beside a diagram or worked example instead of stacking vertically.
3. **Split naturally into two balanced slides**: Divide at a clean pedagogical
   boundary (e.g., definition + intuition on Slide A, worked example on Slide B)
   while keeping both slides above `60%` effective density.
