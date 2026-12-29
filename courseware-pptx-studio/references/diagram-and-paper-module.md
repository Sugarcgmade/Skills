# Programmatic Diagrams & Paper / Case-Study Module (Optional Module 2)

Load this reference when generating visual schematics/charts with Python
(`matplotlib` / `Pillow`) or when adapting academic papers, theses, or real-world
applied case studies into teaching slides.

---

## 1. Visual Coverage & Pedagogical Purpose

- **Target coverage**: Include purposeful diagrams, schematics, or verified data
  plots on roughly **35%–45%** of content slides (prioritize abstract concepts,
  geometric/structural intuition, algorithmic workflows, and comparative views).
- **Pre-production approval**: In Stage 1, list every proposed new figure with
  its exact slide number, depicted content, and teaching objective before
  generating images.
- **Series palette harmony**: Use the deck's locked visual tokens (by default:
  deep navy `#1B4F72`, mist blue `#C6DEF1`, ice blue `#EDF5FB`, neutral slate
  `#5D6D7E`, plus restrained high-contrast accent colors only when distinguishing
  multiple curves or states) on a clean white `#FFFFFF` background exported at
  `300 DPI`.
- **Placement inside figure cards**: Embed diagrams inside a clean white card
  (`#FFFFFF`, thin `#D5E3EE` border) with preserved aspect ratio—never stretch
  or distort pixel aspect ratios.

---

## 2. Programmatic Drawing Quality Guardrails (`matplotlib` / `Pillow`)

### Multi-Subplot Title & Boundary Discipline
When plotting multi-panel figures (`1×2`, `2×2`, etc.):
- Tighten each subplot's data bounds (`xlim`, `ylim`) so the geometry fills its
  axes cleanly without huge dead white bands.
- Tune `hspace` / `wspace` and title `pad` so every subplot title sits **tightly
  above its own plot** while keeping a clear visual gap from the subplot above
  it. Never allow a subplot title to float away from its own figure or crowd the
  previous panel's x-axis ticks.

### Flowchart & Architecture Diagram Anti-Occlusion
When drawing block diagrams, pipelines, or system architectures via code:
- Leave generous horizontal and vertical whitespace between boxes so connecting
  arrows have clear straight segments.
- Place arrow annotations centered directly above/beside the arrow midpoint or
  inside a compact opaque white label pill (`bbox=dict(facecolor='white', ...)`).
  Never allow label text to collide with or get clipped by adjacent box borders.

### Typography & Legibility inside Figures
- Use crisp sans/serif fonts compatible with local CJK rendering (configure
  `matplotlib` font fallback explicitly so CJK labels never render as tofu
  boxes `□□`).
- Keep rendered figure text large enough to read effortlessly when scaled onto
  the slide (avoid microscopic tick labels or overlapping legends).
- Verify every generated figure PNG visually before inserting it into the deck.

---

## 3. Applied Case-Study & Academic Paper Adaptation Protocol

Activate this protocol automatically whenever a lecture focuses on an applied
case study or relies on journal papers / graduate theses as primary sources:

1. **Teaching Storyline Transformation (Not a Thesis Defense Deck)**:
   - Strip non-teaching paper sections (exhaustive literature reviews, hardware
     purchasing/BOM details, funding/acknowledgments).
   - Organize along the course outline spine using a clean pedagogical arc:
     `Domain Problem Overview -> Core Model / Formulation -> Solution / Algorithm Workflow -> Simulation & Experimental Validation`.
2. **Real Image Extraction vs. Programmatic Redrawing**:
   - **High-res PDF crop (preserve authenticity)**: Physical prototypes,
     experimental test rigs, microscopy/imaging captures, and raw measured
     traces that cannot be faithfully reconstructed in code should be cropped at
     high resolution (`>= 300 DPI` via PyMuPDF) from the source PDF, placed in a
     white-bordered figure card, and attributed cleanly (source author/year &
     original figure number).
   - **Programmatic vector redraw (enforce consistency)**: Coordinate diagrams,
     conceptual schematics, block workflows, and reproducible analytical/data
     curves should be redrawn cleanly in Python using the deck's locked palette.
3. **Strict Data Provenance**:
   - Every parameter, accuracy metric, table entry, and experimental comparison
     must come **100% from real source measurements** with clear provenance in
     Speaker Notes. Never invent synthetic validation numbers.
4. **Flexible Container Adaptation**:
   - Lift any rule that restricts applied examples to the final 1–2 slides.
   - Do not force applied engineering or experimental steps into Definition /
     Theorem / Corollary boxes. Use Definition containers only for core formal
     models and Example containers for worked calculations; render workflow
     steps, experimental setups, and comparative results with neutral cards
     (`#F4F7FA`), white figure cards, and styled tables.
   - Keep the **page skeleton** (canvas `#FFFFFF`, header bar & `y=0.92 in` line,
     body `y=1.08–7.00 in`, footer `y=7.16 in`), **typography**, **OMML**, and
     **Speaker Notes** rules 100% locked with the rest of the series.
