# Defense Presentation (PPTX) Design, OOXML & Animation Guide

A companion guide for transforming a completed SZU graduate thesis (and an optional opening-report `.pptx` template) into a crisp, presentation-ready defense deck (`硕士/博士学位论文答辩-<姓名>.pptx`).

---

## 1. Thesis vs. Defense PPT: Core Distillation Principles

A defense deck is **not** a condensed copy of the thesis — it is a visual anchor for a 10–15 minute oral defense:

1. **Target Length (15–18 slides)**:
   - Cover (1) + Agenda/Contents (1)
   - Background & Motivation (1) + Real-World Challenges (1) + Overall Framework (1)
   - Theoretical Foundation (1, if needed for core formalism)
   - Data / Benchmark Construction (2: Pipeline first → Datasets/Stats second)
   - Core Method Chapter 1 (2: Overview/Design + Key Experimental Results)
   - Core Method Chapter 2 (4–5: Overview + Core Modules/Formulations + Main Results + Case Study/Interpretability)
   - Conclusion, Future Work & Achievements (1) + Thank-You Ending (1)
2. **Real-World Problem Framing**:
   - Frame core challenges around **observable real-world pain points** (e.g., data scarcity, noisy signals, cross-regional cascading effects), never abstract method-centric jargon.
   - Establish a clear **progressive narrative** across chapters (e.g., Ch.3 solves data/semantic foundation → Ch.4 solves structural representation under normal/moderate shift → Ch.5 solves extreme-event adaptation and multi-modal fusion).
3. **Chapter Entry Rule ("What Problem? What Method? How Solved?")**:
   - Never open a core method chapter with a naked architecture diagram.
   - Start each method chapter with a crisp top summary strip answering **01 解决什么问题 / 02 提出什么方法 / 03 具体怎么解决** (keep compact; omit redundant points if a module is already covered in the figure).
   - Exception: Data/dataset overview slides do **not** need a forced problem banner.
4. **Cut Thesis-Only Details**:
   - Omit intermediate algebraic derivations, secondary loss formulas (unless central to the contribution), full complexity-analysis tables, and parameter-sharing proofs from slides — keep them in the thesis and backup Q&A knowledge.
5. **Ground Every Example in Real Data**:
   - Never fabricate sample records, timestamps, or dataset statistics. Verify exact date ranges, folder meanings, and values directly from the user's real data directory before putting any case study on a slide.

---

## 2. Anti-"AI Slop" Academic Visual System

Avoid the typical AI-generated deck look (heavy pastel boxes, multi-color badges, decorative takeaway strips, and repetitive sub-captions):

- **Restrained Monochrome Palette**: Anchor on the university's official primary color (e.g., SZU Deep Navy `#083C88`) + crisp neutral grays (`#1E293B` ink, `#475569` sub, `#CBD5E1` hairlines, `#F8FAFC`/`#F1F5FB` subtle tints) on a clean white canvas.
- **Reuse Official Template Chrome**: Unzip the user's opening-report `.pptx` (or fall back to the bundled starter template [szu-defense-template.pptx](../assets/templates/szu-defense-template.pptx)) to extract the official SZU logo (`image2.png`), header wave banner (`image3.jpeg`), and clean slide masters. Never modify the original template.
- **Strict Header & Footer Hygiene**:
  - Every content slide's top banner title MUST share the exact same font and size (e.g., `微软雅黑 Bold 20pt`).
  - **Single-Logo Header Banner Extension**: When using a single university logo (e.g., SZU logo in the top-right), extend the top navy title banner (`<p:grpSp>`) rightward to leave a clean breathing gap (~`335,000` EMU) before the logo — never leave a wide blank gap. When widening a scaled `<p:grpSp>`, scale `<a:chExt cx="..."/>` and inner shapes by the exact same ratio so the banner title text never stretches horizontally. On cover and ending slides, horizontally center the single logo.
  - Keep the footer minimal: bottom-right page number (`N / Total`) only — no heavy bottom divider line, no repetitive left-side title/author footer text.
- **Zero Clutter**:
  - No bottom "takeaway / summary" colored bars (`递进主线`, `核心结论` strips).
  - No muted explanatory subtitle line under section/card headers (exception: Agenda slide descriptions ending in `，对应学位论文第 X 章`).
  - Cover slide: omit student ID, align all colons vertically (`答 辩 人：` / `指导教师：` / `学科专业：`), and verify advisor list strictly with the user.
  - Ending slide: clean `感谢各位专家老师批评指正！` without unnecessary `· Q & A` tags.

---

## 3. Math Equations & Experimental Tables in PPTX

### Math Equations (PowerPoint + WPS Dual Compatibility)
- **Inline symbols**: Use `Cambria Math` italic for variables (`mVar`), bold for matrices (`mMat`), upright for operators (`mSym`), and native OOXML `baseline="-25000"` / `baseline="30000"` for subscripts/superscripts. Never leave raw `$...$` or LaTeX strings.
- **Display equations**: Render high-DPI **pure-black transparent PNGs** (never blue/gray text) and embed via `addEquationImage` preserving exact aspect ratio.

### Experimental Tables
- **Metric-First Grouping**: When reporting multiple metrics across multiple datasets, group columns by **Metric first** (e.g., `RMSE` | `MAE` in the top merged header row via `gridSpan`), then by **Dataset** in the second header row (`rowSpan="2"` on the `Model` column).
- **Dataset Naming**: Prefer standard English dataset names (`Hurricane`, `Snowstorm`, `Heatwave`, etc.) inside tables for compactness and academic polish.
- **Highlighting**: Bold header rows and bold + light-tint (`#E8F0FA`) the proposed method's row.

---

## 4. Hybrid Native-Vector + Transparent-Icon Diagrams (Synced with Thesis)

For conceptual/mechanism diagrams (e.g., pairwise graph vs. weighted hypergraph, LLM pipeline, overall framework):
1. **Why Hybrid**: Pure AI-generated full diagrams suffer from garbled Chinese text, inaccurate math symbols, and uneditable layouts; pure code-drawn boxes look stiff and overly text-heavy.
2. **Best Practice**:
   - Generate or crop small, clean **transparent-background icon units** (e.g., neural network icons, document/LLM icons, city/sensor icons) as PNGs.
   - Assemble the diagram inside the slide using **native editable PowerPoint OOXML vector shapes** (rounded rectangles, translucent ellipses for hyperedges, crisp connectors/arrowheads, native `MiniMatrix` tables with `Cambria Math` indices, clean Chinese labels).
3. **Bidirectional Sync with Thesis `.docx`**:
   - Whenever a shared diagram is refined in PPT (or rendered at high DPI from PPT → PDF → PNG), crop the **complete diagram** (never a partial fragment) and update the corresponding `word/media/imageX.png` in the thesis `.docx` so thesis and defense slides stay 100% consistent.

---

## 5. Structured Native "Float In (上浮)" Animations

Use [pptx_anim_helper.js](../scripts/pptx_anim_helper.js) to emit native `<p:timing>` XML (`presetID="42" presetClass="entr"`, recognized by PowerPoint as `EffectType = 39 / msoAnimEffectAscend`).

### Grouping Rules
1. **Keep Chrome Static**: Never animate the header banner, university logos, or page number.
2. **Never Open on a Blank Slide**: Put the first logical content block in `mode = 'auto'` (`delay="0"`), so it floats in smoothly as soon as the slide appears.
3. **Click-by-Click Structural Reveal**: Group subsequent visual blocks with `mode = 'click'` matching the speaker's oral flow:
   - **Cover / Ending**: 2–3 auto-cascading groups (`clicks = 0`).
   - **Agenda**: Item `01` auto → Items `02..05` click-by-click.
   - **Multi-column Challenges / Overview**: Column 1 auto → Column 2 click → Column 3 click.
   - **Framework / Pipeline**: Stage/row by stage/row in reading order.
   - **Method Slides**: Top PMS strip auto (or step-by-step for 3-column PMS) → Left architecture figure click → Right core module 1 click → Right core module 2 click.
   - **Experiment Slides**: Key metric cards / main table auto → Supporting figure / efficiency footer click.

---

## 6. Build, Verify & Visual QA Commands

1. **Pack `.pptx`** (sandboxed — `pack_docx.ps1` works for any OOXML zip directory):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\pack_docx.ps1" -UnzipDir "<scratch>\pptx_defense_unzipped" -OutDocx "<scratch>\latest_defense_ppt.pptx"
   ```
2. **Verify Native Animations & Integrity via PowerPoint COM** (outside sandbox on Windows):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\verify_pptx_anim.ps1" -PptxPath "<scratch>\latest_defense_ppt.pptx"
   ```
   Confirm `OPEN_OK SLIDES=N` and every slide reports `effectTypes=[39:...]` with expected `clicks` counts.
3. **Export PDF via PowerPoint COM** (outside sandbox on Windows):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\export_pptx_pdf.ps1" -PptxPath "<scratch>\latest_defense_ppt.pptx" -PdfPath "<scratch>\latest_defense_ppt.pdf"
   ```
4. **Render Slides to PNG** (sandboxed):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\render_pdf_pages.ps1" -PdfPath "<scratch>\latest_defense_ppt.pdf" -OutDir "<scratch>\ppt_pages" -PagesCsv "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17" -Width 1400
   ```
5. **Visual Inspection**: Read rendered PNGs with `read_file` to check alignment, overflow, font consistency, math rendering, and diagram clarity, then copy `latest_defense_ppt.pptx` in-place to the workspace deliverable.
