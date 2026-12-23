---
name: szu-thesis-writing
description: >-
  End-to-end workflow for drafting, formatting, auditing, and visually verifying
  Shenzhen University (深圳大学) graduate theses (硕士/博士学位论文, .docx) and
  matching defense presentations (学位论文答辩 PPT, .pptx) using data-driven OOXML
  pipelines with native OMML math, GB/T 7714-2015 sequential citations, hybrid
  native-vector + transparent-icon diagrams, structured native PowerPoint Float-In
  (上浮) animations, automated Word/PowerPoint COM verification, and PDF-to-PNG
  visual QA. Use when writing, revising, or formatting a SZU degree thesis or
  creating/refining a graduate thesis defense PPT from opening reports, papers,
  patents, datasets, and university templates.
---

# SZU Graduate Thesis & Defense PPT Pipeline (`szu-thesis-writing`)

A deterministic, data-driven OOXML workflow for producing both publication-grade **Shenzhen University (深圳大学) graduate theses (`.docx`)** and minimalist, presentation-ready **defense slide decks (`.pptx`)** — keeping narrative, figures, real-data evidence, and mathematical notation 100% synchronized across both deliverables.

---

## Core Principles

1. **Template-First & In-Place Delivery**:
   - **Never modify** the user's original blank SZU `.docx` template or opening-report `.pptx` template.
   - **Bundled Fallback Templates**: Prefer templates provided by the user's workspace/college. If the user does not supply a template, fall back to the bundled sanitized templates in `assets/templates/`:
     - Thesis `.docx`: [szu-thesis-template.docx](./assets/templates/szu-thesis-template.docx) (official SZU blank thesis template with styles, headers/footers, and section breaks)
     - Defense `.pptx`: [szu-defense-template.pptx](./assets/templates/szu-defense-template.pptx) (5-slide SZU minimalist defense starter deck: aligned cover, agenda, method/PMS architecture slide, metric-first experiment table slide, ending slide, all with native Float-In animations)
   - Maintain one working thesis (`深圳大学研究生学位论文-<姓名>-撰写版.docx`) and one defense deck (`硕士/博士学位论文答辩-<姓名>.pptx`), always overwriting **in-place** on revisions (zero `v2`/`v3` clutter in workspace).
   - If Word/PowerPoint/WPS locks a target file, stage output in scratch and ask the user to close the file before syncing.
2. **Strict Factual, Data & Bibliographic Fidelity**:
   - Ground every method, metric, dataset split, case-study timestamp, and contribution strictly in the user's source materials (开题报告, papers, patents, real data directories, code).
   - Never fabricate citations, experimental numbers, or out-of-range case-study examples.
3. **Real-World Problem Framing & Progressive Narrative**:
   - Anchor research challenges in observable **real-world scenarios** rather than abstract method-centric jargon.
   - Clearly articulate the progressive relationship across chapters/papers before authoring either the thesis or the slides.
4. **Thesis ≠ PPT (Distillation, Not Copy-Paste)**:
   - The thesis demands full rigor (complete derivations, symbol table, complexity proofs, full ablations).
   - The defense PPT targets a **10–15 minute oral presentation (15–18 slides)**: distill key insights, open core method chapters with *"What problem? What method? How solved?"*, and cut thesis-only derivations/complexity tables.
5. **Zero Raw LaTeX & Synchronized Visual Assets**:
   - `.docx`: Every display equation, inline variable, and symbol-table entry MUST be native Word OMML (`Cambria Math`).
   - `.pptx`: Inline symbols use `Cambria Math` + native OOXML sub/sup; display equations use high-DPI **pure-black transparent PNGs**.
   - Shared conceptual diagrams (e.g., overall framework, hypergraph/pipeline diagrams) are built cleanly and **bidirectionally synced** (embedding the *complete* high-res figure into `.docx`).
6. **Deterministic Clean-Build Pipeline**:
   - Always rebuild from a fresh unzip of the untouched template (`.docx` or `.pptx`) so styles, relationships, and XML anchors never drift.

---

## Part A: Graduate Thesis (`.docx`) 6-Stage Workflow

### Stage A1: Source Ingestion & Structural Alignment
1. Read 2–3 exemplary SZU theses from the user's college/major to match chapter structure, abstract format, numbering (`图 1-1`, `表 2-1`, `（2-1）`), and back-matter sections (致谢, 攻读硕士学位期间研究成果, AI工具使用声明).
2. Read the user's opening report, papers, patents, and real dataset directories.
3. Map each paper/patent to a core chapter (typically Ch.3–Ch.5) with a clear progressive narrative and unified global symbol table.

### Stage A2: Template Inspection & Clean Extraction
1. Unzip the official SZU `.docx` template into scratch `docx_unzipped/` via .NET `ZipFile::ExtractToDirectory`.
2. Record exact style IDs, `<w:sectPr>` section breaks, and `headerReference` mappings. See [OOXML & OMML Guide](./references/ooxml-and-omml.md).

### Stage A3: Modular Content Authoring & Native OMML Math
1. Author content in modular JSON files (`front_matter.json`, `ch1_ch2.json`, `ch3_ch4.json`, `ch5_ch6.json`, `back_matter.json`).
2. Emit all equations and inline math via [omml_helpers.js](./scripts/omml_helpers.js):
   - Center column 1 of `主要符号表` and render every symbol as OMML; avoid cross-chapter symbol overloading.
   - Keep multi-letter subscripts intact inside `<m:sub>` (`T_{tweet}`); render Big-O `O(...)` cleanly in OMML.
   - Keep prompt/quote boxes clean (no redundant `P1`, `Fallback Sentence:`, or unwanted translations).
   - Bold table captions, header rows, and the proposed method's row label + results.

### Stage A4: Figures & Academic Diagrams
1. Extract paper figures via high-DPI [render_pdf_pages.ps1](./scripts/render_pdf_pages.ps1) + tight crop.
2. Build conceptual diagrams either programmatically (PowerShell GDI+ ≥2200px) or via the **hybrid native-vector + transparent-icon** approach in PPTX exported at high DPI, then embed the **complete** diagram into `word/media/`. See [Visual & QA Checklist](./references/visual-and-qa-checklist.md).

### Stage A5: GB/T 7714-2015 Citation Audit & Sequential Reordering
1. Follow [GB/T 7714-2015 Citation Guide](./references/citations-gbt7714.md): strict first-appearance sequential numbering (`1..N`), superscript in-text citations (`[1]`, `[5,6]`, `[4-7]`), verified metadata, zero orphan/hallucinated entries.
2. Audit `word/document.xml`:
   ```powershell
   node "<skill_dir>\scripts\audit_docx_cites.js" "<scratch>\docx_unzipped\word\document.xml"
   ```

### Stage A6: Pack, Update Word TOC, Export PDF & Visual QA
1. **Pack `.docx`** (sandboxed):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\pack_docx.ps1" -UnzipDir "<scratch>\docx_unzipped" -OutDocx "<output_docx>"
   ```
2. **Update TOC / Fields & Export PDF via Word COM** (outside sandbox on Windows):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\update_toc_and_export.ps1" -DocxPath "<output_docx>" -PdfPath "<scratch>\verify_thesis.pdf"
   ```
3. **Render Key Pages to PNG** (sandboxed) and inspect with `read_file`:
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\render_pdf_pages.ps1" -PdfPath "<scratch>\verify_thesis.pdf" -OutDir "<scratch>\verify_pages" -PagesCsv "1,2,3,4,5,6,7" -Width 1400
   ```

---

## Part B: Defense Presentation (`.pptx`) 6-Stage Workflow

See [Defense PPTX Guide](./references/defense-pptx-guide.md) for full visual rules, XML patterns, and animation templates.

### Stage B1: Narrative Distillation & Deck Architecture (15–18 Slides)
1. Extract reusable university chrome (logos, header banner, cover/ending backgrounds) from the user's opening-report `.pptx` template into a clean scratch directory (`pptx_tpl/`).
2. Distill the thesis into a 15–18 slide oral narrative:
   - Place **pipeline/methodology before dataset overview** when building data benchmarks; do not force a problem banner onto dataset slides.
   - Open each core method chapter with a crisp **What Problem / What Method / How Solved** header before showing the architecture diagram.
   - Cut thesis-only derivations, secondary equations, and full complexity tables.

### Stage B2: Anti-"AI Slop" Minimalist Academic Layout
1. Use a restrained monochrome palette anchored on the university's primary color (e.g., SZU Deep Navy `#083C88` + neutrals) on a clean white canvas.
2. Enforce strict layout discipline:
   - Uniform top banner title font & size across **all** content slides (e.g., `微软雅黑 Bold 20pt`).
   - Minimal footer: bottom-right page number (`N / Total`) only (no bottom rule, no left footer text).
   - Zero decorative takeaway strips; zero muted subtitle lines under card/section titles (except Agenda items ending in `，对应学位论文第 X 章`).
   - Cover: omit student ID, align all colons, verify exact advisor name(s).

### Stage B3: Equations, Metric-First Tables & Hybrid Vector Diagrams
1. **Math**: `Cambria Math` + native sub/sup for inline variables; high-DPI **pure-black transparent PNGs** for display equations.
2. **Tables**: Group columns by **Metric first** (e.g., `RMSE` | `MAE` via `gridSpan`), then by English dataset names; bold and lightly highlight the proposed method's row.
3. **Hybrid Diagrams**: Combine clean transparent-background icon PNGs with native editable OOXML shapes (rounded rects, translucent ellipse hyperedges, arrows, `MiniMatrix` tables). Whenever a shared diagram is updated, sync the complete rendered figure back into the thesis `.docx`.

### Stage B4: Native OOXML Structured "Float In (上浮)" Animations
1. Wrap each slide's logical visual groups using [pptx_anim_helper.js](./scripts/pptx_anim_helper.js) (`presetID="42"`, PowerPoint native `msoAnimEffectAscend` / 上浮):
   - Keep header banner, logos, and page number static.
   - Start each slide with its first content group on `auto` (`delay="0"`) so slides never open blank.
   - Trigger subsequent logical groups via `click` (`clickEffect` + sibling `withEffect`) matching the oral delivery sequence.

### Stage B5: Pack, COM Animation Verification & PDF Export
1. **Pack `.pptx`** (sandboxed):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\pack_docx.ps1" -UnzipDir "<scratch>\pptx_defense_unzipped" -OutDocx "<scratch>\latest_defense_ppt.pptx"
   ```
2. **Verify Native Animations & Integrity via PowerPoint COM** (outside sandbox on Windows):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\verify_pptx_anim.ps1" -PptxPath "<scratch>\latest_defense_ppt.pptx"
   ```
   Confirm `OPEN_OK SLIDES=N` and `effectTypes=[39:...]` across all slides.
3. **Export PDF via PowerPoint COM** (outside sandbox on Windows):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\export_pptx_pdf.ps1" -PptxPath "<scratch>\latest_defense_ppt.pptx" -PdfPath "<scratch>\latest_defense_ppt.pdf"
   ```

### Stage B6: Slide-by-Slide Visual QA & In-Place Sync
1. **Render all slides to PNG** (sandboxed):
   ```powershell
   powershell -ExecutionPolicy Bypass -File "<skill_dir>\scripts\render_pdf_pages.ps1" -PdfPath "<scratch>\latest_defense_ppt.pdf" -OutDir "<scratch>\ppt_pages" -PagesCsv "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17" -Width 1400
   ```
2. Inspect rendered PNGs with `read_file` against [Visual & QA Checklist](./references/visual-and-qa-checklist.md), fix any alignment/overflow/math issues, and copy the verified `.pptx` in-place to the workspace.

---

## Windows / PowerShell Execution Tips

- **Avoid complex inline `node -e` or nested `powershell -Command` quoting** in Windows PowerShell 5.1; write `.js`/`.ps1` helper scripts in scratch and execute them directly.
- **Zero Python dependency in sandbox**: Use Node.js (`.js`) for JSON/XML/citation/OOXML generation and PowerShell (`.ps1`) with .NET `System.IO.Compression`, `System.Drawing`, WinRT `Windows.Data.Pdf`, and Office COM.
- **Minimal unsandboxed scope**: Only Office COM scripts (`update_toc_and_export.ps1`, `export_pptx_pdf.ps1`, `verify_pptx_anim.ps1`) require elevated execution; keep unzip, build, audit, pack, render, and file copy sandboxed.
