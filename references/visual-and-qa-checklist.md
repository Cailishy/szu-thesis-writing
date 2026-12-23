# Figures, Diagrams & Visual QA Checklist (Thesis + Defense PPT)

## 1. Extracting Figures from Source Papers

1. Render target paper PDF pages at high resolution (`Width = 2400`–`3000`) using [render_pdf_pages.ps1](../scripts/render_pdf_pages.ps1).
2. Crop tight around the figure using PowerShell `System.Drawing.Bitmap` (`Clone` rectangle) — remove paper captions and page headers so only the clean figure remains (Word/PPT provides its own caption).
3. Inspect the cropped PNG with `read_file` to confirm crisp text and zero clipping.

## 2. Conceptual & Architecture Diagrams (GDI+ vs. Hybrid Vector + Icon)

Choose the right drawing approach for original diagrams (e.g., research framework, hypergraph/pipeline diagrams):
- **Hybrid Native-Vector + Transparent-Icon (Preferred for Shared Thesis/PPT Diagrams)**:
  - Avoid overly text-heavy, stiff box-only diagrams and avoid pure AI-generated full diagrams (which garble Chinese text and math symbols).
  - Generate or crop clean transparent-background icon units (e.g., neural network, LLM, city/sensor icons) and compose them with native editable OOXML shapes (rounded boxes, translucent ellipse hyperedges, crisp connectors/arrows, native `MiniMatrix` tables with `Cambria Math` indices).
  - When syncing a diagram back from PPT to `.docx`, export at high DPI and crop the **complete diagram** (never a partial clip).
- **Programmatic PowerShell GDI+ (When Pure Image Is Needed)**:
  - High resolution (`≥2200px` wide), `SmoothingMode = AntiAlias`, `TextRenderingHint = ClearTypeGridFit`, `HighQualityBicubic`.
  - No duplicate title banner inside the image duplicating the Word caption below it.
  - Z-order rule: draw background panels and dashed containers **before** arrows so arrowheads are never occluded.
  - PowerShell quoting trap: never put `` `n `` inside single-quoted `'...'` strings; use double-quoted `"..."` strings and `[char]0x201C` / `[char]0x201D` for Chinese curly quotes.

## 3. Embedding Images in Word OOXML

- Convert centimeters to EMU: `1 cm = 360000 EMU`.
- Typical A4 printable width with 2.5–3.0 cm margins is ~`14.5–15.0 cm` (`5220000–5400000 EMU`). Preserve exact aspect ratio (`cy = round(cx * height / width)`).
- Give every `<wp:docPr id="..." name="..."/>` a unique integer `id` across `word/document.xml`, or Word will flag a corruption warning.
- Register every `.png`/`.jpg` in `word/_rels/document.xml.rels` and ensure `[Content_Types].xml` declares `<Default Extension="png" ContentType="image/png"/>`.

## 4. Thesis (`.docx`) Visual QA Checklist

After running `pack_docx.ps1` → `update_toc_and_export.ps1` → `render_pdf_pages.ps1`, visually inspect key pages with `read_file`:

- [ ] **Cover & Front Matter**: Metadata (name, ID, major, advisors, title) accurate; no stray blank page between 原创性声明 and 中文摘要.
- [ ] **Abstract & Keywords**: CN/EN abstracts aligned; keywords strictly reflect actual thesis methods.
- [ ] **TOC (`目录`)**: Updated via Word COM; all chapters/sections present with accurate, aligned page numbers (no "Error! Bookmark not defined").
- [ ] **Symbol Table (`主要符号表`)**: Left column centered; all symbols rendered in native OMML; no raw `$...$` or LaTeX.
- [ ] **Equations**: Centered with right-aligned `（章-号）`; balanced bracket heights; clean subscripts/superscripts; proper Big-O spacing.
- [ ] **Figures & Tables**: High-res, centered, complete diagrams (synced with PPT), no caption-figure split across pages, three-line borders intact; table captions, headers, and proposed method's row label + results bolded.
- [ ] **Citations & References**: All in-text citations superscript; strictly sequential `[1]..[N]`; bibliography formatted per GB/T 7714-2015 with zero hallucinated entries.
- [ ] **Headers & Footers**: Every chapter displays its own chapter title in the page header; page numbering resets to Arabic `1` at Chapter 1.

## 5. Defense PPT (`.pptx`) Visual & Animation QA Checklist

After running `pack_docx.ps1` → `verify_pptx_anim.ps1` → `export_pptx_pdf.ps1` → `render_pdf_pages.ps1`, inspect rendered slide PNGs with `read_file`:

- [ ] **Deck Pacing & Structure**: 15–18 slides; thesis-only derivations/complexity tables trimmed; core method chapters open with *"What problem / What method / How solved"*; pipeline precedes dataset overview.
- [ ] **Header & Footer Consistency**: Every content slide's top banner title uses the exact same font and size (e.g., `微软雅黑 Bold 20pt`); footer shows only bottom-right `N / Total` with no bottom divider line or left text.
- [ ] **Cover & Ending**: Cover has aligned colons, accurate advisor(s), no student ID; ending is clean without `· Q & A`.
- [ ] **Anti-Clutter Check**: No heavy multi-color AI boxes, no decorative takeaway bars, no muted subtitle lines under titles/cards (except Agenda items).
- [ ] **Math & Tables**: Display equations are pure black on transparent backgrounds; inline variables use `Cambria Math` with proper sub/sup; experimental tables group by Metric first then English dataset names, with proposed method bolded & highlighted.
- [ ] **Real-Data & Diagram Accuracy**: Case studies use verified in-range real dataset records; hybrid vector diagrams have crisp alignment, translucent ellipse hyperedges, and accurate matrices/arrows.
- [ ] **Native Animations**: `verify_pptx_anim.ps1` reports `OPEN_OK`, `effectTypes=[39:...]` (`msoAnimEffectAscend` / 上浮) on every slide, static chrome un-animated, leading group `auto` (`delay="0"`), and subsequent groups cleanly click-triggered.
