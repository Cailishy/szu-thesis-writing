# OOXML Structure & Native OMML Math Guide

## 1. Clean Template Build Rule

Always start every `build_thesis.js` run from a fresh unzip of the **original untouched university `.docx` template**:

```powershell
Add-Type -AssemblyName System.IO.Compression.FileSystem
if (Test-Path "$scratch\docx_unzipped") { Remove-Item -Recurse -Force "$scratch\docx_unzipped" }
[System.IO.Compression.ZipFile]::ExtractToDirectory($originalTemplate, "$scratch\docx_unzipped")
```
*(Note: Do not use `Expand-Archive` in PowerShell 5.1 — it rejects the `.docx` extension and requires `.zip`.)*

Why: Mutating an already-built `docx_unzipped/` shifts paragraph/node indices, duplicates media relationships, and breaks section anchors.

---

## 2. Section Breaks, Blank Pages & Chapter Headers

- **Preventing blank pages** (e.g., between 原创性声明 and 中文摘要):
  - Never place an extra `<w:br w:type="page"/>` right before or after a `<w:sectPr>` that already has `<w:type w:val="nextPage"/>` (or `oddPage`).
  - **TOC `fldChar` Preservation**: When stripping redundant empty paragraphs containing `<w:br w:type="page"/>` before `<w:sectPr>`, **never delete** a paragraph that contains `<w:fldChar>`, `<w:instrText>`, `<w:bookmark>`, or `<w:drawing>` (in SZU's official template, the TOC closing `<w:fldChar w:fldCharType="end"/>` lives in the empty page-break paragraph right after `目 录`). Strip only the `<w:br w:type="page"/>` tag itself so Word TOC updates cleanly (`TablesOfContents: 1`).
  - Keep `<w:sectPr>` attached to the *last real paragraph* of the preceding section rather than an empty trailing paragraph that overflows onto a new page.
- **Chapter-specific headers**:
  - Verify each chapter's `<w:sectPr>` references its own `word/headerN.xml` via `<w:headerReference w:type="default" r:id="..."/>`.
  - If adding a new chapter beyond the template's default chapter count, create a new `headerN.xml`, register it in `word/_rels/document.xml.rels` and `[Content_Types].xml`, and disable `<w:linkToPrevious/>` (do not inherit the previous chapter's header).
- **Three-line academic tables (`三线表`)**:
  - Top border of table & bottom border of table: `1.5pt` (`w:sz="12"`).
  - Bottom border of header row: `0.75pt` (`w:sz="6"`).
  - All vertical borders and inner horizontal borders: `none`.
  - Set `tblHeader` on header row so multi-page tables repeat headers cleanly, and `cantSplit` on data rows.

---

## 3. Native Word Math (OMML) Patterns

Use [omml_helpers.js](../scripts/omml_helpers.js) to emit native `<m:oMath>` / `<m:oMathPara>` XML.

### Font & Styling
- Math runs (`<m:r>`) should specify:
  ```xml
  <w:rPr>
    <w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math" w:eastAsia="宋体" w:cs="Cambria Math"/>
    <w:sz w:val="22"/><w:szCs w:val="22"/>
  </w:rPr>
  ```
- Variables use default italic (`style = 'i'`); operators, numbers, function names (`MAE`, `RMSE`, `Softmax`), and Chinese conditions (`若`, `其他`) use upright `<m:rPr><m:sty m:val="p"/></m:rPr>` (`style = 'p'`).

### Display Equations
- Wrap in `<m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>`.
- Place in a borderless 2-column (or 3-column) full-width table:
  - Left/center cell: centered equation.
  - Right cell (width ~1800–2200 dxa): right-aligned equation number, e.g. `（2-1）`.

### Common OMML Pitfalls & Fixes

| Pitfall | Symptom | Fix |
| :--- | :--- | :--- |
| `<m:d>` auto-stretching brackets around asymmetric terms | Left `[` shorter than right `]` (e.g., `X` on left, `X̂` on right) | Use explicit `op('[')` / `op(']')` or `op('(')` / `op(')')` instead of `<m:d>` when terms don't contain tall fractions/sums. |
| Raw LaTeX or Unicode math in body text | `$X_t$`, `O(T • N²)` with huge bullet gaps | Convert every inline variable/expression to `<m:oMath>...</m:oMath>` using `inlineMath(...)`; use `op('·')` or `op(' ')` inside OMML for Big-O. |
| Split multi-letter subscripts | `T_t` followed by normal `weet` | Put the entire subscript inside `<m:sub>`: `sub(r('T'), r('tweet', 'p'))`. |
| Uncentered or unrendered symbol table | Plain text `X_t` left-aligned in `主要符号表` | Center column 1 (`w:jc w:val="center"`) and render every symbol cell as `<m:oMath>`. |
| Overloaded single-letter symbols | Same letter `M` used for memory slots and mask matrix | Audit global symbol table early; assign distinct letters (e.g. italic `m` for memory slots, `M_t` for mask) and render consistently in OMML everywhere. |
| Cluttered prompt / example quote boxes | Unnecessary `P1`, `Fallback Sentence:`, or inline Chinese translations | Put explanatory context in the preceding prose; keep the boxed quote strictly to the actual prompt/sentence text. |
