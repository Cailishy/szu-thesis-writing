# GB/T 7714-2015 Citations & Bibliography Guide

## 1. Sequential Coding Rules (`顺序编码制`)

Shenzhen University (and most Chinese universities) follows **GB/T 7714-2015 顺序编码制**:
1. **Strict First-Appearance Order**: References are numbered `[1], [2], ..., [N]` strictly in the order they **first appear** in the body text.
2. **In-Text Superscript Format**:
   - Single citation: `[1]`
   - Two consecutive citations: `[5,6]` (comma-separated, no hyphen)
   - Three or more consecutive citations: `[4-7]` (hyphenated range)
   - Non-consecutive: `[2,5,8-10]`
   - Every citation run in `word/document.xml` MUST carry `<w:vertAlign w:val="superscript"/>`.
   - When citing as a grammatical subject ("文献[9]提出..." or "DyHSL[9]提出..."), prefer naming the method/author + superscript (`DyHSL[9]`) rather than bare `文献[9]` unless required by context.
3. **Bibliography Entry Format**:
   - Number prefix matches list index: `[1] ...`
   - Document type identifier required: `[J]` (journal), `[C]` (conference proceedings), `[M]` (monograph), `[D]` (thesis/dissertation), `[R]` (report), `[P]` (patent), `[EB/OL]` (online/arXiv, must include access date `[YYYY-MM-DD]` and URL).
   - Authors: Uppercase surname + initials (`JIANG J, WEI Y, FENG Y, et al.`), at most 3 authors before `et al.` / `等`.
   - Title: Sentence case; use `: ` instead of em-dash `—` for subtitles.
   - End every entry with a period `.`.

---

## 2. Anti-Hallucination & Fact-Checking Protocol

Before finalizing the reference list:
1. **Verify every entry** against source papers' bibliographies or web search (authors, exact title, venue, year, volume/issue/pages). Never guess or extrapolate bibliographic metadata from memory.
2. **Merge all source paper citations**: Ensure key baselines, datasets, and foundational works from *all* user papers are included and accurately attributed.
3. **Zero orphan / dangling refs**: Every `[1]..[N]` in `back_matter.json` must be cited at least once in text, and no in-text citation may exceed `N`.

---

## 3. Automated Citation Audit & Reordering

### Step A: JSON-Level Audit & Auto-Reorder
When editing chapters causes citation order to drift:
1. Walk all content JSONs in exact document order (abstract/body chapters, excluding `back_matter.references`).
2. Extract all `[...]` citation groups (explicitly ignoring mathematical intervals like `[0, 1]`).
3. Assign new sequential IDs `1..N` by first appearance (`oldToNew` map).
4. Rewrite every in-text `[...]` group by mapping, sorting, deduplicating, and compressing ranges (`2 consecutive -> a,b`, `3+ consecutive -> a-b`).
5. Reorder `back_matter.json`'s `references` array using `oldToNew` and renumber each `[k]` prefix.

### Step B: XML-Level Audit (`audit_docx_cites.js`)
After running `build_thesis.js`, verify the generated `word/document.xml`:

```powershell
node "<skill_dir>\scripts\audit_docx_cites.js" "<scratch>\docx_unzipped\word\document.xml"
```

Pass criteria:
- `Valid superscript citation runs` matches expected total in-text citation count.
- `Non-superscript non-bibliography [digit] runs: 0` (aside from mathematical intervals like `[0, 1]`).
- `Other superscript runs` contains only legitimate non-citation superscripts (e.g., `m²`, `10⁻³`).
