# POC recommendations: xlsx/docx diff, three-way merge, write-back

Status: FINAL (2026-11-26), consistent with `docs/research/03-technical-architecture.md`, which has the sources. Library behaviour below was run on Node 22 (`xlsx` 0.20.3, `exceljs` 4.4.0, `@borgar/fx` 5.1.4, `hyperformula` 3.5.0, `@ironcalc/nodejs` 0.9.1, `node-diff3` 4.0.0, `diff` 9.0.0, `docxodus` 17.0.0). The algorithms in sections 2 and 3 were prototyped and pass on a toy 12-month model; code is in `docs/research/technical-architecture-prototype/`. Not tested: opening any output in real Excel or Word.

## 1. Libraries

| Job | Use | Licence | Gotchas |
|---|---|---|---|
| Read `.xlsx` | **ExcelJS** (what the POC has) or **SheetJS CE** from `https://cdn.sheetjs.com/xlsx-latest/xlsx-latest.tgz` (npm registry copy is stale) | MIT / Apache-2.0 | ExcelJS: shared-formula cells are `{sharedFormula:'B1'}`, use the `cell.formula` getter; fine for small files, 19 minutes on 2 million cells. SheetJS: 14 s on the same file, expands shared formulas, but **drops formula cells that have no cached value unless `sheetStubs:true`** and strips `_xlfn.` unless `xlfn:true` |
| Write the merged file | **Patch ours' zip**: JSZip or `fflate` + `@xmldom/xmldom` or `fast-xml-parser` (`preserveOrder`, `processEntities:false`) | MIT | Never write with ExcelJS (drops pivots, charts) or SheetJS CE (drops styles too). ExcelJS `spliceRows` moves cells and names but **does not rewrite formula references**. `fast-xml-parser` is fine for demo files, far too slow for large sheets |
| Formulas | **`@borgar/fx`** v5: `tokenize(f,{mergeRefs:true})`, `parseA1Ref`, `stringifyA1Ref`, `translateFormulaToR1C1(f,'D5')` | MIT | ESM only. v4 names (`translateToR1C1`) no longer exist. HyperFormula has no public tokenizer |
| Recalc, dependency graph | **HyperFormula** in the POC (`licenseKey:'gpl-v3'`); **IronCalc** for anything shipped | GPL-3.0-only / MIT-Apache | HyperFormula: `addRows`/`removeRows` rewrite references correctly; `getCellPrecedents`/`getCellDependents` work; no `INDIRECT`, `LET`, `LAMBDA`, `XMATCH`; `Table1[Col]` and `A1#` are parse errors. Show cells it cannot compute as "not recalculated", not as errors |
| Read `.docx` | Parse `word/document.xml` yourself | | `mammoth` (BSD-2) is lossy by design: preview only. `docx` (MIT) only creates files |
| Word redline file | **`docxodus`** (MIT, WASM) `compareDocuments`, `docxDiffConsolidate`, `docxDiffGetConflicts`; or `@usejunior/docx-compare` (Apache-2.0, pure TS, two-way) | | Both produced valid-looking `w:ins`/`w:del`/moves. Docxodus did a correct three-way on a test contract; first call is slow under WASM (up to 29 s) |
| Diff / merge | `diff` `diffArrays`; `node-diff3` `diff3Merge` | BSD-3 / MIT | Feed arrays of tokens or hashes |
| Grid UI | Virtualised table or Glide Data Grid (MIT) | | Handsontable is commercial |

## 2. Spreadsheet two-way diff

Model: sparse map `(row,col) → {formula?, value, styleKey}`. Compare resolved strings and resolved style objects, never shared-string or style indices.

1. **Sheets**: match by `sheetId` in `xl/workbook.xml` (survives rename), then name.
2. **Coarse signature**, for alignment only: constant → type + value; formula → its **skeleton** (tokens with every reference replaced by `REF`). A1 and R1C1 text both change for references that span an inserted line; the skeleton does not.
3. **Columns first**: signature = bag of the column's coarse signatures, plus a bag of cached values as tie-break (month columns have identical formulas). Order-preserving DP maximising `0.8·dice(sigs) + 0.2·dice(values)`; pair only if ≥ 0.5.
4. **Rows**: hash each row over matched columns; LCS (`diffArrays`) on hashes; inside each gap pair deleted with inserted rows by the same DP (≥ 50% equal non-empty cells). Guards: cap gap size; leave column pairs with similarity < 0.9 out of the row hash.
5. **Cells** on matched pairs:
   - formula vs formula: non-reference tokens equal, and each base reference **mapped through the row/column alignment** equals the new one (range start maps to the next surviving line, range end to the previous). Equal → unchanged ("auto-adjusted" if text differs). Else **formula change**.
   - constant vs constant → **input change**. Formula ↔ constant → **hard-code over formula** (always prominent).
   - same formula, cached value differs → **recalculated only**: collapsed, never an edit, never a conflict.
   - same content, different style → **format only**.
6. **Noise**: relative tolerance 1e-12; ignore value drift for `NOW TODAY RAND RANDBETWEEN RANDARRAY OFFSET INDIRECT CELL INFO`; ignore `calcChain`, `docProps`, selection, zoom.
7. **Grouping**: adjacent cells whose old and new R1C1 formulas match collapse to one item ("D5:D40").
8. Defined names: diff as name → formula with the same mapping.
9. A sorted sheet defeats order-preserving alignment: detect it and match rows by a key column.

## 3. Cell-level three-way merge (base B, ours O, theirs T)

1. Diff B→O and B→T. Base rows and columns get ids; inserted ones get fresh ids. Each side is a sequence of ids.
2. `diff3Merge` the row ids, column ids and sheet list. Both insert at one anchor: keep ours then theirs, note it; identical insertions collapse.
3. On each side rewrite every reference as (rowId, colId) endpoints. Auto-adjusted formulas then equal their base form.
4. Per cell, content only (identity form or constant, never cached value): O=T take it; O=B take T; T=B take O; else conflict. Style separately, clashes default to ours.
5. Print formulas in merged coordinates; an id that no longer exists is a dangling reference.
6. **Conflicts to detect**: C1 same cell, different content. C2 delete vs modify (row, column, sheet). C3 dangling reference. C4 range boundary (rows inserted at the edge of a range the other side sums). C5 defined name redefined, or deleted vs used. C6 sheet rename/rename, rename/delete, add/add; `date1904` or calc mode changed. C7 overlapping array, merged-cell, table or validation regions. C8 opaque part changed by both (chart, pivot, VBA). C9 format (low). Warnings, non-blocking unless noted: W1 one side's change lies in the dependency cone of the other's; W2 both feed one output; W3 new circular reference (block); W4 new error values (block).
7. **Self-check**: diff(O→merged) must equal theirs' changes and diff(T→merged) ours'. Residue means the writer lost something.

## 4. Writing the merged workbook

- Start from ours' zip; copy untouched entries byte for byte; keep `[Content_Types].xml` first.
- Rows in row order, cells in column order. A cell's `r` attribute is optional in files from some writers.
- Expand a shared-formula group (`<f t="shared" si>`) fully before editing any cell in it.
- Keep `cm`/`vm` attributes and `xl/metadata.xml` (dynamic arrays depend on them); keep `_xlfn.` prefixes.
- New strings inline: `<c t="inlineStr"><is><t xml:space="preserve">…</t></is></c>`.
- Changed formulas: write `<f>`; either write a recalculated `<v>` or omit it and set `fullCalcOnLoad="1"` on `<calcPr>`.
- Delete `xl/calcChain.xml` with its `<Override>` in `[Content_Types].xml` and its `<Relationship>` in `xl/_rels/workbook.xml.rels`.
- Theirs' style index is only valid in theirs' `styles.xml`: copy `s` only if both style parts are identical, else append the resolved `xf` to ours (shortcut: keep ours' style, flag it).
- Structural changes also shift merged cells, conditional-format and validation ranges (including `extLst` copies), hyperlinks, autofilter, names, table ranges, chart and pivot references, and formulas on other sheets. POC scope: values, formulas, merged cells, names; list the rest as "check manually".

## 5. Documents

Model: flat list of blocks (paragraphs; table-cell paragraphs with their path). Per paragraph concatenate all `w:t` (map `w:tab`, `w:br`), ignoring run boundaries, `w:proofErr`, bookmarks, `rsid*`; keep per-character format flags, style id, numbering id. With existing tracked changes, diff the all-accepted view (keep `w:ins`, drop `w:del`).

1. **Align paragraphs**: LCS over hashes of normalised text; in gaps pair by word-set Dice ≥ 0.5, order-preserving. `w14:paraId` is a hint, not an identity.
2. **Moves**: leftover deleted/inserted paragraphs with similarity ≥ 0.8 and at least 3 words.
3. **Word diff** in modified pairs: `Intl.Segmenter` word tokens (spaces and punctuation are tokens); `diffArrays`; merge away equal runs under about 3 characters between two changes. Show replacements as before → after.
4. **Format**: on equal text compare flags and paragraph style; a quieter category.
5. **Three-way**: `diff3Merge` on paragraph ids (delete vs modify = conflict; double insert = keep both, flag order). For a paragraph changed on both sides, `diff3Merge` on word tokens: overlap = conflict, and it must block acceptance (stacking both variants gave "150% of 200% of the Fees" in testing); clean merges within one sentence are listed as "auto-merged, please read".
6. **Output**: reuse original XML for untouched paragraphs. Redline: `<w:ins w:id w:author w:date><w:r>…</w:r></w:ins>`, `<w:del …><w:r><w:delText xml:space="preserve">…</w:delText></w:r></w:del>`; a wholly inserted or deleted paragraph also needs `<w:pPr><w:rPr><w:ins …/></w:rPr></w:pPr>`; `w:id` unique. Emit moves as delete + insert unless using an engine: an unpaired move marker makes the file invalid. Test: accept-all gives theirs, reject-all gives the original.

## 6. Pitfalls not covered above

1. Stored formula text is English, comma-separated, no `=`, with `_xlfn.` prefixes; `F2#` is stored as `_xlfn.ANCHORARRAY(F2)`.
2. Dates are numbers plus a format; check `date1904`.
3. Used ranges padded with styled empty rows: iterate cells, not the bounding box.
4. docx: field codes (`w:instrText`) are not visible text; list numbers are computed, not stored.
5. docx paragraphs taken from theirs carry ids into other parts (`r:id`, footnotes, comments, `numId`, styles): remap or flag.
6. Password-protected files are OLE containers, not zips; reject them, and `.xls`/`.xlsb`, early. Cap zip entry count and uncompressed size; parse XML with DTDs off.
