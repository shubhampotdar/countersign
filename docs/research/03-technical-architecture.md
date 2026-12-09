# Technical architecture: change requests for Excel and Word files

Research report 03, dated 2026-11-26. Scope: the technical foundations for diffing, three-way merging and conflict resolution of `.xlsx` and `.docx` files, and the system around them (version store, integration surfaces, checks, security), built on Space (spacefs.com) for storage and boat (boat.dev) for compute. The builder-facing short version is `docs/research/03a-poc-recommendations.md`.

How to read the evidence: a link means the claim was read from that page during this research, by me or by a research agent working for this session. "Tested" means the code was run here; Appendix A lists every test. Appendix B lists what could not be verified. Effort estimates and design recommendations are judgement.

## Summary

1. **The gap is real.** Among the tools verified, none combines a review workflow with a content merge for workbooks. xltrail has pull-request comments and states that it "is not able to merge the content of Excel files"; xlCompare merges three ways but is a Windows desktop tool; the only open-source merge driver for workbook cells (xlgit) is a two-month-old beta. Excel's own co-authoring resolves by last-save-wins and refuses, not merges, concurrent structural edits.
2. **The core idea is identity, not address.** `B7` stops meaning the same cell the moment someone inserts a row. Align the two versions to infer which rows and columns are the same, give them ids, express every formula's references as ids, merge cell by cell with the classic three-way rule, and print addresses only at the end. A prototype of this merged "ours changed an input and a formula" with "theirs inserted a row and a column and changed an assumption" into exactly the workbook that sequential editing produces.
3. **Diff quality comes from classification.** Separate input changes, formula changes, hard-codes over formulas, references that Excel adjusted by itself, recalculated-only values, and formatting. On the test model the prototype reported 3 real cell edits and 2 structural changes; the other 82 cells that differed were correctly classified as auto-adjusted references or recalculated values, with no false formula changes.
4. **Conflicts need a taxonomy wider than "same cell".** Delete versus modify, dangling references, range boundaries, names, regions, opaque parts, and a class with no overlapping cells at all: interactions through the dependency graph, new cycles, new errors, broken check cells. The last class is where the product can exceed any diff tool.
5. **Never regenerate the file.** Every general-purpose library drops something on write. Patch the original package: copy untouched parts byte for byte, splice changed cells, delete the calculation chain. Tested end to end.
6. **No headless engine is Excel.** LibreOffice does not even recalculate xlsx on load by default and lacks `LAMBDA`; HyperFormula is GPL and lacks dynamic arrays and structured references; Microsoft's Graph calculation API needs a signed-in user; server automation of Excel is unsupported. Use IronCalc as the primary engine, calibrate it per workbook against the cached values Excel left in the input files, and read authoritative numbers back from the user's own Excel through an add-in.
7. **Documents: linearise, align, diff words, emit tracked changes.** Every working engine does this. The reviewable artefact is a normal `.docx` with multi-author tracked changes plus an explicit list of overlapping passages. The open-source Docxodus engine performed a correct base-anchored three-way merge of a test contract here and is the recommended redline writer.
8. **Store: git's data model, not git.** Immutable content-addressed snapshots and a commit graph in Postgres plus an object store, with conflicts and their resolutions as first-class records. The original bytes of every checkpoint are the record; unzipped parts and cell models are derived.
9. **Space fits as the blob store and as the working copy.** A working copy is a constant-time fork of the project drive that the user mounts and edits in Excel. Space lacks a change feed, multi-object commits, authorship on versions, path-scoped keys, a Windows mount and any public statement on encryption at rest or compliance. Those are the items to raise.
10. **boat fits as the sandbox.** A full VM per run with host-enforced network denial is the right isolation for parsing and recalculating other people's deal models. It is Linux-only (no real Excel), EU-only, and SOC 2 is "in progress".
11. **Integration order:** web app with commit-id stamping, the Space drive, then Office add-ins. The add-in has two hard limits (no save event; Excel for the web cannot return the file bytes) and one large benefit: it puts real Excel in the loop for structural merges and verified numbers.

**Recommended stack.** TypeScript service and engine for the MVP, continuing the POC: `fflate` and a streaming tokenizer for a lossless package patcher, `@borgar/fx` (MIT) for formulas, jsdiff and `node-diff3` for sequence diff and merge, IronCalc (MIT/Apache-2.0) for recalculation with LibreOffice as a second opinion, Docxodus (MIT) for Word redlines, a custom read-only grid for the diff view, Postgres for metadata, Space for blobs and working copies, boat VMs for every job that touches a file. Move the parser and alignment to Rust when real models exceed what Node handles comfortably; the benchmark in 2.4 shows that point arrives early.

**The three hardest technical risks.** (1) Writing a structurally merged workbook back without missing one of the many parts that store addresses. (2) Producing trustworthy numbers and semantic-conflict warnings without Excel in the compute layer. (3) Row and paragraph identity being inferred, not known, so that a wrong alignment yields a plausible but false diff. Section 9.1 gives mitigations for each.

## Assumptions

- People keep editing in desktop Excel and Word. The system sees saved files, never keystrokes.
- `.xlsx` and `.xlsm` first; `.xlsb` and `.xls` are converted on ingest or rejected; `.docx` second; `.pptx` later.
- Typical models are tens of megabytes; outliers are hundreds. No sourced size distribution was found.
- The Space and boat roadmaps can be influenced, so their gaps are listed as requests, not as blockers.
- Terms follow the use-case report: Project, Master, working copy, checkpoint, change request, locked version. "Merge" and "conflict" are used here as engineering terms.
- Nothing in this report is legal advice.

## Contents

1. File formats
2. Spreadsheet diff
3. Spreadsheet three-way merge
4. Document diff and merge
5. Open-source building blocks
6. Version store design
7. Integration surfaces
8. Checks and pipelines
9. Hardest problems, MVP architecture, phased plan, build versus buy
- Appendix A: what was run
- Appendix B: not verified

## 1. File formats

### 1.1 The container

`.xlsx`, `.docx` and `.pptx` are zip packages that follow the Open Packaging Conventions: a set of *parts* (mostly XML, some binary), a `[Content_Types].xml` listing each part's type, and `.rels` files that link parts by relationship id ([Open XML SDK overview](https://learn.microsoft.com/en-us/office/open-xml/about-the-open-xml-sdk)). The standards are ECMA-376 / ISO/IEC 29500 ([ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/)); Microsoft documents its extensions in [MS-XLSX] and [MS-DOCX] and its deviations in [MS-OI29500] ([MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/2c5dee00-eff2-4b22-92b6-0738acd4475e), revision 31.0 dated 2026-11-18).

Two consequences shape everything else:

- **Parts are independently addressable**, so a tool can change one part and copy the rest untouched. Microsoft makes the same point: an application "can strip all of the comments out of a word processing document without parsing any of its contents" (same overview). This is what makes lossless write-back possible.
- **Bytes are not comparable.** The same logical content serialises differently between writers and between saves. A string cell may be an index into the shared-string table or an inline string, both valid ([shared strings](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-the-shared-string-table)). A cell's style is an index into a table in `styles.xml`. Excel is widely observed to renumber both on save, though no primary source for that was found. So a byte diff is useless, hashing whole parts only works for parts Excel does not rewrite, and the unit of comparison has to be the *resolved cell*: value or normalised formula, resolved string, resolved style.

Throughout this report, a part is treated in one of three ways:

- **Semantic**: parsed into a model, diffed and merged at the level of cells, names, paragraphs.
- **Diff only**: parsed and shown, but on a double change one side wins.
- **Opaque**: carried as bytes, compared by hash, one side wins.

### 1.2 `.xlsx` and `.xlsm` (SpreadsheetML)

| Part | Holds | Stores addresses? | Treatment |
|---|---|---|---|
| `xl/workbook.xml` | Sheet list (name, `sheetId`, state), defined names, `calcPr`, `workbookPr` (`date1904`), external references, pivot caches | Yes: defined names are formulas; print areas are defined names | **Semantic**: sheet list and names. Ignore window state and `calcId` |
| `xl/worksheets/sheetN.xml` | Rows and cells; merged cells, conditional formats, validations, hyperlinks, autofilter, views, protection, extension lists | Yes, everywhere | **Semantic**, cell level. The core of the product |
| `xl/sharedStrings.xml` | Unique strings, plain or rich text | No | Never diffed as a part; resolve per cell |
| `xl/styles.xml` | Number formats, fonts, fills, borders, the `cellXfs` table a cell's `s` points into, differential formats for conditional formatting | No | Never diffed by index; resolve per cell. Merging needs a union of style tables with index remapping |
| `xl/calcChain.xml` | The order formulas were last calculated in. "It is not required" ([Microsoft](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-the-calculation-chain)) | Yes | Disposable: delete after any formula change, with its content-type override and relationship |
| `xl/metadata.xml` | Cell metadata; marks dynamic-array formulas via the cell's `cm` attribute ([MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3dd44d53-847b-402f-a8c7-41a85024caf7)) | No (indexed) | Resolve like styles. Dropping `cm` silently turns a spilling formula into a legacy array formula |
| `xl/tables/tableN.xml` | Table name, range, columns, calculated-column formulas ([tables](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-tables)) | Yes | **Semantic**: keyed by table name. Structured references (`Table1[Rev]`) depend on it |
| `xl/pivotTables/*`, `xl/pivotCache/*` | Pivot layout; a cache definition and records that copy the source data ([pivots](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-pivottables)) | Yes: location and source range | **Opaque.** After a merge the cache is stale; set refresh on load |
| `xl/charts/*`, `xl/drawings/*`, `xl/media/*` | Charts with series formulas and cached points; anchors by row and column; images | Yes (series references, anchors) | **Opaque**, but references and anchors must be shifted on structural change |
| `xl/externalLinks/*` | Links to other workbooks with cached copies of their values; formulas use `[1]Sheet!A1` ([MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ea6eca83-ef44-428c-8d91-968009edc496)) | Yes | **Diff only**: link added, removed or retargeted is a finding reviewers care about. Cached values are noise |
| `xl/connections.xml`, query tables | External data connections, possibly with connection strings | No | Diff only; flag as sensitive |
| Power Query: a `customXml` item with root `DataMashup` | A base64 stream containing a nested package whose `/Formulas/Section1.m` is the M code ([MS-QDEFF](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-qdeff/e6377721-700b-411c-9d4f-3fc02472454b)) | No | **Diff only**: decode and diff the M code as text |
| Data Model (Power Pivot) | A binary tabular model that "can also include connection strings and passwords" ([MS-XLDM](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xldm/02d7bdea-513a-4eae-bfed-f65d44b92d7a)) | No | **Opaque** |
| `xl/vbaProject.bin` (`.xlsm`) | An OLE compound file; one compressed stream of source per module ([MS-OVBA](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/575462ba-bf67-4190-9fac-c275523c75fc)) | Only as strings inside code | **Diff only**: extract module source and diff as text, as xltrail and Git XL do. Rewriting the binary is risky and breaks signatures, so one side wins |
| Comments, threaded comments, persons | Notes keyed by cell; threaded comments with authors and replies ([MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/66e1875d-c60a-48eb-bf88-41066d45fea8)) | Yes | **Semantic**: set union keyed by comment id |
| Sparklines, x14 conditional formats and validations | Live inside the sheet's `extLst`, with their own ranges | Yes. The spec expects applications to "adjust these cell references when the worksheet layout changes, even when the containing ext element is not recognized" ([MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b787c2ff-6464-494b-8475-f29a7458c58f)) | Opaque content, but references must be shifted |
| Slicers, timelines, rich data (linked data types, images in cells), form controls, printer settings, theme | | Some | **Opaque** |
| `docMetadata/LabelInfo.xml` | Sensitivity label ([MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c0599e21-b77f-475e-99e0-bd647f60bcbb)) | No | Preserve; never drop or downgrade silently |
| `docProps/*` | Author, timestamps, custom properties | No | Noise for diff. Custom properties are where the commit-id stamp goes (9.1) |

**Inside a sheet.** A cell is `<c r="B5" s="3" t="…">` with an optional formula `<f>` and an optional cached value `<v>`. Four details cause most bugs:

- **Shared formulas.** A fill-down region stores its formula once, on a master cell (`<f t="shared" si="0" ref="B1:B10">A1*2</f>`); the others carry only `<f t="shared" si="0"/>` and derive their formula from their offset to the master ([`CellFormula`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellformula)). A reader must expand them; a writer that edits one cell must first expand the whole group.
- **Array and dynamic-array formulas** are stored on an anchor cell with a `ref` range; data tables use `t="dataTable"` ([MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/b5d1f58c-b1a1-4fcd-aaa0-ee7f4e8af9de)). Treat the range as a unit.
- **Cached values.** `<v>` holds "the cached formula value based on the last time the formula was calculated" and may be omitted, in which case the reader computes it ([formulas](https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-formulas)). Cached values are Excel's own results, which makes them both the main source of diff noise and a free ground truth (3.5).
- **Stored formula text is not what the user sees.** It is English with comma separators and no leading `=`. Newer functions carry prefixes: `_xlfn.XLOOKUP`, `_xlfn._xlws.FILTER` ([MS-XLSX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf)); the spill operator `F2#` is stored as `_xlfn.ANCHORARRAY(F2)` and `LAMBDA` parameters as `_xlpm.` names ([XlsxWriter docs](https://xlsxwriter.readthedocs.io/working_with_formulas.html)). Show the clean form; write the stored form back exactly.

Rows must appear in non-decreasing order, and the `r` attribute on a cell is optional: when absent the cell is one column after the previous one ([MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325)). A parser that assumes `r` is always present mis-addresses cells from some writers.

**Other spreadsheet formats.**

- **Strict OOXML** uses different namespaces and is rarely produced ([Library of Congress](https://www.loc.gov/preservation/digital/formats/fdd/fdd000401.shtml)); Excel co-authoring does not support it either. Read it by namespace mapping, do not write it.
- **`.xlsb`** (binary records in the same container) and **`.xls`** (BIFF8 in an OLE file): convert on ingest or reject. No lossless write-back. `.xlsb` matters in practice because large models are often saved that way to shrink them.
- **Password-to-open files** are not zips at all: the whole package is one encrypted stream inside an OLE compound file ([MS-OFFCRYPTO](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-offcrypto/2995dc93-0564-468c-891a-d950464479fb)). Detect by magic bytes and refuse, or ask for the password. Sheet and workbook *protection* is different: a flag and a hash in ordinary XML that does not prevent reading.
- **Limits**: 1,048,576 rows by 16,384 columns per sheet, 8,192 characters per formula ([Excel limits](https://support.microsoft.com/en-us/office/excel-specifications-and-limits-1672b34d-7043-467e-8e27-269d656771c3)). No sourced figure for typical financial-model sizes was found; the working assumption is 1 to 50 MB with 10⁵ to 10⁶ formula cells, with outliers in the hundreds of megabytes. Sheet XML is commonly several times its zipped size (5× in the benchmark in 2.4).
### 1.3 `.docx` (WordprocessingML)

Standard: ECMA-376 / ISO/IEC 29500, with Microsoft's extensions in [MS-DOCX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/). A document is a set of *stories*, each in its own part: the main body, comments, footnotes, endnotes, headers, footers, text boxes ([structure overview](https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document)).

| Part or construct | What it holds | Diff and merge treatment |
|---|---|---|
| `word/document.xml`: `w:p` paragraphs, `w:r` runs, `w:t` text, `w:pPr` / `w:rPr` properties, `w:tbl` / `w:tr` / `w:tc` tables, `w:sectPr` sections | The body | **Semantic.** Paragraph alignment plus word-level diff over text concatenated across runs (section 4). Tables: align rows, then cells. |
| `rsid*` attributes, `w:proofErr`, bookmarks, `w:lastRenderedPageBreak` | Editing-session ids and proofing/layout artefacts | **Noise.** Strip before comparing; keep in the stored original. |
| `w14:paraId`, `w14:textId` | A per-part unique paragraph id and a text-version id | **Hint only.** No persistence guarantee across saves or editors (4.2). Comment threading depends on them. |
| Tracked changes: `w:ins`, `w:del`/`w:delText`, `w:moveFrom`/`w:moveTo`, `w:rPrChange`, `w:pPrChange`, row and cell variants | Unresolved revisions with author and date | **Input:** compare the accepted view by default. **Output:** the review artefact (4.3). |
| `word/comments.xml`, `commentsExtended.xml` (threading and "done", keyed by paragraph id), `commentsIds.xml` (durable ids), `people.xml` | Comments and their threads ([python-docx analysis](https://python-docx.readthedocs.io/en/latest/dev/analysis/features/comments.html), [commentEx](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2013.word.commentex)) | **Semantic but fiddly.** Merge as a set keyed by durable id; ids must be de-duplicated across branches and the three parts kept consistent. |
| `word/styles.xml` | Style definitions | **Semantic at style level** (a map of style id to properties). Most engines ignore it: Aspose notes that "style insertions or deletions produce no revisions" ([docs](https://docs.aspose.com/words/net/compare-documents/)). A style change can restyle the whole document without touching any paragraph, so report it. |
| `word/numbering.xml`: `w:abstractNum` definitions, `w:num` instances; paragraphs point at `numId` + `ilvl` ([reference](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.abstractnum)) | List and clause numbering | **Hard.** Three levels of indirection with document-local integer ids, so two branches that each add a list allocate the same id for different definitions. The visible label ("3.2(a)") is computed from position, so inserting one clause renumbers every later one without changing their XML. Cross-references to those numbers are cached field results. |
| Fields: `w:fldSimple`, or `w:fldChar` + `w:instrText` | TOC, cross-references, page numbers; the visible result is a cache | Compare field *results* as text, treat field *codes* as opaque tokens, and expect results to be stale until Word updates fields. |
| Footnotes, endnotes, headers, footers | Separate parts referenced by id from the body or from `w:sectPr` | **Semantic per story**, with id remapping. WmlComparer needs five dedicated passes for notes and drops headers and footers; Docxodus compares headers and footers but does not merge them ([architecture](https://github.com/JSv4/Docxodus/blob/main/docs/architecture/ir_diff_engine.md)). |
| Content controls `w:sdt`, `customXml` data | Structured fields in templates | Recurse into content; carry bindings as opaque. |
| Drawings, images, charts, embedded OLE objects, equations | Graphics and embedded files | **Opaque.** Changed or not changed, by hash; on a double change pick a side. |
| `word/settings.xml`, `docProps`, theme, fonts | Settings and metadata | Opaque; ignore in diff except compatibility and protection flags worth surfacing. |

### 1.4 `.pptx` (PresentationML), briefly

Each slide is its own part. `ppt/presentation.xml` lists slides in order in `p:sldIdLst`; a slide is a shape tree (`p:spTree`) of shapes (`p:sp`) with an id, a name, an optional placeholder type and a DrawingML text body (`a:p` → `a:r` → `a:t`). Slides inherit from layouts, which inherit from masters and a theme ([structure overview](https://learn.microsoft.com/en-us/office/open-xml/presentation/structure-of-a-presentationml-document)).

- **Tractable**: slide added, deleted or reordered (a sequence diff over the slide list); text per shape (word diff keyed by shape id or placeholder type); speaker notes; comments; a slide's layout assignment.
- **Semi-opaque**: position and size, formatting, table cells, charts (a chart part plus an embedded workbook).
- **Opaque**: images and media, SmartArt, animations, transitions.

PresentationML has no tracked-changes markup comparable to `w:ins`/`w:del`, so a slide "redline" has to be a rendered side-by-side or an annotation layer. Slide-level three-way merge (take whole slides from either side, conflict when both edited the same slide) is cheap and covers most of the value; treat anything finer as later work.
## 2. Spreadsheet diff

### 2.1 Prior art

**Academic.** The alignment problem (which rows and columns were inserted or deleted, so that the rest can be compared cell by cell) is a two-dimensional generalisation of longest common subsequence, which is NP-hard in general; published work decouples the two dimensions.

| Work | Idea | Result and limits |
|---|---|---|
| SheetDiff ([Chambers, Erwig, Luckey, VL/HCC 2010](https://ris.uni-paderborn.de/record/8038)) | Greedy: repeatedly apply the single row or column insert/delete that most reduces the number of differing cells | Can loop and mis-identify edits; erred on 52 to 96% of hard planted cases in the successor paper's evaluation |
| RowColAlign ([Harutyunyan, Borradaile, Chambers, Scaffidi, VL/HCC 2012](https://anna.harutyunyan.net/wp-content/papercite-data/papers/harutyunyan2012vlhcc.pdf)) | Two independent passes, one over rows and one over columns. Each is the classic LCS dynamic programme in which a "character" is a whole row and the match score is the 1-D LCS length of the two rows' cells, which makes the row pass tolerant of column changes and vice versa | Zero errors on the planted-model tests. O(n⁴) time and O(n²) space for an n×n sheet. No moves, and "we did not consider spreadsheets with cells containing formulas" |
| Meerkerk, "Comparing Spreadsheets" ([MSc thesis, TU Delft 2019](https://repository.tudelft.nl/record/uuid:bb91f2d8-8099-4546-8c28-59a9eb7979eb), with the company behind PerfectXL) | Hash every cell, with formulas hashed in R1C1 form so an insert does not change the hash of formulas below it; LCS over row hashes; run a RowColAlign-style 2-D alignment only inside the unmatched segments | The only published scaling fix. Notes that plain RowColAlign runs out of memory at 10,000 rows |
| Schmitz and Jannach ([VL/HCC 2016](https://web-ainf.aau.at/pub/jannach/files/Conference_VL_HCC_2016.pdf)) | Compare formulas in R1C1, where "copy-equivalent formulas share the same formula"; detect moved cells by a neighbourhood heuristic | Used for corpus analysis, not as a product |

The file format agrees with the R1C1 idea. ECMA-376 defines when two cells may share one stored formula: "Two formulas are considered to be the same when their respective representations in R1C1-reference notation, are the same" ([`CellFormula`](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.cellformula)).

One gap in all of this work: R1C1 neutralises the movement of the formula's own cell, but a row inserted *between* a formula and the cell it reads still changes the relative offset (`R[-3]C` becomes `R[-4]C`). None of the cited tools documents a fix. The algorithm in 2.2 closes that gap by mapping references through the alignment.

**Tools.**

| Tool | What it does | Alignment | Merge | Licence |
|---|---|---|---|---|
| [daff](https://github.com/paulfitz/daff) | Diff, patch and three-way merge of *tables* (CSV, JSON, SQLite). No xlsx, no formulas, strings only | Not an LCS. Columns by identical header text; rows by hash-joining on candidate keys (every subset of the five highest-cardinality columns), linking rows whose key is unique on both sides ([`CompareTable.hx`](https://github.com/paulfitz/daff/blob/master/coopy/CompareTable.hx)). Robust to reordering; needs unique keys | Cell-level; conflicts written into the cell as `((( parent ))) local /// remote` ([`Merger.hx`](https://github.com/paulfitz/daff/blob/master/coopy/Merger.hx)) | MIT |
| [Microsoft Spreadsheet Compare](https://support.microsoft.com/en-us/office/basic-tasks-in-spreadsheet-compare-f2b20af8-a6d3-4780-8011-f15b3229f5d8) (Inquire) | Side-by-side grid; entered values, calculated values, formulas, names, macros, formats. Windows only, and only in Office Professional Plus or Microsoft 365 Apps for enterprise | Undocumented. It does separate user formula edits from "SysGen" changes, "made by the system (Excel) as a byproduct of a user change" such as a row deletion ([Microsoft blog, 2013](https://learn.microsoft.com/en-us/archive/blogs/spreadsheet_controls/office-2013-spreadsheet-compare-system-generated-changes)) | None | Proprietary |
| [xltrail](https://docs.xltrail.com/) | Web app on git: diffs formulas, entered values, names, VBA, Power Query; posts a summary comment on pull requests. "Calculated values are not tracked" | Undocumented | None: "xltrail is not able to merge the content of Excel files" ([integrations page](https://www.xltrail.com/integrations)) | Commercial |
| [Git XL](https://github.com/xltrail/git-xl) | A git diff driver for VBA code in workbooks; last release 2023. No merge driver in the current code | n/a | None | MIT |
| [xlCompare](https://xlcompare.com/compare-three-excel-files.html) | Windows desktop compare with key columns and formula-structure analysis | Undisclosed | **Yes**: three-way mode and a git merge driver; conflicts resolved manually in its GUI; exit code is the conflict count ([git docs](https://xlcompare.com/git-diff-excel.html)) | Commercial |
| [xlgit](https://pypi.org/project/xlgit/) | git diff and merge driver for xlsx; patches one side's zip rather than re-saving; rows "recognised by their contents"; conflicts listed on a `_merge_conflicts` sheet | Content-based rows; inserted columns show as changed cells | **Yes**, cell by cell | Apache-2.0; v0.1.1 beta from September 2026, single author, self-reported tests only |
| [PerfectXL Compare](https://www.perfectxl.com/products/perfectxl-compare/), [Synkronizer](https://www.synkronizer.com/excel-compare-tool-features), [DiffEngineX](https://www.florencesoft.com/) | Desktop compare tools with insert-aware modes | Undisclosed | Two-way update at most | Commercial |
| [ExcelCompare](https://github.com/na-ka-na/ExcelCompare), [git-xlsx-textconv](https://github.com/tokuhirom/git-xlsx-textconv), [sheets-diff](https://docs.rs/crate/sheets-diff/latest) | Open-source cell dumps and diffs | Positional, or undocumented | None | MIT / MIT / Apache-2.0 |

**What this means.** Among everything verified, nothing combines a review workflow with content merge. xltrail has the pull-request comment and explicitly cannot merge. xlCompare can merge but is a Windows GUI tool. xlgit is the first open-source merge driver for workbook cells and is two months old. Several adjacent products (Equals, Rows, Quadratic, Coda, Macabacus, Datarails, Vena, Arixcel) were not researched here; the market-landscape report covers that ground.
### 2.2 Recommended diff algorithm

The algorithm below was prototyped during this research (about 120 lines of JavaScript on `@borgar/fx` and jsdiff; code in `docs/research/technical-architecture-prototype/`). On a 12-month toy P&L with a row inserted, a column inserted, two inputs changed, one formula changed and a growth assumption changed, it reported exactly: 1 inserted row, 1 inserted column, 2 input changes, 1 formula change, 9 auto-adjusted formulas and 73 recalculated-only cells, with no false formula changes.

**Step 0: a resolved cell model.** Per sheet, a sparse map from (row, column) to `{formula?, value, styleKey}`. Resolve shared strings to text, expand shared formulas to each cell, and resolve the style index to a hash of the actual font, fill, border, number format and alignment. Indices are not comparable across saves (1.1).

**Step 1: match sheets** by `sheetId`, then by name, then by content similarity; emit add, delete, rename and reorder.

**Step 2: coarse signatures for alignment.** A constant's signature is its type and value. A formula's signature is its *skeleton*: the token stream with every reference replaced by a placeholder. Neither A1 nor R1C1 text is safe here, because both change for any reference that spans an inserted row or column; the skeleton does not.

**Step 3: align columns first.** Sheets have few columns, so a quadratic alignment is cheap. Each column's signature is the bag of its cell signatures, which is insensitive to inserted rows. Use an order-preserving dynamic programme that maximises total similarity and only pairs columns above a threshold. One finding from the prototype matters for financial models: the month columns of a model contain identical formulas by design, so formula signatures alone cannot tell which column was inserted. Mixing in a bag of cached values as a tie-break (weights 0.8 and 0.2 worked) resolves it.

**Step 4: align rows.** Hash each row over the matched columns only, run an LCS over the hash arrays (Myers; linear in practice for near-identical inputs), then inside each gap pair deleted with inserted rows by similarity. Pairs are modified rows; the rest are insertions and deletions. Two guards keep this from going quadratic on large sheets: leave columns whose own similarity is below about 0.9 out of the row hash (a column where every value changed would otherwise unmatch every row), and cap the size of the gap that gets pairwise treatment.

**Step 5: compare cells on matched (row, column) pairs.**

| Old → new | Test | Category |
|---|---|---|
| formula → formula | Tokenise both; non-reference tokens equal; every old reference, **mapped through the row and column alignment**, equals the new reference (a range start maps to the next surviving line, a range end to the previous) | Equal: unchanged, or "auto-adjusted" when the text differs. Otherwise **formula change** |
| constant → constant | Values differ beyond tolerance | **Input change** |
| formula → constant | | **Hard-coded over a formula** (always prominent) |
| constant → formula | | Formula added over an input |
| same formula, cached value differs | | **Recalculated only**: collapsed, never an edit, never a conflict |
| same content, style differs | | **Format only** |

The mapping test is what makes the diff quiet. When a user inserts a row, Excel rewrites every formula that points below it. Comparing through the alignment recognises all of those as untouched, including `SUM(B4:M4)` becoming `SUM(B4:N4)` when a column is inserted inside the range.

**Step 6: group for display.** Here R1C1 is the right tool. A column of fill-down formulas is one R1C1 string, so adjacent changed cells whose old and new R1C1 forms match collapse into one item ("formula changed in D5:D40"). `@borgar/fx` 5.1 provides `translateFormulaToR1C1` (tested).

**Step 7: defined names, tables, validations, conditional formats.** Diff names as a map from name to formula, applying the same reference mapping. Diff the others as sets of (range, rule) pairs after mapping their ranges.

### 2.3 Noise suppression

| Noise | Rule |
|---|---|
| Cached values of formulas | Never an edit. Shown as downstream impact, collapsed by default, with named outputs promoted to a summary table |
| Floating-point jitter between Excel builds or engines | Relative tolerance of about 1e-12 on numbers |
| Volatile functions (`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `OFFSET`, `INDIRECT`, `CELL`, `INFO`) | Ignore value drift in cells that use them and in cells that depend only on them |
| Style index and shared-string index churn | Compare resolved values only |
| `calcChain.xml`, `docProps`, selection, zoom, active tab, window size, `x14ac:dyDescent` row attributes | Ignore |
| Formatting | Separate category with its own toggle; grouped by range |
| Column widths, row heights, hidden rows | Layout category, off by default except hidden/unhidden, which reviewers care about |

### 2.4 Known limits of alignment

- **Sorted or reordered rows.** An order-preserving alignment reports a sort as many deletions and insertions. Detect it (most rows have an exact-hash partner in a different position) and fall back to matching rows by a key column, which is daff's approach for data tables.
- **Moved blocks.** Cut and paste rewrites references to the moved cells. Without move detection the moved block reads as delete + insert and every formula pointing at it reads as changed. Pair deleted and inserted blocks by content hash to recover moves.
- **Ambiguity.** When identical rows are inserted among identical rows, no algorithm can know which one is new. The honest behaviour is to pick consistently and never present the choice as certain.
- **Scale.** Measured on a generated 2-million-cell sheet (100,000 rows × 20 columns, half formulas, 17.6 MB file, 89 MB of sheet XML, Node 22 on a laptop): unzip with `fflate` 0.8 s; a regex scan over every cell 0.8 s more; SheetJS full parse 14.5 s; `fast-xml-parser` in order-preserving mode 159 s; ExcelJS `readFile` 1,137 s (19 minutes). Object-model libraries are fine for a POC and unusable for large models. The production parser must be a streaming scan in a compiled language.
## 3. Spreadsheet three-way merge

### 3.1 Shape of the problem

The system sees saved files, not keystrokes. That makes this a *state-based* three-way merge: given a common base B and two descendants O (ours, the target) and T (theirs, the change request), infer what each side did and combine. Real-time co-authoring systems solve a different problem (ordering live operations), which is why their answers do not transfer directly (3.4).

Two properties of spreadsheets make this harder than merging text:

1. **Addresses are not identities.** `B7` means a different cell after someone inserts a row above it, and Excel silently rewrites every formula to compensate. A merge has to work on identities and print addresses only at the end.
2. **Meaning flows through the dependency graph.** Two edits that touch different cells can still combine into a result neither person saw.

### 3.2 Merge procedure

Prototyped and tested (code in `docs/research/technical-architecture-prototype/`). Merging "ours changed an input and a formula" with "theirs inserted a row, inserted a column and changed an assumption" produced formulas, constants and recalculated values identical to applying all edits in sequence, and the conflict cases below were detected.

1. **Diff twice.** B→O and B→T, each with its row, column and sheet alignment (section 2).
2. **Assign identities.** Every base row and column gets an id; rows and columns inserted by a side get fresh ids. Each side is now a sequence of ids per sheet.
3. **Merge structure.** Run `diff3` over the id sequences for rows, columns and the sheet list. A line deleted by either side is deleted. Lines inserted by both at the same anchor are kept, ours first, with a notice to check the order; identical insertions collapse to one.
4. **Put every formula in identity form.** On each side, rewrite each reference from an address to the ids of its endpoints. A formula that Excel merely auto-adjusted is then *equal* to its base form with no special handling.
5. **Merge cell content with the classic rule**, comparing identity forms or constants and never cached values: O = T, take it; O = B, take T; T = B, take O; otherwise conflict. Merge style separately by the same rule.
6. **Print.** Convert identity references back to addresses in merged coordinates. A reference whose id no longer exists is a dangling reference (C3 below).
7. **Validate.** Rebuild the dependency graph of the merged workbook; look for new cycles, new error values and interaction warnings; recalculate (3.5).
8. **Write back** by patching the target's package (section 1.2 and `03a`).

### 3.3 Conflict taxonomy

Blocking conflicts need a human decision before the change request can be accepted. Warnings do not block but must be shown.

| # | Conflict | Example | Detection | Default handling |
|---|---|---|---|---|
| **Direct** | | | | |
| C1a | Same cell, two values | Both change the exit multiple | Step 5 | Block: choose ours, theirs or type a value |
| C1b | Same cell, two formulas | Both rewrite the tax line | Step 5 on identity forms | Block; show both formulas with the differing tokens marked |
| C1c | Formula on one side, constant on the other | One hard-codes a plug where the other fixes the formula | Step 5 | Block; label the hard-code |
| | Both made the same change | | O = T | Not a conflict |
| **Structural** | | | | |
| C2 | Delete vs modify | Theirs deletes the Opex row, ours edits a cell in it | Deleted id has a changed cell on the other side | Block: keep the row with the edit, or confirm the delete |
| S1 | Insert vs insert at one anchor | Both add a line under Revenue | `diff3` conflict with empty base | Keep both, ours first; warn. If the rows are near-identical, warn about double counting |
| S2 | Reorder or sort vs edit | One sorts the rent roll, the other edits tenants | Alignment detects a permutation | Match by key column; if no key, block at sheet level |
| S3 | Move vs edit | One cuts and pastes a block the other edited | Move detection | Apply the edit at the new location; warn |
| **Reference integrity** | | | | |
| C3 | Dangling reference | Theirs deletes the Margin row, ours adds a formula that reads it | Step 6 | Block; the cell would be `#REF!` |
| C4 | Range boundary | Ours adds a row directly under the last summed row; theirs' formula sums the old range | Inserted id adjacent to a range endpoint referenced by a formula the other side wrote or kept | Warn: "new row is outside the total" |
| C5 | Defined name | Both redefine `WACC`, or one deletes a name the other uses | Name map merge | Block |
| C5b | Table extent | Both resize the same Excel table, or one renames a column the other references by structured reference | Table part merge | Block |
| **Region overlap** | | | | |
| C7 | Array formula, spill range, merged cells, data validation, conditional format | One edits a cell inside a range the other turned into a merged cell or array | Range intersection after mapping | Block for arrays and merged cells; take-one-side with a warning for validation and conditional formats |
| **Workbook level** | | | | |
| C6 | Sheet rename vs rename, rename vs delete, add vs add with the same name | | Sheet list merge | Block |
| C6b | Workbook settings | Calculation mode switched to manual; `date1904` flipped; iterative calculation enabled | Settings diff | Block on `date1904` (it shifts every date by four years); warn on the others |
| **Opaque parts** | | | | |
| C8 | Chart, pivot table and its cache, VBA project, Power Query, drawing, external link changed by both | | Part hash differs on both sides | Block: choose a side. VBA modules can be shown as a text diff |
| **Format** | | | | |
| C9 | Same cell restyled two ways | | Style merge | Default to ours; list |
| **Semantic, no overlapping cells** | | | | |
| W1 | Dependency interaction | Ours changes the growth input, theirs changes the revenue formula that reads it | A changed cell on one side lies in the dependency cone of a changed cell on the other | Warn; show affected outputs under base, ours, theirs and merged |
| W2 | Converging inputs | Each side changes a different input to the same output | Dependency cones intersect at a named output | Inform: "merged IRR is 14.2%; neither branch showed this" |
| W3 | New circular reference | Ours adds A→B, theirs adds B→A | Cycle check on the merged graph | Block |
| W4 | New errors | A merged cell evaluates to `#REF!`, `#DIV/0!`, `#NAME?` where neither side had one | Recalculation | Block |
| W5 | Broken model checks | The balance-sheet check cell is no longer zero | A check on named check cells after recalculation | Block (configurable) |
| W6 | Inconsistent fill | A row of otherwise identical formulas now has one that differs | R1C1 comparison along rows and columns of the merged sheet | Warn |

W1 to W6 are where this product can be better than any diff tool, because they need the base, both sides and a dependency graph at once.

**First-class conflicts.** Record every conflict and its resolution as data attached to the merge, not as an in-file marker. Jujutsu does this for source code (commits can contain conflicts and be resolved later) and Dolt does it for tables (conflicts land in queryable conflict tables); see section 6. It gives an audit trail of who resolved what, lets a merge be saved half-resolved, and lets a resolution be replayed when the branch is updated.
### 3.4 How existing systems handle concurrent change

| System | Model | Same-cell conflict | Structural conflict |
|---|---|---|---|
| Excel co-authoring | Live, cloud files only | "The last change that is saved … is the one that wins" ([Microsoft](https://support.microsoft.com/en-us/office/collaborate-on-excel-workbooks-at-the-same-time-with-co-authoring-7152aa8b-b791-414c-a3bb-3024e46fb104)) | Not transformed. When an add-in adds a table row while another user edits a cell, "Excel can't safely merge both changes"; users are told to refresh and "recent changes might be lost" ([co-authoring for add-ins](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/co-authoring-in-excel-add-ins)) |
| Excel merge-conflict pane (cloud files, after an interrupted sync) | Local changes vs server version | Merge My Changes, Discard, or Open My Unmerged Copy; "not all changes might be successfully merged" ([Microsoft](https://support.microsoft.com/en-au/office/how-to-manage-merge-conflicts-in-excel-cloud-files-535fb3f2-e7c9-4701-bdcd-0c447d284a6f)) | No per-cell review |
| Legacy Shared Workbook with Compare and Merge Workbooks | Copies of one shared workbook | A conflict dialog, or last merged copy wins | "Has many limitations, and has been replaced by co-authoring"; inserting or deleting blocks of cells, tables, conditional formats, validation, charts and pivots are all unavailable ([Microsoft](https://support.microsoft.com/en-us/office/about-the-shared-workbook-feature-49b833c0-873b-48d8-8bf2-c1c59a628534)) |
| Google Sheets | Operational transformation over a server-ordered mutation log | Policy-based (the patent describes "received first" for conflicting property replacements); the rule for plain values is not publicly documented | Indices of concurrent operations are shifted across row and column inserts ([US 9,720,897](https://patents.google.com/patent/US9720897)) |
| daff | State-based three-way on tables | In-band conflict marker | Row and column moves ignored; by a reading of the source, a row deleted on one side is removed even if the other side edited it |
| xlCompare, xlgit | State-based three-way on workbooks | Manual resolution in a GUI; or a conflicts sheet | xlgit reports edit vs deleted row as a conflict and falls back to cell-by-cell when both sides change rows on the same sheet |
| CRDT designs ([Weidner 2022](https://mattweidner.com/2022/02/10/collaborative-data-design.html); [`crdt-table`](https://github.com/Horusiath/crdt-table); [Yanakieva, Bird, Bieniusa, PaPoC 2023](https://dl.acm.org/doi/abs/10.1145/3578358.3591324)) | Rows and columns are objects with permanent ids; cells live in a map keyed by (row id, column id) | Last writer wins | Inserts never rename cells; formulas should "store the reference as something immutable", that is, ids rather than `B3` |

Three lessons:

1. **Every live system resolves by silently picking a winner.** That is acceptable for typing in the same sheet and unacceptable for a reviewed financial model. Explicit, recorded conflict resolution is the product's reason to exist.
2. **Excel itself does not attempt structural merges.** It rejects one side. There is no Microsoft behaviour to imitate, which is both the difficulty and the opening.
3. **The CRDT literature and this report arrive at the same data model** (stable row and column identities, formulas that reference identities). The difference is that a CRDT gets identities for free from its edit history, while a file-based system has to infer them by alignment. If the product ever hosts its own editing surface, identities can be recorded instead of inferred.

### 3.5 Recalculation after a merge

A merged workbook has formulas whose cached values are stale. Three things can be done, and the product needs all three at different moments.

**(a) Let Excel do it on open.** Write the file with `fullCalcOnLoad="1"`; Excel recalculates when the user opens it. Free and exact, but the service does not know the numbers until someone opens the file.

**(b) Recalculate headlessly** to show output impact in the review screen and to run checks.

| Engine | Licence | What it is | Accuracy caveats |
|---|---|---|---|
| [IronCalc](https://github.com/ironcalc/IronCalc) 0.9.1 | MIT or Apache-2.0 | Rust engine with its own xlsx reader and writer; WASM, Python and Node bindings | Calls itself "in its infancy"; dynamic arrays, `LET` and `LAMBDA` arrived in v0.8.0 (mid-2026); charts not planned for 1.0, pivots planned ([docs](https://docs.ironcalc.com/features/unsupported-features.html)). **Tested here:** loaded an xlsx, recalculated correctly, `insertRows` rewrote `SUM(A1:A10)` to `SUM(A1:A11)`, and `XLOOKUP`, `LET`, `LAMBDA`, `INDIRECT`, `OFFSET`, `FILTER`, `SUMIFS`, `XNPV`, `IRR` evaluated; `AGGREGATE` returned `#NAME?`; a defined name was not shifted by `insertRows` |
| [HyperFormula](https://github.com/handsontable/hyperformula) 3.5.0 | GPL-3.0-only, or commercial | JavaScript engine, 423 functions, no file I/O | No dynamic arrays, structured references, 3-D references, constant arrays or multiple workbooks ([known limitations](https://handsontable.com/docs/hyperformula/guide/known-limitations.html)); documented numeric differences from Excel ([list](https://handsontable.com/docs/hyperformula/guide/list-of-differences.html)); 3.5.0 added licence-key gating in which excluded functions return `#LIC!` ([releases](https://github.com/handsontable/hyperformula/releases)). **Tested here:** no `INDIRECT`, `LET`, `LAMBDA`, `XMATCH`, `AGGREGATE`; `Table1[Col]` and `A1#` are parse errors; `addRows` rewrites references correctly, including across sheets and in named expressions |
| [LibreOffice](https://www.libreoffice.org/about-us/licenses/) headless | MPL-2.0 | Full office suite, `soffice --headless --convert-to` | **Does not recalculate xlsx on load by default**: `OOXMLRecalcMode` defaults to "never" and must be set to 0 in the profile ([registry schema](https://github.com/LibreOffice/core/blob/master/officecfg/registry/schema/org/openoffice/Office/Calc.xcs)). No released branch up to 26.8 has `LAMBDA` or the `A1#` spill reference; both are only in the development branch. Re-saving through LibreOffice loses Excel-specific content, so use it to compute values and never ship the file it writes |
| Excel through [Microsoft Graph](https://learn.microsoft.com/en-us/graph/api/workbookapplication-calculate?view=graph-rest-1.0) | Microsoft 365 licence | The real engine (Excel for the web) over REST | **Delegated work or school tokens only; application permissions "Not supported"**, so a background service cannot call it without a signed-in user. Files must sit in OneDrive for Business or SharePoint. Sessions expire after about 5 to 7 idle minutes; Microsoft recommends sequential requests per workbook ([best practice](https://learn.microsoft.com/en-us/graph/workbook-best-practice)) |
| Desktop Excel automated on a server | | | "Microsoft does not currently recommend, and does not support, Automation of Microsoft Office applications from any unattended, non-interactive client application", and it is outside the licence when serving unlicensed users ([Microsoft](https://support.microsoft.com/en-us/topic/considerations-for-server-side-automation-of-office-48bcfe93-8a89-47f1-0bce-017433ad79e2)) |
| Others: [Apache POI](https://poi.apache.org/components/spreadsheet/eval.html) (Apache-2.0), [`formulas`](https://github.com/vinci1it2000/formulas) (EUPL), [pycel](https://github.com/stephenrauch/pycel) (GPL-3.0, dormant), [xlcalculator](https://github.com/bradbase/xlcalculator) (MIT, no array formulas), [Aspose.Cells](https://docs.aspose.com/cells/net/formula-calculation-engine/) (commercial) | | | Narrower coverage, awkward licences, or cost. Aspose.Cells is the obvious commercial fallback if IronCalc's coverage proves too thin |

**(c) Calibrate, then trust selectively.** No headless engine is Excel. The practical answer is per-workbook calibration (9.1, problem 2): the files being merged were saved by Excel, so their cached values are ground truth. Recalculate both inputs with the headless engine; every cell it reproduces within tolerance is a cell it can be trusted on in the merged result; everything downstream of a cell it cannot reproduce is shown as "pending Excel". Running two engines (IronCalc and LibreOffice) and requiring agreement tightens this further.

**Recommendation.** IronCalc as the primary engine because of its licence, bindings and direction; LibreOffice as a second opinion; the Office add-in to read authoritative values back from the user's Excel after the merged file is opened. Keep Graph for customers who are on Microsoft 365 and accept a per-user consent flow. Do not plan on running real Excel in the compute layer.
## 4. Document diff and merge (Word)

### 4.1 What every working engine does

Nobody who ships a Word comparer diffs the XML. The tree is nearly flat (paragraph, then runs), the meaningful unit (a word) crosses run boundaries, and identical text is split into different runs on every save. Three reasons for the splitting, all documented:

- **rsids.** Word stamps every editing session with a random id and labels the text typed in that session, so that it can later merge forked copies without a common base ("Any shared RSIDS will represent text that was entered before the document was forked"). The same post notes this is why a paragraph is "broken out into so many runs" ([Brian Jones, Microsoft](https://learn.microsoft.com/en-us/archive/blogs/brian_jones/whats-up-with-all-those-rsids)). They can be stripped before comparing "without changing the content of the document" ([Eric White](https://learn.microsoft.com/en-us/archive/blogs/ericwhite/remove-rsid-attributes-and-elements-before-comparing-open-xml-documents)).
- **Proofing and layout artefacts** between runs: `w:proofErr`, bookmarks, comment range markers, `w:lastRenderedPageBreak` (the "throw away" list in [WmlComparer.cs](https://raw.githubusercontent.com/OpenXmlDev/Open-Xml-PowerTools/vNext/OpenXmlPowerTools/WmlComparer.cs)).
- **Formatting boundaries**: a run is by definition a region with one property set ([Open XML docs](https://learn.microsoft.com/en-us/office/open-xml/word/structure-of-a-wordprocessingml-document)).

So the common recipe is: normalise each paragraph to a stream of tokens with formatting carried as attributes, align blocks, diff tokens inside aligned blocks, then rebuild XML.

**WmlComparer** (Open-XML-PowerTools, MIT, .NET) is the historical reference. Read from its source: it hashes each paragraph, table and row with formatting stripped; turns text into one atom per character (run formatting is not part of the hash) grouped into words by a separator list; then repeatedly finds the longest common *contiguous* run of equal hashes and recurses on what is left, discarding matches shorter than 15% of the larger side (`DetailThreshold = 0.15`). It emits only insertions and deletions: no moves, no formatting revisions, and it drops header and footer references ([source](https://raw.githubusercontent.com/OpenXmlDev/Open-Xml-PowerTools/vNext/OpenXmlPowerTools/WmlComparer.cs); [introduction by Eric White](https://www.ericwhite.com/blog/?p=3676)). The Microsoft repo was archived in 2019 ([OfficeDev/Open-Xml-PowerTools](https://github.com/OfficeDev/Open-Xml-PowerTools)).

**Docxodus** (MIT, .NET with a WebAssembly/npm build) is its successor and removed WmlComparer in v11. Its documented pipeline is the best public description of a modern engine: read into an intermediate model of anchored blocks; align blocks by anchoring on hashes that are unique on both sides, take the longest increasing subsequence as the spine, then fill gaps in order by similarity; detect moves by pairing unmatched delete/insert blocks at similarity ≥ 0.8 and at least 3 words; treat a pair as a rewrite (delete + insert) when shared text falls under about one eighth of the longer paragraph; emit `w:ins`, `w:del`, `w:moveFrom`/`w:moveTo`, `w:rPrChange`, `w:pPrChange` ([architecture doc](https://github.com/JSv4/Docxodus/blob/main/docs/architecture/ir_diff_engine.md)).

### 4.2 Recommended algorithm

This is the algorithm in `03a-poc-recommendations.md`, with the reasons.

1. **Block model.** Flatten the body into paragraphs and table-cell paragraphs with their table/row/cell path. Per paragraph: the concatenated visible text, a parallel array of formatting flags, the style id and numbering ids. Treat drawings, equations and embedded objects as single opaque tokens compared by hash, as WmlComparer does.
2. **Inputs that already contain tracked changes.** Compare the all-accepted view. Word, Aspose and Apryse all normalise this way ([Word](https://support.microsoft.com/en-us/article/dbfc7351-4022-43a2-a0c4-54d1898702a0), [Aspose](https://docs.aspose.com/words/net/compare-documents/), [Apryse](https://docs.apryse.com/core/guides/compare-docx)). This matters more for legal documents than it sounds; see 9.1.
3. **Paragraph alignment.** Exact matches on normalised-text hashes give anchors (an LCS, or unique-hash anchors plus LIS as Docxodus does; the second is more robust when boilerplate paragraphs repeat). Inside gaps, pair by word-set similarity with an order-preserving alignment.
4. **Identity hints, not identity.** `w14:paraId` is only specified as "unique within the document part"; nothing promises it survives a save, and third-party editors rewrite it ([MS-DOCX](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/a0e7d2e2-2246-44c6-96e8-1cf009823615), [ONLYOFFICE issue](https://www.github.com/ONLYOFFICE/sdkjs-plugins/issues/92)). Use it as a cheap extra anchor when both files share `w15:docId`; never rely on it.
5. **Moves.** Pair leftover deleted and inserted blocks anywhere in the document by similarity. General tree differencing with moves is NP-hard, so every tool uses heuristics ([GumTree slides](https://www.labri.fr/perso/falleri/img/slides/ase14.pdf)); Heckel's 1978 unique-line technique is the classic cheap one ([DOI](https://www.doi.org/10.1145/359460.359467)).
6. **Word-level diff.** Word's own default granularity is word level, with character level as an option ([`CompareDocuments`](https://learn.microsoft.com/en-us/office/vba/api/word.application.comparedocuments)). Tokenise with `Intl.Segmenter` so that CJK text works; jsdiff accepts a segmenter and custom tokens ([jsdiff](https://github.com/kpdecker/jsdiff)). Follow with a semantic clean-up pass, the idea behind `diff_cleanupSemantic` in diff-match-patch ([API](https://github.com/google/diff-match-patch/wiki/API)); note that Google archived that repository in August 2024 and the maintained forks are `diff-match-patch-es` and `@sanity/diff-match-patch`.
7. **Display.** Ink & Switch's Patchwork experiments found that summaries beat detailed diff views for prose, that a where-in-the-document overview helps most on long documents, and that "replacements deserve their own presentation rather than paired strikethrough and insertion" ([notebook entry 04](https://www.inkandswitch.com/patchwork/notebook/2024-version-control/04/)). Lead the review screen with a per-section summary and show replacements as before → after.

### 4.3 The review artefact: a tracked-changes `.docx`

Lawyers and editors already know how to review tracked changes, so the change request should always be downloadable as one. The markup (ECMA-376 Part 1 §17.13.5, as documented in the [Open XML SDK reference](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.inserted)):

| Change | Markup |
|---|---|
| Inserted text | `<w:ins w:id w:author w:date>` wrapping runs |
| Deleted text | `<w:del …>` wrapping runs whose text is in `w:delText` |
| Inserted or deleted paragraph mark (split/join) | `w:ins` or `w:del` inside `w:pPr/w:rPr` |
| Inserted or deleted table row | `w:ins` or `w:del` inside `w:trPr`; cells are marked independently |
| Move | `w:moveFrom` and `w:moveTo` plus paired range markers linked by `w:name`. An unpaired or overlapping move container makes the document non-conformant ([reference](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.movefromrangestart)) |
| Formatting | `w:rPrChange`, `w:pPrChange` holding the previous properties |

Rules a writer must follow: revision `w:id` values unique across the document; start from the revised file's package so that styles, numbering, headers and relationships stay intact; and test the round-trip contract that Docxodus states for itself, `accept(compare(a, b)) = b` and `reject(compare(a, b)) = a` ([wiki](https://github.com/JSv4/Docxodus/wiki)). Because a malformed move breaks the file, emit moves as delete + insert until the move writer is trusted.

### 4.4 Three-way merge of prose

`diff3` is "widely considered the gold standard for merging uncoordinated changes to list-structured data", and its one firm guarantee is that edits to well-separated regions never conflict ([Khanna, Kunal, Pierce 2007](https://www.cis.upenn.edu/~sanjeev/papers/fsttcs07_diff3.pdf)). The design question for prose is the unit:

- **Paragraph level** gives many false conflicts: two people fixing different typos in one clause collide.
- **Word level** gives few false conflicts but can produce a clean merge that is wrong. Ink & Switch's Upwelling saw exactly this: automatic merging "can produce odd results, such as word fragments from two edits being combined, so human review is still required", and contradictions in meaning "cannot be detected automatically" ([Upwelling](https://www.inkandswitch.com/upwelling/)).

Recommended: two levels. `diff3` over paragraph ids first; for a paragraph changed on both sides, `diff3` over word tokens; overlapping hunks are conflicts; clean merges where both sides touched the same sentence are applied but listed for a human to read.

**How conflicts should look.** Every shipping product surveyed expresses a merge as multi-author tracked changes in a normal `.docx` and lets the reviewer resolve with accept/reject; none shows git-style markers. Word's Combine folds one reviewer in at a time and has no conflict concept ([Microsoft](https://support.microsoft.com/en-us/office/combine-document-revisions-f8f07f09-4461-4376-b041-89ad67412cfe)). Version Story's Merge "reconciles parallel revisions of the same base into a single tracked-changes document" and "flags the places where reviewers overwrote each other instead of silently picking a winner" ([versionstory.com](https://versionstory.com)). Simul Docs creates a version "with both revisions as Tracked Changes" ([help page](https://app.simuldocs.com/support/collaborating-on-documents/merging-versions); read from search snippets only, the site was unreachable). So: the merged document carries ours' and theirs' changes as two authors, plus an explicit list of overlapping passages that must be decided before the change request can be accepted.

**Tested (2026-11-26, Node 22).** A five-clause contract was generated in three versions: ours changes the payment term and the liability cap; theirs changes the interest rate and the liability cap differently, moves a clause and adds one.

- `docxodus` 17.0.0 (WASM): `compareDocuments` produced `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`. `docxDiffConsolidate(base, [ours, theirs])` composed the two non-overlapping edits in the payment clause, carried the move and the new clause, and `docxDiffGetConflicts` returned one conflict with both variants ("150% of" vs "200% of") anchored to a block id and token index. Its policies are base wins (default), first reviewer wins, or stack all. With "stack all", accepting every change yields "shall not exceed 150% of 200% of the Fees": a syntactically clean, legally wrong sentence, which is exactly why overlapping passages must block acceptance.
- Timing under WASM: 0.9 s to initialise, 3.4 s for the first compare, 29 s for the first conflicts call on this 12-paragraph file. Later calls were not timed. Treat the WASM build as a convenience and run the .NET build on the server.
- `@usejunior/docx-compare` 0.26 (pure TypeScript, Apache-2.0): two-way compare produced tracked changes with moves in 2.7 s. No three-way.

### 4.5 Engines and APIs

| Engine | Licence | Output | Three-way | Notes |
|---|---|---|---|---|
| [Docxodus](https://github.com/JSv4/Docxodus) | MIT | Native tracked changes incl. moves and format changes; HTML render; edit script as JSON | Yes: base + N reviewers, conflict report | 17 major versions in 12 months, output changes between majors ([Python-Redlines](https://github.com/JSv4/Python-Redlines)); headers/footers not merged; pin a version |
| [`@usejunior/docx-compare`](https://github.com/UseJunior/safe-docx) | Apache-2.0 | Tracked changes, starts from the revised package | No | Pure TypeScript (`jszip` + `@xmldom/xmldom`); young |
| WmlComparer in forks ([Clippit](https://github.com/sergey-tihon/Clippit), [Codeuctivity](https://github.com/Codeuctivity/OpenXmlPowerTools)) | MIT | Insert/delete only | `Consolidate` (shows both) | Whether the forks still ship it was not confirmed |
| LibreOffice Compare / Merge Document, headless via [`unoserver`](https://pypi.org/project/unoserver/) `unocompare` | MPL-2.0 | Recorded changes | Merge Document ignores footnotes, headers, frames, fields ([help](https://help.libreoffice.org/latest/sid/text/shared/01/02230500.html)) | Open quality bugs; not Word-faithful |
| Word itself | Proprietary | Legal blackline | Combine | Server automation is unsupported by Microsoft ([KB 257757](https://support.microsoft.com/en-us/help/257757)); `Document.compareFromBase64` exists in Office.js but desktop only ([WordApiDesktop 1.2](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-desktop-1.2-requirement-set)) |
| [Aspose.Words](https://docs.aspose.com/words/net/compare-documents/) | Commercial | Revisions in the first document | No; inputs must be revision-free | |
| [Apryse DOCX Compare](https://docs.apryse.com/core/guides/compare-docx), [Syncfusion DocIO](https://help.syncfusion.com/file-formats/docio/word-document/compare-word-documents), [GroupDocs](https://nuget.org/packages/groupdocs.comparison) | Commercial | Tracked-changes docx | No | |
| [Draftable API](https://draftable.com/rest-api) | Commercial, cloud or self-hosted | Side-by-side viewer, change list as JSON, PDF | No | Price on request |
| [Litera Compare](https://www.litera.com/products/litera-compare) | Commercial | Redline, tracked changes | One-vs-many compare only | The legal incumbent |

**CRDTs are the wrong substrate here.** Peritext and Automerge merge rich text well when every keystroke happens inside their editor ([Peritext](https://www.inkandswitch.com/peritext/)). Lawyers and editors work in desktop Word and exchange files, so the system only ever sees snapshots and must reconstruct changes by diffing. CRDTs stay useful inside the web review UI (comments, live resolution), not as the merge engine.

**Call.** Build the block/word diff model yourself, because comments, approvals and checks all need stable anchors that you control. Use Docxodus (MIT) as the engine for the downloadable redline and as the reference for N-way consolidation, pinned to a version and run as .NET in a sandbox VM. Keep `@usejunior/docx-compare` as a pure-TypeScript fallback. Do not buy a commercial comparer for the MVP: none of them does three-way.
## 5. Open-source building blocks

Versions and licences were read from the package registries on 2026-11-26. "Tested" means run during this research (Node 22).

### 5.1 Reading and writing `.xlsx`

| Library | Licence | State | Round trip of an existing file | Fit |
|---|---|---|---|---|
| [SheetJS CE](https://docs.sheetjs.com/docs/getting-started/installation/nodejs) (`xlsx`) 0.20.3 | Apache-2.0 | No release since July 2024. The npm registry copy is stuck at 0.18.5; install from the vendor CDN | Keeps values, formulas, names, merges, number formats; **drops styles, conditional formats, validation, charts, pivots** ("SheetJS Pro offers support for additional features, including styling, images, graphs, and PivotTables", [write options](https://docs.sheetjs.com/docs/api/write-options)) | Good **reader**: fast (2 million cells in 14.5 s, tested), expands shared formulas, reads `.xlsb` and `.xls`. Never the writer. Two traps, both tested or documented: it skips formula cells that have no cached value unless `sheetStubs:true`, and it strips `_xlfn.` prefixes unless `xlfn:true` |
| [ExcelJS](https://github.com/exceljs/exceljs) 4.4.0 | MIT | Effectively unmaintained: last release October 2023, community fork discussions open ([#2987](https://github.com/exceljs/exceljs/discussions/2987)) | Keeps styles; loses pivot tables ([issue #261](https://github.com/exceljs/exceljs/issues/261), open since 2017) and has no chart model | Fine for a POC reader. Tested: `spliceRows` moves cells and defined names but does not rewrite formula references; reading 2 million cells took 19 minutes |
| [`@protobi/exceljs`](https://github.com/protobi/exceljs), [`hucre`](https://github.com/productdevbook/hucre), [`@office-kit/xlsx`](https://github.com/office-kit/xlsx), `@node-projects/excelforge` | MIT | All under about a year old | Copy the parts they do not model byte for byte, but re-serialise any sheet that is touched (hucre documents losing slicer and timeline extension blocks there) | Evidence that part passthrough is the right idea; not a substitute for a sheet-level patcher |
| [xlsx-populate](https://github.com/dtjohnson/xlsx-populate) 1.21.0 | MIT | Last release 2020 | Edits XML nodes in place, so unknown content survives | Stale; mishandles shared formulas (returns `"SHARED"`, clears the whole group when the host cell is cleared) |
| [openpyxl](https://openpyxl.readthedocs.io/en/stable/tutorial.html) 3.1.5 (Python) | MIT | No release since June 2024 | "Shapes will be lost from existing files if they are opened and saved"; no calculation engine | Useful inside customer-written Python checks, not in the core |
| [Excelize](https://github.com/qax-os/excelize) (Go, BSD-3), [umya-spreadsheet](https://github.com/MathNya/umya-spreadsheet) (Rust, MIT), [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) (.NET, MIT), [Apache POI](https://poi.apache.org/components/spreadsheet/limitations.html) (Java, Apache-2.0) | Permissive | Active | Open XML SDK is the reference for typed, part-level, lossless access. The others have their own models with documented gaps | Candidates if the engine moves off Node |
| [calamine](https://github.com/tafia/calamine) (Rust) | MIT | Active | Read-only | The natural fast reader for a Rust core |
| **Own patcher** on [`fflate`](https://registry.npmjs.org/fflate) (MIT) plus a tokenizer | | | Untouched parts byte-identical; untouched regions of a touched sheet byte-identical | **Recommended.** Tested with `fast-xml-parser` in order-preserving mode: the round trip changed only the two intended parts and the result opened in SheetJS, ExcelJS and IronCalc. That parser took 159 s on an 89 MB sheet, so production needs a streaming scan that splices byte ranges |

Rules for the patcher, each sourced in 1.2 or below: delete `calcChain.xml` together with its content-type override and relationship (the Open XML SDK maintainers report that the Excel team advises third parties not to write the calculation chain at all, and that a dangling relationship breaks the package: [discussion](https://github.com/dotnet/Open-XML-SDK/discussions/1279)); write new strings inline; keep rows and cells ordered; expand shared-formula groups before editing them; keep `cm` attributes and `metadata.xml`; respect the schema order when adding the first `mergeCells` or similar element; keep `[Content_Types].xml` as the first zip entry, because file-type sniffers rely on it ([`file` magic](https://github.com/file/file/blob/master/magic/Magdir/msooxml)).

### 5.2 Formulas and calculation

| Library | Licence | Fit |
|---|---|---|
| [`@borgar/fx`](https://github.com/borgar/fx) 5.1.4 | MIT | **Adopt.** Tokenizer, parser with `LET`/`LAMBDA` nodes, A1↔R1C1 translation, structured references. Tested. The API was renamed in v5 (`translateFormulaToR1C1`, not `translateToR1C1`), so pin the major version. Small project, sponsored by GRID |
| [IronCalc](https://www.ironcalc.com/) 0.9.1 | MIT or Apache-2.0 | **Primary recalculation engine** (3.5). Rust, with Node, WASM and Python bindings and its own xlsx reader |
| [Formualizer](https://github.com/PSU3D0/formualizer) 0.15.0 | MIT or Apache-2.0 | Worth a trial. Rust engine claiming 400+ functions, dynamic arrays and `LET`/`LAMBDA`. Its `recalc` command refreshes cached values in place: "Formula text, styles and the rest of the package are preserved", which is exactly the post-merge step this product needs. Young; not tested here |
| [HyperFormula](https://handsontable.com/docs/hyperformula/guide/licensing.html) 3.5.0 | GPL-3.0-only or commercial | Acceptable in a local POC. In a closed product it needs a paid licence, and its feature gaps (3.5) make it a weak fit for modern workbooks |
| LibreOffice headless | MPL-2.0 | Second-opinion engine and converter, run in a sandbox (section 8) |
| `fast-formula-parser`, `hot-formula-parser`, `excel-formula-tokenizer` | MIT | Unmaintained or archived |

### 5.3 Grids for the diff viewer

The viewer is read-only, needs virtualisation on both axes, per-cell styling, merged cells and frozen panes, and must cope with about a million cells.

| Component | Licence | Fit |
|---|---|---|
| [Glide Data Grid](https://github.com/glideapps/glide-data-grid) 6.0.3 | MIT | Canvas, "supporting millions of rows", merged cells, custom cell drawing. Good base for a bespoke diff view. React only; no release since February 2024 |
| TanStack Table + Virtual | MIT | Headless; you write the rendering. Reasonable for a fully custom grid |
| [Univer](https://github.com/dream-num/univer) 1.6.2 | Apache-2.0 core | The strongest open-source spreadsheet renderer and editor. But xlsx import/export, collaboration, charts and pivots are commercial and need a conversion backend ([docs](https://docs.univer.ai/guides/sheets/features/import-export), [pricing](https://univer.ai/pricing)). Consider only if in-browser editing becomes a goal |
| [AG Grid](https://www.ag-grid.com/license-pricing/) 36.3 | Community MIT; Enterprise commercial | A data grid with typed columns, not a free-form sheet. Range selection is in the paid tier |
| [Handsontable](https://handsontable.com/docs/javascript-data-grid/software-license/) 18.1 | Proprietary since 7.0 (2019); priced per end user | Avoid |
| [FortuneSheet](https://github.com/ruilisi/fortune-sheet) 1.0.4 | MIT | Luckysheet descendant; quiet for about a year. Luckysheet itself is archived in favour of Univer |
| IronCalc web component | MIT or Apache-2.0 | Interesting because viewer, engine and reader share one model; pre-1.0 |
| RevoGrid | MIT core | Merged cells are in the paid tier |
| SpreadJS, Syncfusion, Jspreadsheet Pro, DHTMLX | Commercial | Not needed for a read-only viewer |

**Call:** build a thin canvas viewer, on Glide Data Grid or from scratch. It is the one screen every reviewer looks at, its requirements (diff colouring, collapsed unchanged regions, aligned side-by-side scrolling) are not what any editor grid optimises for, and it needs no editing.

### 5.4 Documents

| Library | Licence | Fit |
|---|---|---|
| [mammoth](https://github.com/mwilliamson/mammoth.js) 1.13 | BSD-2-Clause | docx to clean HTML by discarding formatting detail. A text preview, not a diff model |
| [`docx`](https://github.com/dolanmiu/docx) 9.16 | MIT | Generates new documents. Useful for fixtures and reports, not for round-tripping an existing file |
| [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) 0.4.1 | Apache-2.0 | Browser rendering that aims at visual fidelity; the base to overlay a diff on |
| [Docxodus](https://github.com/JSv4/Docxodus) 17.0 | MIT | **Adopt** for redline output and N-way consolidation (4.4, tested). Pin the version |
| [`@usejunior/docx-compare`](https://github.com/UseJunior/safe-docx) 0.26 | Apache-2.0 | Pure-TypeScript two-way redline (tested). Fallback |
| jsdiff (`diff`) 9.0, [`node-diff3`](https://github.com/bhousel/node-diff3) 4.0 | BSD-3-Clause, MIT | **Adopt.** Token arrays in, edit script or merge regions out. Both used in the prototype |
| [diff-match-patch](https://github.com/google/diff-match-patch) | Apache-2.0 | Archived by Google in August 2024. Use `diff-match-patch-es` or `@sanity/diff-match-patch` if its semantic clean-up is wanted |
| `jszip`, `fflate`, `@xmldom/xmldom`, `saxes` | MIT / ISC | The zip and XML layer for direct access |
| python-docx 1.2 | MIT | No native tracked-changes API |

### 5.5 Office suites as components

| Suite | Licence | What it offers here | Fit |
|---|---|---|---|
| [ONLYOFFICE Docs](https://www.onlyoffice.com/compare-editions.aspx) 10.0 | AGPL-3.0 community edition; commercial Developer Edition "designed for SaaS platforms" | Browser editors with native track-changes review; document compare is in the Document Editor only ([help](https://helpcenter.onlyoffice.com/docs/userguides/document_editor/comparison.aspx)); no spreadsheet compare. The 20-connection cap on the community edition was removed in 9.4 ([blog](https://www.onlyoffice.com/blog/2026/05/onlyoffice-docs-9-4)) | AGPL means a closed SaaS needs the commercial edition. Later, for editing branch files in the browser |
| [Collabora Online](https://github.com/CollaboraOnline/online) | MPL-2.0 | LibreOffice in the browser | Same role with a friendlier licence and lower Office fidelity |
| LibreOffice headless | MPL-2.0 | Conversion (`.xls`/`.xlsb` to `.xlsx`, docx to PDF), second-opinion recalculation, document compare through UNO | Sandbox only (section 8) |
| [SuperDoc](https://github.com/Harbour-Enterprises/SuperDoc) | AGPL-3.0 or commercial | Browser docx editor with suggesting mode | Same licence consideration as ONLYOFFICE |

**Neither suite offers a semantic spreadsheet diff or a three-way merge.** They are editors, and the MVP deliberately leaves editing to desktop Word and Excel.
## 6. Version store design

### 6.1 Real git, or git's model on our own store

| | A. Real git + LFS + custom drivers | B. Git's data model on Postgres + an object store |
|---|---|---|
| How | One git repository per project. Files go through Git LFS. A `textconv` diff driver and a custom merge driver (`merge.<name>.driver` with `%O %A %B`) call our engine ([gitattributes](https://git-scm.com/docs/gitattributes)) | Immutable content-addressed blobs, commits with parents, branches as refs moved by compare-and-swap. Our own service computes merge bases and runs merges |
| For | Free hosting and tooling; engineers can clone; xltrail and xlgit prove the driver route works for diffs | Conflicts, checks, approvals, anchors and policies are first-class data; streaming and partial reads; fine-grained permissions; retention and legal hold; no git on the user's machine |
| Against | A merge driver must either produce a file or fail: there is nowhere to keep a half-resolved merge or its decisions. LFS replaces the file with a small pointer and stores each revision whole, with no delta and no merge ([LFS spec](https://github.com/git-lfs/git-lfs/blob/main/docs/spec.md)). Zip-compressed OOXML defeats git's pack deltas. Permissions stop at the repository or path. Non-coders never see git anyway, so its ecosystem buys little | The commit graph, refs and merge-base logic must be written (a few hundred lines) and tested |

**Recommendation: B.** The parts of git worth having are its ideas: content addressing, an immutable commit graph, cheap branches, three-way merge from a common ancestor. Its storage and its text-oriented merge are the parts that do not fit. Two other systems show where to go beyond git:

- **Jujutsu**: "Unlike most other VCSs, Jujutsu can record conflicted states in commits", to be resolved "whenever you want" ([jj docs](https://docs.jj-vcs.dev/latest/conflicts/)).
- **Dolt** ("git for data"): "On data, conflicts are detected on a cell-level", and each table gets a conflicts table that can be queried and resolved row by row ([Dolt docs](https://www.dolthub.com/docs/concepts/dolt/git/conflicts)).
- **Figma branching** is the cautionary case: merge is all-or-nothing and conflicts are resolved in one coarse step before it ([Figma help](https://help.figma.com/hc/en-us/articles/569118913883)). Reviewers of a financial model will expect to accept or reject change by change.

An export to a real git repository (one commit per checkpoint, files via LFS) can be added later for engineering teams without changing the core.

### 6.2 Objects

| Object | Content | Identity |
|---|---|---|
| Blob | Raw bytes: an original file, or one unzipped part | SHA-256 of content |
| Package manifest | For one OOXML file: the list of parts (path, blob hash, content type) plus the hash of the original zip | Hash of the manifest |
| Snapshot | The project's files at a moment: path → manifest | Hash |
| Commit ("checkpoint") | Snapshot, parent commits (two for a merge), author, time, message, engine version | Hash |
| Ref | Branch name → commit. Master, working copies, locked versions (tags) | Mutable; updated only by compare-and-swap |
| Change request | Source ref, target ref, base commit, state, reviews, required approvals, check runs | Database row |
| Merge record | Base, ours, theirs, engine version, every conflict and its resolution, who resolved it | Database row + blob |
| Derived artefacts | Cell model per sheet part, block model per document, diffs, redlines, recalculated values | Cached by (input hashes, engine version); never authoritative |

Hash chaining gives tamper evidence for free: a commit hash covers its whole history, so an auditor can verify that a locked "investment committee version" is byte-for-byte what was approved.

### 6.3 Decomposing OOXML, and how much dedup matters

Unzipping a workbook and storing each part as its own blob deduplicates exactly the parts that did not change: media, theme, VBA project, pivot caches, untouched sheets. For a 40-sheet model where one sheet changed, most bytes are shared.

Changed parts dedupe poorly, for reasons specific to the format: the whole sheet part is rewritten on save, and by common observation shared-string and style indices shift between saves (1.1; no primary source was found for Excel's exact behaviour). Content-defined chunking of the uncompressed XML recovers part of this (the idea behind FastCDC, [Xia et al., USENIX ATC 2016](https://www.usenix.org/conference/atc16/technical-sessions/presentation/xia)); canonicalising XML first would recover more but then the stored bytes are no longer the customer's bytes.

Two rules follow:

1. **Keep the original file as the record.** Regulated customers will ask for the exact file that was signed off, and reproducing a byte-identical zip from parts is impractical (compression output depends on the writer). Store the original blob and treat parts as an index.
2. **Do not optimise dedup in the MVP.** A 50 MB model with 200 checkpoints is 10 GB before any dedup. Storage is not the constraint; correctness is. Space already chunks and deduplicates below the object level (6.6).

### 6.4 Branch model

- **Master** per project, protected: only the service writes to it, and only by accepting a change request.
- **Working copies** branch from Master and merge only into Master. Ink & Switch's Patchwork found that branching only from main and merging only to main "seems sufficient for most writing use cases", and that branches should be fast and low-ceremony to create ([notebook entry 06](https://www.inkandswitch.com/patchwork/notebook/2024-version-control/06/)). One level also keeps merge bases trivial.
- **Update from Master** is a merge of Master into the working copy, run by the same engine, before review. Upwelling's "floating drafts" make the same point: reviewed drafts should match what will actually land ([Upwelling](https://www.inkandswitch.com/upwelling/)).
- **Checkpoints** are created automatically on save and can be named. A change request compares the working copy's head with the merge base.
- **Locked versions** are tags on commits with their own retention rule.
- **Retroactive branches**: an uploaded or emailed copy carrying a commit-id stamp becomes a working copy branched from that commit (9.1, problem 5).

### 6.5 Permissions down to sheet or range

Three different things hide behind "range-level permissions":

1. **Who may change what** is enforceable, at merge time. A policy file maps sheets, ranges and named ranges to owners, like `CODEOWNERS` in a code host: a change request that touches `Assumptions!B2:F40` needs the approval of that range's owner, and a protected range cannot change at all without it. The diff already knows exactly which identities changed, so this is cheap and precise. Ranges must be stored as identities or names so that they follow inserted rows.
2. **Who may see what** is not enforceable at range level without breaking the file. Hiding a sheet from a reader means generating a redacted copy, and every formula that reads the hidden sheet then has to be frozen to its cached value. That is a redaction pipeline, not a permission, and it is out of scope for the MVP. Offer file-level and project-level read access only.
3. **Excel's own protection is not security.** Microsoft states: "Worksheet level protection isn't intended as a security feature" ([Protect a worksheet](https://support.microsoft.com/en-us/office/protect-a-worksheet-3179efdb-1285-4d49-a9c3-f4ca36276de6)). Preserve it on write and never rely on it.
4. **Sensitivity labels are someone else's permission system.** A Microsoft Purview label travels with the file as metadata and can also encrypt it and restrict actions per user ([Microsoft](https://learn.microsoft.com/en-us/purview/sensitivity-labels)). Labelled files must keep their label through a merge; rights-protected files cannot be parsed without the customer's cooperation and should be reported as such, not silently skipped.

### 6.6 Sitting on Space (spacefs.com)

What the public documentation says, read on 2026-11-26:

- A drive is a bucket behind an S3-compatible endpoint: "Every standard S3 client works unchanged". It also mounts as a folder: on macOS through the Space app or a CLI that serves it over loopback SMB with "no driver, no kernel extension and no root"; on Linux through FUSE 3; Windows is "coming soon". The mount "fetches the byte ranges an application asks for, when it asks", keeps what was touched in a local cache, and writes to a local journal that publishes in the background ([docs index](https://docs.spacefs.com/llms.txt), [mount](https://docs.spacefs.com/start/mount.md), [spacefs.com](https://spacefs.com)).
- **Forks.** A copy-on-write fork of a whole drive at constant cost: "No object bytes are copied". Forks are writable and independent; the fork chain can be at most 8 deep. Merging a fork back, or diffing two drives, is not documented ([forks](https://docs.spacefs.com/guides/forks.md)).
- **Versions.** Every successful change to an object creates one version; "History is append-only". Versions are per object, can be read by id or as of a timestamp, and restoring creates a new head. A version carries id, size, etag, time and operation; no author field is documented ([history and rollback](https://docs.spacefs.com/guides/history-and-rollback.md)).
- **Preconditions.** `x-s3sdk-if-version`, `If-Match` and `If-None-Match: *` (atomic create) return `412 PreconditionFailed` on a race; without a guard "the last one wins" and both versions stay in history. No locking ([concurrency](https://docs.spacefs.com/guides/concurrency.md)).
- **Keys.** `read`, `write`, `admin`, optionally limited to named drives; child keys that cannot widen access; revocation takes effect "within about a minute". No path-prefix scope ([access keys](https://docs.spacefs.com/start/access-keys.md)). A drive can be mounted read-only and from a program with a key rather than a login ([mount from a program](https://docs.spacefs.com/guides/mount-from-a-program.md)).
- **Internals.** FastCDC chunks of about 2 MiB named by SHA-256; "the same bytes are stored once" across versions, files and forks ([architecture](https://docs.spacefs.com/how-it-works/architecture.md)). Limits: 5 GiB per single put, 5 TiB multipart ([limits](https://docs.spacefs.com/reference/limits.md)).
- **Not found in the docs:** multi-object transactions, drive-wide snapshots or tags, webhooks or a change feed, per-version custom metadata, statements on encryption or compliance, offline behaviour, and how the mount handles the save-to-temp-then-rename pattern that Office uses. Placement hints move a drive's authority, but "Where the bytes are stored does not change" ([placement](https://docs.spacefs.com/guides/placement.md)). The privacy notice mentions encryption in transit only ([privacy](https://spacefs.com/privacy/)). The enterprise tier lists bring-your-own storage, private cloud, SSO and "granular version controls and retention" without detail ([enterprise](https://spacefs.com/enterprise/)).

How the design maps onto it:

| Need | Use | Note |
|---|---|---|
| Immutable blob store | An `objects` drive per customer, keys `sha256/<hash>`, written with `If-None-Match: *` | Atomic create makes writes idempotent; Space dedups chunks underneath |
| Atomic multi-file commit | Not a storage feature. Write the immutable commit and its blobs first, then move one ref | The ref move is the only mutable step |
| Ref update | Postgres transaction (source of truth), mirrored to a small ref object guarded by `x-s3sdk-if-version` | The guarded write alone would be enough for a database-free or on-premises variant |
| A working copy the user opens in Excel | **Fork the project's Master drive**: instant, zero-copy, writable. Give the user a write key scoped to that fork and a read key for Master | Always fork from Master, never from a fork, to stay clear of the depth limit; recreate the fork on "update from Master" |
| Protected Master | Only the service holds a write key for the Master drive | Branch protection by key scope |
| Noticing a save | No events exist. Poll the fork's object versions, or let the add-in announce a checkpoint | Ask the Space team for a change feed |
| Checkpoint | Copy the new version's bytes into `objects` by hash; the commit pins hashes | Do not rely on fork drives or version ids for retention; treat forks as disposable |
| Attribution | One write key per user and working copy; the service records who holds it | Versions carry no author |
| Publishing a merge | Guarded put to Master with `x-s3sdk-if-version` | A `412` means Master moved: re-merge |
| Read-only snapshot for checks and AI reviewers | Fork at the commit, mint a child `read` key for that fork, mount it read-only inside the VM | Section 8 |

Risks to settle with the Space team early, in order: Windows mount (banks run Windows); behaviour of Excel and Word saving onto the mount (locks, temp files, rename); a change feed; data residency, since placement does not move bytes; encryption and key management statements; retention and legal-hold controls.
## 7. Integration surfaces

The question for each surface is how a save in Excel or Word becomes a checkpoint, and how a merged file gets back in front of the user. Build-cost figures are this report's estimates for a small experienced team, not sourced numbers.

### 7.1 Web app with upload and download

The baseline, already in the POC. Costs nothing extra and works everywhere, but every round trip is download, edit, upload, which is exactly the friction that keeps people on "v7_final". Commit-id stamping (9.1) at least makes each upload land on the right branch automatically.

### 7.2 The mounted Space drive

A working copy is a forked drive (6.6) that appears as a folder. The user opens the model from that folder in desktop Excel and saves normally; the service turns new versions into checkpoints. No add-in, no sync client to write.

Open points that need hands-on testing before relying on it:

- **Windows.** The public site says Windows is "coming soon". The target customers are overwhelmingly on Windows, so this is the gating dependency for this surface.
- **Office's save pattern.** Excel saves to a randomly named temporary file in the destination folder, deletes the original and renames the temporary file ([Microsoft](https://support.microsoft.com/en-us/topic/description-of-the-way-that-excel-saves-files-fe847711-96cf-5978-00ae-46e30db88982)); Word keeps a `~$` owner file next to an open document and saves the same way ([Microsoft](https://support.microsoft.com/en-au/topic/description-of-how-word-creates-temporary-files-66b112fb-d2c0-8f40-a0be-70a367cc4c85)). A watcher therefore sees create, delete and rename, not an in-place write. The service must ignore lock and temporary files and key checkpoints on content hashes. How the mount behaves under this pattern is not documented.
- **No AutoSave.** AutoSave works only for files on OneDrive or SharePoint ([Microsoft](https://support.microsoft.com/en-us/office/turn-on-autosave-in-microsoft-365-apps-dbd19b49-ff3a-48f5-8294-671e33a6712c)). On a Space drive users save explicitly, which suits checkpoints.
- **No change feed.** Saves have to be discovered by polling object versions.

Estimated cost on our side: 2 to 3 weeks for the ingest loop, plus the testing above.

### 7.3 Office add-ins (Excel and Word task panes)

An Office add-in is a web application plus a manifest that runs "across multiple platforms, including Windows, Mac, iPad" and in the browser ([overview](https://learn.microsoft.com/en-us/office/dev/add-ins/overview/office-add-ins)). It is the natural home for branch status, "Checkpoint", "Submit change request", review comments, and jump-to-change.

What the APIs allow, checked against Microsoft's reference:

| Capability | API | Limit |
|---|---|---|
| Get the whole file as OOXML bytes | `Office.context.document.getFileAsync(Office.FileType.Compressed)`, in slices of up to 4 MB ([reference](https://learn.microsoft.com/en-us/javascript/api/office/office.document)) | **For Excel this works on Windows and Mac only.** Excel for the web returns PDF only; iPad is unsupported. Word and PowerPoint support it on all platforms |
| React to edits | `onChanged`, `onFormulaChanged`, `onCalculated`, `onNameChanged` and others ([events](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events)) | **There is no "workbook saved" or "before save" event.** Checkpoints need a button, a timer or the drive. Excel for the web also caps a request or response at 5 MB and reads at 5 million cells ([limits](https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/resource-limits-and-performance-optimization)) |
| Save | `workbook.save(saveBehavior)` (ExcelApi 1.11) | |
| Apply changes in the live workbook | `range.formulas`, `range.insert(shift)` (ExcelApi 1.1), `insertWorksheetsFromBase64` (ExcelApi 1.13; Windows, Mac and web) ([workbook](https://learn.microsoft.com/en-us/javascript/api/excel/excel.workbook), [range](https://learn.microsoft.com/en-us/javascript/api/excel/excel.range)) | Structural changes made by an add-in while others co-author can be rejected by Excel ([co-authoring](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/co-authoring-in-excel-add-ins)) |
| Word tracked changes | `TrackedChange` with `accept()` and `reject()` (WordApi 1.6) ([reference](https://learn.microsoft.com/en-us/javascript/api/word/word.trackedchange)) | |
| Word compare | `Document.compareFromBase64` ([WordApiDesktop 1.2](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-desktop-1.2-requirement-set)) | Desktop only |

Two things make the add-in more than a convenience:

1. **It is the Windows answer until the drive mounts on Windows.** On desktop Excel it can pull the file bytes and upload a checkpoint without any sync client.
2. **It puts real Excel in the loop.** The add-in can apply a merge as operations (insert these rows, set these formulas), let Excel rewrite every dependent part and recalculate, then read the outputs back. That is the high-fidelity path for structural merges (9.1, problem 1) and the source of authoritative numbers (3.5).

Distribution inside a firm is by centralized deployment from the Microsoft 365 admin center, which requires licensed Microsoft 365 plans, users in Entra ID and Exchange Online mailboxes, and is not available for on-premises directories ([Microsoft 365 admin docs](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/centralized-deployment-of-add-ins)). In practice that means an IT approval step at every customer.

Estimated cost: 6 to 10 weeks for a solid first version across Excel and Word, most of it in authentication, the review UI in a narrow pane, and platform differences.

### 7.4 A desktop sync client of our own

Modern operating systems expect cloud storage to integrate through specific APIs: the Cloud Files API on Windows, which "handles tasks such as creating and managing placeholder files and directories" ([Microsoft](https://learn.microsoft.com/en-us/windows/win32/cfapi/cloud-files-api-portal)), and the File Provider framework on macOS ([Apple](https://developer.apple.com/documentation/fileprovider/nsfileproviderreplicatedextension); page title only, the body did not load). Building, signing, updating and supporting such a client across both systems, with Office's locking behaviour on top, is a product in its own right: Dropbox describes a multi-year rewrite of its sync engine ([Dropbox](https://dropbox.tech/infrastructure/rewriting-the-heart-of-our-sync-engine)), and Box called its desktop drive a monumental effort ([Box](https://blog.box.com/box-drive-how-we-made-all-box-available-desktop)). **Do not build one.** Space is that product; the add-in covers the gap.

### 7.5 SharePoint and OneDrive through Microsoft Graph

This is where the customers' files actually live.

- **History for free.** Graph lists and restores a file's versions ([list versions](https://learn.microsoft.com/en-us/graph/api/driveitem-list-versions), [restore](https://learn.microsoft.com/en-us/graph/api/driveitemversion-restore)). Existing SharePoint version history can be imported as checkpoints, so a project starts with its past already in place. It cannot be the system of record: history is governed by tenant policy (500 major versions by default, with automatic thinning of older ones), so every version must be copied into our store ([version limits](https://learn.microsoft.com/en-us/sharepoint/set-default-org-version-limits)).
- **Change detection.** Delta queries "track changes in a driveItem and its children over time" ([delta](https://learn.microsoft.com/en-us/graph/api/driveitem-delta)); change-notification subscriptions on drive items last at most 42,300 minutes, just under 30 days, and must be renewed ([subscription](https://learn.microsoft.com/en-us/graph/api/resources/subscription)).
- **Publishing a merge.** Check-out exists "to prevent others from editing the document" ([checkout](https://learn.microsoft.com/en-us/graph/api/driveitem-checkout)); use it around the upload of a merged file, and upload through a session with an `if-match` on the eTag captured when the branch was cut, so that a concurrent change returns 412 instead of being overwritten ([upload session](https://learn.microsoft.com/en-us/graph/api/driveitem-createuploadsession?view=graph-rest-1.0)). There is no lock-state API; a locked file surfaces as `423` on write. A file that people have open with AutoSave is a moving target, so "Master lives in SharePoint" needs a policy: either Master is read-only there and only the service writes, or the service treats every live edit as an implicit working copy.
- **Least privilege.** `Sites.Selected` lets an administrator grant the app access to named sites rather than the whole tenant ([overview](https://learn.microsoft.com/en-us/graph/permissions-selected-overview)). Regulated customers will insist on it.
- **Recalculation** through Graph needs a signed-in user's token (3.5).

Estimated cost: 6 to 10 weeks, plus a security review and admin consent at each customer.

### 7.6 Editing in the browser (WOPI)

To open branch files in Office for the web from our own storage, the service would have to be a WOPI host, which requires being "a member of the Microsoft 365 - Cloud Storage Partner Program", a programme for storage vendors that is reviewed case by case; co-authoring from third-party storage sits in a further paid "Plus" tier ([Microsoft](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/online/), [Plus](https://learn.microsoft.com/en-us/microsoft-365/cloud-storage-partner-program/plus/overview)). That is a partnership process, not an engineering task. The alternatives are to embed ONLYOFFICE or Collabora (5.5), or to place the branch file in the customer's own SharePoint and link to Office there. None of this is needed for the MVP.

### 7.7 Google Sheets and Docs

Technically the friendliest target: the API returns structured cells (`includeGridData`) and formulas as text (`valueRenderOption=FORMULA`, "Values will not be calculated. The reply will include the formulas") ([spreadsheets.get](https://developers.google.com/workspace/sheets/api/reference/rest/v4/spreadsheets/get), [ValueRenderOption](https://developers.google.com/workspace/sheets/api/reference/rest/v4/ValueRenderOption)). A branch is a copy of the spreadsheet, a merge is a batch update, and Google recalculates. Two cautions: Drive "automatically deletes older revisions" unless they are marked keep-forever, so history must be copied out ([revisions](https://developers.google.com/workspace/drive/api/guides/manage-revisions)); and apps using restricted Drive scopes "must undergo an annual security assessment" ([Google](https://support.google.com/cloud/answer/13465431)). One recent change helps documents: since 30 September 2026 the Docs API can write suggestions and accept or reject them, so a change request could land in a Google Doc as native suggestions ([release notes](https://developers.google.com/workspace/docs/release-notes)); Sheets has no equivalent. The target customers are Excel firms, so this is a later phase.

### 7.8 Order

| Order | Surface | Why |
|---|---|---|
| 1 | Web app + commit-id stamping | Already there; makes stray copies mergeable |
| 2 | Space drive on macOS and Linux | Cheapest "just save" experience; proves the fork-per-working-copy design |
| 3 | Excel and Word add-ins | Covers Windows desktops; puts Excel in the loop for structural merges and verified numbers |
| 4 | Space drive on Windows, when available | The low-friction default for banks |
| 5 | SharePoint/OneDrive connector | Meets enterprise customers where their files are |
| 6 | Google, browser editing | Demand-driven |
## 8. Checks and pipelines on boat-style VMs

### 8.1 What boat provides

From the public documentation, read on 2026-11-26:

- **A full VM per sandbox.** "Each sandbox is its own virtual machine, with its own kernel, disk and IP address" ([security](https://docs.boat.dev/security.md)). Ubuntu 24.04, root, systemd, Docker, `/dev/kvm` passed through; no GPU ([machines](https://docs.boat.dev/machines.md), [virtualization](https://docs.boat.dev/machines/virtualization.md)). The hypervisor is not named. Hosts are physical machines dedicated to boat, in Germany, Finland and France; "Snapshot copies can be stored outside the EU" ([compliance](https://docs.boat.dev/compliance.md)).
- **Price and size.** Per-second billing: 2 vCPU / 4 GB at $0.018 per hour up to 16 vCPU / 32 GB at $0.20 per hour ([docs index](https://docs.boat.dev/llms.txt)). A one-minute check on the small size costs about $0.0003.
- **Lifecycle.** Resume, fork and deploy are "ready in a few seconds". A fork copies the disk from the newest background snapshot (taken each minute); saved snapshots act as templates ([resume and fork](https://docs.boat.dev/snapshots/resume-and-fork.md)). `boat run --from <snapshot> --push . -- <command>` creates a sandbox, copies a folder in, runs, reports the cost and deletes it.
- **Network policy enforced outside the guest.** Outbound `open`, `deny` or `allow` (up to 100 domains or CIDRs), "enforced on the host, outside the sandbox, also against root". Inbound `boat-only`: "the host drops every connection that does not come from boat" ([outbound](https://docs.boat.dev/network-policy/outbound.md), [inbound](https://docs.boat.dev/network-policy/inbound.md)).
- **Untrusted-code settings.** An environment marked safe for third parties "gets no variables and no secret files". An AI credentials proxy gives the sandbox placeholder keys and swaps in the real one "only in the Authorization or x-api-key header" (security page).
- **Control surface.** REST API, Python and TypeScript SDKs, CLI; commands with a 30 s default and 600 s maximum timeout, or detached with a stream; signed upload and download URLs; webhooks for sandbox state ([webhooks](https://docs.boat.dev/webhooks.md)).
- **Limits.** 100 concurrent sandboxes and 12 starts per minute on the $20 plan, rising to 2,000 and 90 on the $2,000 plan; above the cap, starts fail: "boat never queues a start" ([limits](https://docs.boat.dev/limits.md)).
- **Compliance.** SOC 2 "In progress". The privacy policy states encryption in transit only and names OVH and Hetzner as infrastructure hosts ([privacy](https://boat.dev/privacy)). No ISO 27001 statement, default data-processing agreement, audit-log feature or SLA was found. A zero-data-retention setting deletes a sandbox's data when it stops ([docs](https://docs.boat.dev/data-retention/zero-data-retention.md)).
- **Maturity.** boat is a young service: its Y Combinator listing gives a Fall 2026 batch and a team of three ([YC](https://www.ycombinator.com/companies/boat)). Regulated buyers will ask about this in vendor due diligence, for boat and for anything built on it.
- **CI already exists as a pattern.** A GitHub Actions integration gives a fresh sandbox per job, deleted when the job ends ([CI](https://docs.boat.dev/ci.md)).
- **Windows.** No Windows guests. Windows applications run under Wine ([Windows apps](https://docs.boat.dev/windows-apps.md)). Real Excel is not available in this compute layer, and Microsoft would not support it there anyway (3.5).

This is a good fit for the job. A VM per run with its own kernel is the same isolation model hosted CI uses, and host-enforced egress denial is the control that matters most when the workload is someone's deal model.

### 8.2 Isolation model for a run

One run, one VM, then delete.

1. Start from a saved snapshot that already contains the engine, LibreOffice, IronCalc and the runner. Nothing is installed at run time.
2. Environment marked safe for third parties; outbound `deny`; inbound `boat-only`.
3. Inputs arrive read-only: either signed download URLs for the exact blobs, or a Space drive forked at the commit and mounted with a `read` key (6.6). The VM never holds a write key to anything.
4. The runner executes the check and writes a result file: status, annotations anchored to cell or paragraph identities, artefacts.
5. The service pulls results over the API, verifies their shape, stores them, and deletes the VM.

Because boat does not queue starts, the service needs its own queue with rate limiting and a small pool of pre-started VMs for interactive latency. Every stage that touches a customer file runs this way, including the product's own parser and merge engine: parsers are the attack surface (8.5).

Three trust tiers use the same mechanism with different settings:

| Tier | Code | Data | Network | Secrets |
|---|---|---|---|---|
| Built-in engine jobs (parse, diff, merge, recalculate, built-in checks) | Ours | Untrusted files | Deny | None |
| Customer-written checks | Untrusted | That customer's files only | Deny, or an allowlist the customer's admin approves | Customer-provided, injected per run |
| AI reviewer | Ours plus a model | Untrusted files | Allowlist: the model endpoint only | Model key via the credentials proxy |

### 8.3 What a check is

A check is a named, versioned command that receives the base, head and provisional merge result of a change request plus the structured diff, and returns pass, fail or neutral with annotations. Required checks gate acceptance; results are cached by (commit, check version).

Built-in checks worth shipping first, all computable from the diff and dependency graph: hard-coded value over a formula; new error values; inconsistent formula along a row or column; new or retargeted external link; new circular reference; hidden sheet or very-hidden sheet added; named check cells no longer zero; calculation mode or date system changed; output-impact table for named outputs; recalculation mismatch between cached values and the headless engine. For documents: defined terms used but not defined, broken cross-references, unresolved tracked changes or comments at sign-off, numbering gaps.

Custom checks are the "CI" of this product: a firm's own model-audit rules as Python against the cell model, run on every change request.

### 8.4 Headless recalculation in the sandbox

- IronCalc (and Formualizer if adopted) run as libraries inside the runner.
- LibreOffice runs as a subprocess with a fresh hardened profile per run: `OOXMLRecalcMode=0` so that it actually recalculates (3.5), and `DisableMacrosExecution`, `DisableActiveContent` and `BlockUntrustedRefererLinks` switched on, since all three default to off ([registry schema](https://github.com/LibreOffice/core/blob/master/officecfg/registry/schema/org/openoffice/Office/Common.xcs)). Add a hard timeout and a kill on hang. Read values out of its result; never return the file it writes.
- Patch it quickly. LibreOffice's advisory page lists dozens of advisories with 2026 identifiers, including local file read and server-side request forgery through Calc data links ([advisories](https://www.libreoffice.org/about-us/security/advisories/)). This is the main reason it runs only inside a no-network disposable VM, and a reason to treat it as a second opinion and a converter, not as the primary engine.
- With outbound denied, external links, `WEBSERVICE` and data connections simply fail to refresh, which is the correct behaviour: report them as "not refreshed", keep the cached values.
- Calibrate per workbook against Excel's cached values (3.5) and report coverage: "9,412 of 9,480 formula cells verified against Excel; 68 pending".

### 8.5 AI reviewers (later add-on)

The design question is containment, not capability.

- **Read-only snapshot.** The reviewer VM mounts a fork at the head commit with a `read` key, and receives the structured diff. It can call tools that query the cell model (value, formula, precedents, dependents, history).
- **One outbound route.** The allowlist contains the model endpoint only; the key stays outside the VM behind the credentials proxy.
- **One capability.** It can post comments on that change request through a token scoped to exactly that. It cannot approve, merge or write files. Suggested edits arrive as a separate working copy that a human must submit, the same way Ink & Switch's Patchwork treats bots as branch authors whose work is reviewed like anyone else's ([notebook](https://www.inkandswitch.com/patchwork/notebook/2024-version-control/)).
- **File content is hostile input.** A workbook can contain text written to manipulate a model. With no write keys, no network beyond the model and no authority beyond commenting, the worst outcome is a misleading comment, which is labelled as machine-generated.
- **Provider terms.** Regulated customers will require no training on their data, zero retention at the provider, and often a specific region or their own model endpoint. Make the endpoint a per-customer setting.

### 8.6 Threats specific to office files

| Threat | Control |
|---|---|
| Macros and auto-run code in `.xlsm` / `.docm` | Never execute. Extract VBA statically for diffing ([oletools](https://github.com/decalage2/oletools)). The stored source can differ from the compiled code that actually runs ("VBA stomping", [vbastomp.com](https://vbastomp.com/)), so flag any mismatch. Disable macros in LibreOffice |
| Zip bombs, path-traversal entry names, duplicate entry names | Limits on entry count, per-entry and total uncompressed size and compression ratio; reject `../` names ([zip slip](https://github.com/snyk/zip-slip-vulnerability)) and duplicate names, which different products read differently ([CVE-2025-31672](https://www.cve.org/CVERecord?id=CVE-2025-31672)) |
| XML entity expansion and external entities | Parsers with DTD and entity processing disabled ([OWASP](https://cheatsheetseries.owasp.org/cheatsheets/XML_External_Entity_Prevention_Cheat_Sheet.html)) |
| External references, DDE, `WEBSERVICE`, data connections, remote Word templates | Outbound denied; never resolve relationships marked external; surfaced as findings |
| Formula injection through exported reports (CSV) | Escape leading `=`, `+`, `-`, `@` in any CSV the product emits ([OWASP](https://owasp.org/www-community/attacks/CSV_Injection)); treat cell text, names and comments as untrusted in the web UI |
| Parser and converter vulnerabilities | Disposable VM per run, no secrets, no network |
| Credentials embedded in connection strings, Power Query or the data model | Flag on ingest; never display in diffs by default |
| Personal data in document metadata and old revisions | Show on ingest; offer scrubbing at export. History redaction is a known hard problem for version control of documents ([Upwelling](https://www.inkandswitch.com/upwelling/)) |

### 8.7 Logging

Every run records: input blob hashes, snapshot id, engine and check versions, command, exit code, duration, logs, output hash and the identity that triggered it. These go into the same append-only, hash-chained audit log as approvals and merges. With content-addressed inputs and a pinned snapshot, any check result can be reproduced later, which is what an auditor or a regulator will ask for.

### 8.8 What regulated firms will ask

| Requirement | What they ask for | Position today | Work needed |
|---|---|---|---|
| Independent assurance | SOC 2 Type II report, often ISO 27001, an annual penetration test, completed security questionnaires | boat: SOC 2 "in progress". Space: no public statement | The product needs its own SOC 2 covering both layers |
| Encryption | TLS in transit, encryption at rest, customer-managed keys for larger buyers | Not stated publicly for either layer | Document it; add envelope encryption with per-customer keys in the blob store |
| Identity | SAML single sign-on, provisioning (SCIM), role-based access, session controls | Space lists SSO/SAML on its enterprise tier | Buy (9.4) |
| Audit trail | Immutable log of who saw, changed, approved and exported what; export to the firm's monitoring | Not a feature of either layer | Build: hash-chained log (8.7) |
| Data residency | A named region for all copies, including backups and snapshots | boat: EU only, and snapshot copies may leave the EU. Space: placement does not move bytes; enterprise tier offers bring-your-own storage and private cloud | US and UK regions; a residency guarantee that covers snapshots; private deployment option |
| Retention and legal hold | Records kept for fixed periods and not deletable; holds that suspend deletion. Which rule applies depends on the customer. **Broker-dealers**: SEC Rule 17a-4, which since the 2022 amendments accepts either non-rewriteable storage or a complete time-stamped audit trail of every modification and deletion with the identity of the person ([Federal Register](https://www.federalregister.gov/documents/2022/11/03/2022-22670/electronic-recordkeeping-requirements-for-broker-dealers-security-based-swap-dealers-and-major), [eCFR](https://www.ecfr.gov/current/title-17/section-240.17a-4)); FINRA Rule 4511 sets six years where no period is specified ([FINRA](https://www.finra.org/rules-guidance/rulebooks/finra-rules/4511)). **Investment advisers**, which is what most private-equity and real-estate sponsors are: Rule 204-2, five years, with safeguards against loss or alteration but no such storage mandate ([eCFR](https://www.ecfr.gov/current/title-17/section-275.204-2)). **EU investment firms**: records must allow each key stage to be reconstituted and corrections to be ascertainable ([Delegated Regulation 2017/565](https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX:32017R0565)) | Append-only history exists in Space; no retention or hold controls documented | Retention policies per project and locked version; legal hold; provable deletion when allowed. An immutable, attributed version history is very close to the 17a-4 audit-trail alternative, which makes it a credible design target |
| Third-party risk | EU financial entities, including alternative fund managers, fall under the Digital Operational Resilience Act, in application since 17 January 2025. Article 30 prescribes contract terms: data and service locations, access to and return of data on termination, service levels, incident assistance, and for critical functions audit and inspection rights and tested exit plans ([Regulation (EU) 2022/2554](https://eur-lex.europa.eu/legal-content/EN/TXT/?uri=CELEX:32022R2554)). UK firms follow the PRA's outsourcing statement ([SS2/21](https://www.bankofengland.co.uk/prudential-regulation/publication/2021/march/outsourcing-and-third-party-risk-management-ss)) | | Contract pack, exit plan (full export of files and history in open formats), subprocessor list |
| Model governance | Banks manage models under supervisory model-risk guidance: in the US, SR 26-2, which replaced SR 11-7 in April 2026 ([Federal Reserve](https://www.federalreserve.gov/supervisionreg/srletters/SR2602.htm)). Change control, review evidence and reproducibility are what such frameworks ask for | | The audit log, locked versions and reproducible checks are the evidence; how far the guidance reaches spreadsheet models was not verified |
| Information barriers | Deal teams must not see each other's projects; access reviews; sometimes per-deal encryption keys | | Project-level isolation by construction (separate drives and keys per project) |
| AI controls | No training on customer data, zero retention, human approval of anything an AI proposes, the ability to turn AI off | boat's proxy keeps model keys out of the sandbox | AI off by default; per-customer endpoint |
| Deployment | Single-tenant, the customer's own cloud account, or on-premises for the largest banks | Space lists on-premises and private cloud for enterprise | Keep the architecture to Postgres + S3 API + VMs so that it can be relocated |

This table is a checklist of expectations, not legal advice; which rules apply depends on the customer's licences and jurisdiction.
## 9. Hardest problems, MVP architecture, phased plan, build versus buy

### 9.1 The hardest unsolved problems

Ranked by how likely each is to hurt, with the mitigation this report recommends.

**1. Writing a structurally merged workbook without breaking it.** Changing a cell's value in the file is easy and safe. Inserting or deleting a row is not: every part that stores an address must be rewritten consistently. That means formulas on every sheet, defined names, merged cells, conditional formats (including the `x14` extension copies), data validations, hyperlinks, autofilters, table ranges, pivot source ranges and pivot locations, chart series formulas, drawing anchors, comment anchors, sparklines, print areas, protected ranges and form controls. One missed part produces a workbook that opens and is quietly wrong. Addresses hard-coded inside VBA, or in other workbooks that link to this one, cannot be fixed at all.
- *Tier the capability.* Cell-only merges are patched into the file directly. Structural merges are automatic only on sheets whose features are all on a supported list; otherwise the merge stops and says why.
- *Replay through Excel.* Express the merge as an operation script (insert rows here, set these formulas) and run it through Office.js in the reviewer's Excel, or through the Microsoft Graph workbook API, so that Excel performs the insert and rewrites everything itself. This is the high-fidelity path and it also yields a real Excel recalculation.
- *Self-check every merge.* After writing M, re-diff: diff(O→M) must equal theirs' change set and diff(T→M) must equal ours', after mapping. Any residue means the writer dropped or invented something. This invariant is cheap and catches most writer bugs.

**2. Trustworthy numbers after a merge, without Excel.** No headless engine reproduces Excel exactly (3.5), the compute layer is Linux-only, and Microsoft does not support server-side automation of Office. Yet "what does the IRR become" is the first question a reviewer asks, and the semantic conflicts W1 to W5 all depend on recalculation.
- *Calibrate the engine per workbook.* Ours and theirs were saved by Excel, so their cached values are Excel's own answers. Recalculate each with the headless engine and compare: wherever the engine reproduces Excel on both inputs, trust it on the merged result; cells downstream of anything it cannot reproduce are labelled "not verified until opened in Excel".
- *Close the loop in Excel.* When the merged file is first opened in Excel, the add-in reads the key outputs back and records them against the merge as the authoritative values.

**3. Row identity is a heuristic.** `.xlsx` has no stable row ids. Alignment is inference, and it will sometimes be wrong: sorted data, moved blocks, repeated rows. A wrong alignment shows a believable but false diff, which destroys trust faster than a crash. History features (who last changed this cell) chain alignments across many versions, so errors compound.
- Show the alignment decisions ("row 14 is new") and let a reviewer correct them; persist the correction.
- Prefer keys where they exist (Excel tables, a label column).
- Run the self-check from problem 1; a wrong alignment usually leaves residue.

**4. Word documents that are already redlines.** In a negotiation the base document itself carries unresolved tracked changes from the other side. Comparing accepted views throws that state away; preserving it means merging *sets of revisions*, which only Version Story (its "Track" feature) and Docxodus (`PreserveInputRevisions`) claim to address. Clause numbering and cross-references add a second layer: the visible numbers are computed, so a merged document can be textually right and still point at the wrong clause until Word updates its fields.

**5. Sitting between the user and Save.** Files are locked while open, AutoSave and co-authoring write continuously to SharePoint, and people email copies. If creating a branch is harder than "Save As v7_final", nobody will.
- *Retroactive branching.* Stamp every file the system hands out with its commit id in a custom document property. Any stray copy that comes back can then be placed exactly: it is a branch from that commit. Without the stamp, find the nearest ancestor by part-hash similarity.
- The mounted Space drive and the Office add-in (section 7) remove the upload step.

**6. Scale.** Large models reach hundreds of megabytes of XML. The benchmark in 2.4 shows a 1,000× spread between a raw scan and a convenient library. The production engine needs a streaming parser and a compact columnar cell model, in Rust or similar, with results cached per part hash.

**7. Opaque content.** Charts, pivot tables, Power Query and VBA can be detected as changed and, for VBA, shown as a text diff, but not merged. In banks a great deal of logic lives in VBA and Power Query.

**8. Hostile files.** Every parser, converter and engine runs on files that may be malicious (section 8).

### 9.2 Recommended MVP architecture

```
 Excel / Word (desktop)                     Browser
   |  save to mounted Space drive             |  review UI: grid diff, redline,
   |  or task-pane add-in "Checkpoint"        |  conflict resolver, approvals
   v                                          v
 +-------------------------- API service (TypeScript) ---------------------------+
 |  projects, change requests, reviews, comments, approvals, policies, audit log |
 +----+--------------------+--------------------------+--------------------------+
      |                    |                          |
      v                    v                          v
 Metadata DB          Object store                Job queue
 (Postgres):          (Space, S3 API):               |
 commits, refs,       immutable blobs by             v
 change requests,     SHA-256: original files,   Sandbox VMs (boat), no network:
 anchors, checks,     unzipped parts,             - parse to cell / block model
 hash-chained         derived models,             - diff, merge, write-back, self-check
 audit log            redlines, reports           - recalculation (IronCalc, LibreOffice)
                                                  - checks; later custom checks, AI review
```

Principles:

1. **Git's data model, not git.** Immutable content-addressed snapshots, a commit graph with parents, branches as movable refs updated by compare-and-swap, merge bases by lowest common ancestor. Implemented on Postgres plus an object store rather than on git itself (section 6).
2. **The original bytes are the record.** Every checkpoint stores the exact uploaded file and its hash. Parts, cell models and diffs are derived, cached and reproducible.
3. **One engine, pure and versioned.** Diff and merge are deterministic functions of (base, ours, theirs, engine version, decisions). Store the decisions; a merge can then be replayed and audited.
4. **Every file touch happens in a sandbox.** The API service never parses customer files.
5. **Anchors are identities.** Comments, approvals and check results attach to (sheet id, row id, column id) or to a paragraph anchor, and are carried forward through alignments.
6. **Excel and Word stay the editors.** The product does not embed a spreadsheet or document editor in the MVP.

### 9.3 Phased build plan

| Phase | Scope | Exit test |
|---|---|---|
| 0. POC (now) | Local app: xlsx and docx diff, three-way merge, change requests, review, conflict resolution | A scripted demo on sample files |
| 1. Excel MVP, 10 to 14 weeks | Hosted service. Upload or Space drive ingest. Checkpoints, working copies, change requests, cell-anchored comments, approvals, audit log. Diff with all categories of section 2. Merge for cell-only changes and for row/column insert and delete on supported sheets. Conflicts C1 to C6, C8, warnings W1, W3, W4. Lossless patch write-back with self-check. Output-impact table from cached values. Commit-id stamping | Ten real customer models round-trip through diff, merge and Excel with no repair dialog and a clean self-check |
| 2. Word and add-ins, 8 to 12 weeks | Document diff and redline export, two-level prose merge with overlapping-change list. Office task-pane add-ins for Excel and Word (checkpoint, submit, jump to change, see comments). Built-in checks v1 (hard-codes, new errors, inconsistent fill, external links, check cells). Headless recalculation with per-workbook calibration | A contract negotiated through three rounds; a model signed off with checks green |
| 3. Pipelines and governance, 10 to 14 weeks | Custom checks in sandbox VMs. Range and sheet owners with required approvals. Protected master. Structural merge via replay through Excel. SharePoint/OneDrive connector. AI reviewer as an optional check | A firm-specific check pack runs on every change request |
| 4. Enterprise | SSO and provisioning, customer-managed keys, regional data residency, retention and legal hold, private deployment, information barriers. Google Sheets, `.pptx` | A regulated customer's security review passes |

### 9.4 Build versus buy

| Component | Call | Why |
|---|---|---|
| xlsx parser, cell model, package patcher | **Build** | This is the product. No library both reads everything and writes back losslessly (section 5) |
| Spreadsheet diff, alignment, merge, conflict detection | **Build** | Core IP; no open-source or commercial engine does three-way merge of workbooks (sections 2.1, 3.4) |
| Formula tokeniser and reference rewriting | **Adopt** `@borgar/fx` (MIT) now; port with the engine later | Small, tested here, correct on the awkward reference forms |
| Recalculation engine | **Adopt** IronCalc (MIT/Apache-2.0) as primary, LibreOffice headless as cross-check. Do not build one | An Excel-compatible engine is a multi-year project; HyperFormula's GPL needs a commercial licence in a closed product |
| Real Excel recalculation | **Integrate**: add-in read-back first, Microsoft Graph workbook sessions for customers on Microsoft 365 | Only Excel is Excel |
| Grid diff viewer | **Build** a thin read-only virtualised viewer (or Glide Data Grid, MIT) | Editing is not needed; editor suites bring licence and weight |
| docx block/word diff model and review UI | **Build** | Anchors and categories must match the rest of the product |
| docx redline writer and N-way consolidation | **Adopt** Docxodus (MIT), pinned; fallback `@usejunior/docx-compare` (Apache-2.0) | Tested here; writing conformant tracked changes with moves is a long tail |
| docx visual rendering | **Adopt** `docx-preview` in the browser and LibreOffice-to-PDF in a sandbox | Word-faithful rendering is not buildable |
| In-browser editing of files | **Do not build or buy** in the MVP | Word and Excel are the editors; ONLYOFFICE (AGPL) or Collabora (MPL) can be added later through WOPI |
| Object storage, branching primitives, desktop drive | **Own product**: Space | Section 6 |
| Sandboxed compute | **Own product**: boat | Section 8 |
| Metadata database | **Buy** managed Postgres | |
| Identity: SSO, provisioning, audit export | **Buy** (WorkOS, Auth0 or similar) | Undifferentiated and required by every enterprise buyer |
| Desktop sync client | **Do not build** | A sync client is a product in itself (section 7); use Space's drive and the add-in |
| Commercial document comparers (Aspose, Litera, Draftable) | **Do not buy** for the MVP | Two-way only; none merges |
## Appendix A: what was run

All on 2026-11-26, Node 22.23, macOS. Code for the first two rows is in `docs/research/technical-architecture-prototype/`.

| Test | Packages | Result |
|---|---|---|
| Two-way sheet diff on a 12-month toy P&L: row inserted, column inserted, 2 inputs changed, 1 formula changed, 1 global assumption changed | `@borgar/fx` 5.1.4, `diff` 9.0.0; HyperFormula 3.5.0 to simulate Excel's edits | Exactly 1 row and 1 column insertion, 2 input changes, 1 formula change, 9 auto-adjusted, 73 recalculated-only. No false formula changes |
| Three-way merge by identity references | plus `node-diff3` 4.0.0 | Clean case identical in formulas, constants and recalculated values to sequential editing. Detected: same cell both sides; delete vs modify; dangling reference; insert/insert order |
| Formula translation and tokenising | `@borgar/fx` 5.1.4 (MIT) | `translateFormulaToR1C1` correct on sheet-qualified, whole-column, structured, external and prefixed references |
| Shared formulas | `xlsx` 0.20.3, `exceljs` 4.4.0 | SheetJS expands them per cell; ExcelJS exposes `{sharedFormula}` and a translated `formula` getter |
| Row insert in ExcelJS | `exceljs` 4.4.0 | `spliceRows` moved the cell and the defined name; the formula text `SUM(A1:A10)` was not rewritten |
| Lossless patch: expand a shared group, change a constant and a formula, add an inline string, drop cached values, set `fullCalcOnLoad` | `fflate` 0.8.3, `fast-xml-parser` 5.12.1 | Only `sheet1.xml` and `workbook.xml` differ. Re-read correctly by ExcelJS and IronCalc; IronCalc and HyperFormula recalculated the expected values. **Not opened in Excel itself** |
| Formula cells without cached values | `xlsx` 0.20.3 | Dropped on read unless `sheetStubs:true` |
| Parse time, 2 million cells (100,000 × 20, half formulas; 17.6 MB file, 89 MB sheet XML) | | `fflate` unzip 0.8 s; regex cell scan +0.8 s; SheetJS 14.5 s; `fast-xml-parser` order-preserving 159 s; ExcelJS 1,137 s |
| HyperFormula coverage | `hyperformula` 3.5.0 (GPL key) | 423 functions; missing `INDIRECT`, `LET`, `LAMBDA`, `XMATCH`, `AGGREGATE`, `CELL`, `GETPIVOTDATA`, `TAKE`, `TEXTSPLIT`; structured and spill references are parse errors; `addRows` rewrites references across sheets and in named expressions; precedents and dependents API works |
| IronCalc | `@ironcalc/nodejs` 0.9.1 | Loaded xlsx, recalculated, `insertRows` rewrote a range; `XLOOKUP`, `LET`, `LAMBDA`, `INDIRECT`, `OFFSET`, `FILTER`, `SUMIFS`, `XNPV`, `IRR`, `PMT`, `YEARFRAC` evaluated; `AGGREGATE` gave `#NAME?`; a defined name was not shifted by `insertRows`; saved xlsx |
| docx two-way compare, generated five-clause contract | `docxodus` 17.0.0 (WASM), `@usejunior/docx-compare` 0.26 | Both produced `w:ins`, `w:del`, `w:moveFrom`, `w:moveTo` |
| docx three-way consolidation | `docxodus` 17.0.0 | Composed non-overlapping edits in one paragraph, carried a move and an added clause, reported the one true overlap with both variants. First conflicts call took 29 s under WASM. **Output not opened in Word** |

## Appendix B: not verified

- **Excel and Word were never in the loop.** No file produced here was opened in Excel or Word. "No repair dialog" and "tracked changes display correctly" remain to be tested on real installations, and that should be the first acceptance test of the MVP.
- Whether a stale `calcChain.xml` triggers Excel's repair dialog (the advice to delete it is sourced; the failure mode is not).
- Excel's renumbering of shared strings and style indices on each save: widely observed, no primary source found.
- Typical and maximum sizes of real financial models.
- How Microsoft Spreadsheet Compare, xltrail and xlCompare align inserted rows; xlgit's real-world correctness.
- Whether current desktop Word keeps `w14:paraId` stable for untouched paragraphs.
- Docxodus and `@usejunior/docx-compare` on long real contracts with numbering, cross-references, footnotes and existing tracked changes.
- IronCalc's accuracy against Excel on real models, and what its xlsx writer preserves. Formualizer was not run.
- How a Space mount behaves when Office saves through a temporary file and rename; Space on Windows; whether Space version ids are retained indefinitely.
- boat's hypervisor; boot time in numbers; LibreOffice on boat (it should install on Ubuntu but was not tried).
- Simul Docs' current status and Version Story's algorithm: both read from search snippets or marketing pages only.
- Adjacent spreadsheet products (Equals, Rows, Quadratic, Coda, Macabacus, Datarails, Vena, Arixcel and others) were not researched for branching or merge features; the market-landscape report covers them.
- How far bank model-risk guidance (SR 26-2) reaches spreadsheet models.
- The shared web-search allowance for this session ran out before the end, so a few late claims were checked by fetching known primary pages only.
