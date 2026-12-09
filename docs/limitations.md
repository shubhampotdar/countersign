# Limitations

This is a proof of concept. The list below is what a reviewer should know before trusting it with
real files, roughly in order of how much it matters.

## Files have not been opened in Excel or Word

Neither Microsoft Office nor LibreOffice was available where this was built, so no file the app wrote
(a merge, a browser edit, a stamped download, a Word redline) has been opened in them. Written files
were checked by reading them back with ExcelJS, JSZip and the app's own parsers, by comparing package
parts byte for byte with their sources, and by the merge self-check. Those checks show the files are
well-formed and contain the intended changes; they do not show that Excel or Word display them as
intended.

## Recalculation is HyperFormula, not Excel

Recalculated values (the "recalculated" cells in a diff, the key outputs after a merge, the values
written into merged files) come from [HyperFormula](https://hyperformula.handsontable.com/), an
independent implementation of Excel's formula language. It does not cover every Excel function, and
where it does, results can differ from Excel's in edge cases. Every written workbook is marked
`fullCalcOnLoad`, so Excel recalculates on open and shows its own numbers, but the diff and the
impact panel show HyperFormula's.

HyperFormula is licensed under GPLv3 (or a commercial licence). Distributing this app, or a product
built on it, means complying with the GPL or buying that licence.

## What is compared

Workbooks: cell values, formulas, number formats, a fingerprint of each cell's visual style (font,
fill, border, alignment), rows, columns and sheets. Charts, pivot tables, defined names, data
validation, conditional formats and cell comments are not compared. Charts and other parts are kept
when a merge is written by patching Main's file; they can be lost when the patch writer cannot be used
and the file is rebuilt with ExcelJS: when sheets are added, removed, renamed or reordered, when
columns are inserted or deleted, or when rows move on a sheet that has Excel tables, cell comments,
sparklines, embedded objects, form controls, extended conditional formats or data validation, or that
feeds a pivot table (`UNSHIFTED_FEATURES` in `src/engine/xlsx/patch.ts`). The change request
page warns before merging when a rebuild will be used.

Documents: the visible text of each paragraph and table in the body, paragraph styles and simple run
formatting (bold, italic, underline). Headers, footers, footnotes, comments, images and section
properties are not compared. Tracked changes already in an uploaded document are read as if
accepted.

Only `.xlsx`, `.xlsm` and `.docx` are accepted. Macros in an `.xlsm` are not compared; the patch
writer keeps them, a rebuild does not. Old binary files (`.xls`, `.doc`), binary workbooks (`.xlsb`)
and password-protected files are refused at upload.

## Files the engine refuses

Every file is checked before any parser sees it ([`src/engine/common/archive.ts`](../src/engine/common/archive.ts)):
the archive's directory against the limits (how many parts, how big they say they are, how much the
file expands), then every part inflated once with a cap at the size it declares, and its checksum
verified. A file is refused, with a message naming the limit or the problem, when:

| Limit (default)                                             | Counts                                                                                     |
| ----------------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| `zipEntries` (10,000)                                       | parts in the archive                                                                       |
| `uncompressedBytes` (512 MB), `partBytes` (128 MB)          | the size of all parts, and of the largest, unpacked                                        |
| `compressionRatio` (100)                                    | unpacked size per byte of the file; Office files are 3 to 20, zip bombs a thousand or more |
| `sheets` (500), `cells` (1,000,000), `paragraphs` (100,000) | what a workbook or document declares                                                       |

The cell count includes every cell of a merged range, a data validation range and a named range,
because the workbook reader (ExcelJS) creates each one: a single `<mergeCell ref="A1:J1000000"/>`
would otherwise cost it gigabytes. Whole-column and whole-row names are not expanded and not counted.
A workbook at the cell limit takes about 1 GB of memory to read.

Whatever the limits, a file is also refused when a part's name points outside the archive or repeats
another's, when parts overlap or a part unpacks to more than it declares (the constructions zip
bombs use), when an XML part has a document type declaration, when it is encrypted, split, ZIP64 or
compressed with a method Office does not use, or when it is damaged. Archives inside a file (such as
embedded workbooks) are never opened, so a nested bomb or a quine stays inert.

## Alignment is a heuristic

Which row of the old sheet is which row of the new one, and which paragraph is which, is inferred
from content ([how the diff works](how-the-diff-works.md) explains how). It is right for the edits
people usually make (rows and columns inserted or deleted, formulas changed, paragraphs edited or
moved), and the seeded change requests exercise each kind. It can pair rows wrongly when a table is
sorted, or when many similar rows change at once; the diff then lists more or different changes than
were made. A changed cell is not hidden by a wrong pairing, because every cell of the new sheet is
either compared with a cell of the old one or reported as inserted. Rows moved within a sheet are
shown as deleted and inserted.

## Merges are cell by cell and paragraph by paragraph

Two changes conflict only when both sides change the same cell (or the same paragraph), or one side
changes what the other deleted. Changes to different cells merge without a conflict even when they
interact through formulas; the merge screen shows those interactions and the key outputs both sides
feed, but does not block on them.

## No accounts, no permissions

There is no sign-in. The web app sends the person chosen in its menu as a request header, and the
server acts as that person. Anyone who can reach the server can act as anyone. The approval rules
(author cannot approve, a named approver for large moves) are enforced against that header.

## One process, files in memory

The server is a single Node.js process with SQLite and an in-memory cache of parsed files. It does not
scale horizontally, and two server processes on the same data folder would each keep their own cache.
Each upload is held in memory while it is parsed, which bounds file size (uploads over 100 MB are
refused). The database schema is not migrated: a database from an older layout is refused with a
message to run `npm run reset`.

## Stamps and evidence are not signatures

A downloaded copy is stamped with the version it came from in a custom document property. Anyone can
remove or edit it, and some programs drop unknown properties on save; a copy without a stamp is placed
by content similarity, and the app says it is a guess. The evidence pack identifies every file by
SHA-256, so it can be checked against the files, but it is not signed or timestamped by a third party.

## Checks are a fixed set

Five checks are built in (three for workbooks, two for documents) and run in the server process. There
is no way to add a check without changing the code. The remote runner and the streaming file store in
`src/server/checks` and `src/server/storage` are unconnected stubs that show where those would go.

## The browser suite runs locally only

`npm run e2e` drives the app in a local Google Chrome and has been run on macOS only. It is not part of
CI, because it has not been tried on a hosted runner.
