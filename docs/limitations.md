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

The engine has one reader of an uploaded file
([`src/engine/common/archive.ts`](../src/engine/common/archive.ts)). It reads the archive's directory
once, inflates every part once with a cap at the size it declares and checks its checksum, and scans
every XML part once ([`xml-scan.ts`](../src/engine/common/xml-scan.ts)), counting what the file
declares as it goes. No parser is ever given the uploaded bytes: ExcelJS, the document reader and the
writers get only the parts this reader verified. A file is refused, with a message naming the limit
or the problem, when it goes past one of these limits:

| Limit (default)                                      | Counts                                                                                                |
| ---------------------------------------------------- | ----------------------------------------------------------------------------------------------------- |
| `zipEntries` (10,000)                                | parts in the archive                                                                                  |
| `uncompressedBytes` (128 MB), `partBytes` (64 MB)    | the size of all parts, and of the largest, unpacked                                                   |
| `elements` (2,000,000), `depth` (256)                | XML elements in all parts together, and how deep they nest                                            |
| `text` (32,000,000)                                  | characters of text in the model: values, displayed text and formulas of every cell, a document's text |
| `sheets` (500), `cells` (750,000)                    | sheets, and cells, counting every cell of a merged range, a data validation range and a named range   |
| `rows` (1,048,576), `columns` (524,288)              | the last row and the last column of each sheet, added over the sheets                                 |
| `mergedRanges` (10,000)                              | merged ranges in a workbook                                                                           |
| `stringLength` (32,767), `formatLength` (255)        | one text and one number format; these are Excel's own maxima                                          |
| `documentElements` (600,000), `paragraphs` (100,000) | XML elements in a document's text part, and its paragraphs                                            |

Each limit bounds something the parsers allocate or loop over. ExcelJS creates an object for every
cell of a merged range, a data validation range and a named range, so a single
`<mergeCell ref="A1:J1000000"/>` would otherwise cost it gigabytes; it creates a row object for every
row element and a column object for every column up to the last one used; and it checks every merged
range against all the others in its sheet. The defaults are set so that no file they accept makes one
read grow by more than about 1.5 GB of memory or take more than 30 seconds; the files built to cost
the most are in [`benchmarks/engine/limits.ts`](../benchmarks/engine/limits.ts) and their numbers in
[`benchmarks/engine/RESULTS.md`](../benchmarks/engine/RESULTS.md). Writing a merge loads up to four
workbooks at once, so a merge can use several times what one read does.

Counting fails closed. A cell reference, range or column bound must be written the way Excel writes
it (upper-case letters, digits without leading zeros, within the sheet); a defined name must be plain
text. Anything else is refused rather than guessed at. Defined names are counted with ExcelJS's own
reading of them. Whole-column and whole-row names are not expanded and not counted.

Whatever the limits, a file is also refused when its zip directory is inconsistent (an end record
that does not sit right after the directory, counts that disagree, a local header that disagrees with
the directory), when a part's name could be read two ways (outside the archive, a `.` or empty
segment, a backslash, a control character, two names alike but for case, a non-ASCII name not marked
UTF-8, a second Unicode name), when parts overlap or a part unpacks to more than it declares (the
constructions zip bombs use), when it is encrypted, split, ZIP64 or compressed with a method Office
does not use, or when it is damaged. An XML part must be the plain XML Office writes: UTF-8, no
document type declaration, no entities beyond XML's five, attribute values quoted with `<` and `>`
escaped, every row and cell giving its reference. Files from other programs that write XML another
way are refused, not misread. Archives inside a file (such as embedded workbooks) are never opened,
so a nested bomb or a quine stays inert. There is no limit on how much a file compresses: Office
files with large blank images compress a thousand times, and the size limits stop a zip bomb
whatever its ratio.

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

## What stamps and signed evidence prove

A downloaded copy is stamped with the version it came from in custom document properties, with an
HMAC-SHA256 of the stamp under the instance's secret. A stamp that still matches it was written by this
instance and has not been edited; one that does not is shown as unverified. Anyone can still remove a
stamp, and some programs drop unknown properties on save; a copy without a stamp is placed by content
similarity, and the app says it is a guess. The stamp says where a copy came from, not what is in it:
the copy itself is expected to have been edited.

An evidence pack identifies every file by SHA-256 and is signed with the instance's Ed25519 key over
its canonical JSON (RFC 8785), so anyone with the instance's public key can check, offline, that it
has not changed since. The signature shows which instance signed and that nothing changed after; it is
not timestamped by a third party, so it does not prove when the pack was made, and it is only as
trustworthy as the instance's private key.

## Checks are a fixed set

Five checks are built in (three for workbooks, two for documents) and run in the server process. There
is no way to add a check without changing the code. The remote runner and the streaming file store in
`src/server/checks` and `src/server/storage` are unconnected stubs that show where those would go.

## The browser suite runs locally only

`npm run e2e` drives the app in a local Google Chrome and has been run on macOS only. It is not part of
CI, because it has not been tried on a hosted runner.
