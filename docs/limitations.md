# Limitations

This is a proof of concept. The list below is what a reviewer should know before trusting it with
real files, roughly in order of how much it matters.

## Written files have not been opened in Excel or Word

Neither Microsoft Office nor LibreOffice was available where this was built, so no file the app wrote
(a merge, a browser edit, a stamped download, a Word redline) has been opened in them. Written files
were checked by reading them back with ExcelJS, JSZip and the app's own parsers, by comparing package
parts byte for byte with their sources, and by the merge self-check. Those checks show the files are
well-formed and contain the intended changes; they do not show that Excel or Word display them as
intended.

The other way round is tested: 35 files saved by Excel, Word, Excel Online, Outlook and LibreOffice,
from Apache POI's test data, are read and put through every writer
([Which files were tried](#which-files-were-tried)). They test fidelity, not scale: none is larger
than 150 KB, and none is known to have been saved by a current Microsoft 365 desktop build (the
newest say 16.0300, the version every Excel since 2016 writes).

## Recalculation is HyperFormula, not Excel

Recalculated values (the "recalculated" cells in a diff, the key outputs after a merge, the values
written into merged files) come from [HyperFormula](https://hyperformula.handsontable.com/), an
independent implementation of Excel's formula language. It does not cover every Excel function, and
where it does, results can differ from Excel's in edge cases. Every workbook the engine writes with
a cell changed is marked `fullCalcOnLoad`, so Excel recalculates on open and shows its own numbers, but the diff and the
impact panel show HyperFormula's.

A merge or a browser edit recalculates only the formulas its changes feed, directly or not; every
other formula keeps the value Excel saved. A formula that only moved with inserted or deleted rows
keeps Excel's value too, unless the move can change it: it uses a position function (`ROW`,
`COLUMN`, `ROWS`, `COLUMNS`, `OFFSET`, `INDIRECT`, `CELL`, `ADDRESS`), reads a range the
move made longer or shorter (or a whole column or row along the moved lines), or now refers to a
deleted row (`#REF!`); then it, and what reads it, is recalculated. Numbers are rounded and compared
as Excel does, to 15 significant digits. A formula HyperFormula cannot read (a reference into an
Excel table such as `Prices[Amount]`, a function saved with Excel's `_xlfn.` prefix such as
`XLOOKUP`) or does not implement keeps Excel's value even when it is fed. On the real files,
HyperFormula disagreed with Excel's saved values on: `TEXT` with day and month names
(`dddd-mmmm-yyyy` gives digits), references into tables, `XLOOKUP` and `XMATCH`, empty text used
as a number (Excel gives `#VALUE!`, HyperFormula 0), some error kinds (`#DIV/0!` where Excel gives
`#NUM!`), and the last digits of 185 of the 333 formulas in POI's formula test workbook. A formula a
change feeds shows HyperFormula's value in the diff until the file is opened in Excel.

Where the two are known to differ, the engine does not guess. A formula using a function whose
results differ from Excel's (`T`, `ISREF`, `ISLOGICAL`, `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`,
`DEVSQ`, `AVEDEV`, `CONCATENATE` of a range), an array formula, or one where the engine
gives `#NAME?`, `#ERROR!`, `#VALUE!` or `#NUM!` and Excel stored something else keeps Excel's
value, marked "not recalculated" when a change feeds it. Every real workbook is recalculated in full
against the values Excel stored ([`tests/engine/recalc-excel.test.ts`](../tests/engine/recalc-excel.test.ts));
13 cells of POI's formula test workbook, which collects edge cases on purpose, still differ without
the engine knowing: `AND` and `OR` of no logical value (Excel `#VALUE!`, the engine `FALSE`),
`PRODUCT` of no number (Excel 0, the engine 1), `REPLACE`, `SUBSTITUTE` and `SUMPRODUCT` given
fractions or text, an error as `COUNTIF`'s criterion, and `DAY`, `MONTH` and `YEAR` of day 0.
They matter only when a change feeds such a formula: one that only moved keeps Excel's value.

The financial functions are computed. `FV` follows Excel's order of evaluation, and takes a whole
number of periods as a power by repeated squaring, which reproduces every `FV` Excel stored in the
real files to the last bit; HyperFormula's own differed by up to the tenth digit on a loan paid off
at a high rate, where two large terms cancel. `PV`, `PMT`, `NPER`, `NPV` and `IRR` agree with
Excel to 15 digits on every formula in the real files, and `RATE`, found by iteration, to within
one unit of the fifteenth digit ([`tests/engine/financial.test.ts`](../tests/engine/financial.test.ts)).
`IPMT`, `PPMT`, `XNPV` and `XIRR` appear in none of the real files, so are not held to Excel's
values. A number given as text (`PMT("0.01", …)`), which Excel reads and HyperFormula refuses,
keeps Excel's value by the error rule.

`SUBTOTAL` and `AGGREGATE` with a function number that skips hidden rows (`SUBTOTAL(109, …)`)
are computed as if no row were hidden: the engine does not read which rows are hidden. Where such a
formula is fed by a change, its value is HyperFormula's until Excel recalculates the file.

A formula the app could not recalculate stays marked, and keeps value checks from running, until the file comes back recalculated: its formula or value changed, or it no longer asks to be recalculated on opening. This rests on Excel dropping that request when it saves, which was not checked in Excel on the machine this was built on. A file saved by other software is trusted for the values it stores.

HyperFormula is licensed under GPLv3 (or a commercial licence). Distributing this app, or a product
built on it, means complying with the GPL or buying that licence.

## What is compared

Workbooks: cell values, formulas, number formats, a fingerprint of each cell's visual style (font,
fill, border, alignment), rows, columns and sheets; and, each as its own kind, defined names, cell
notes, data validation, conditional formats, sheet order and which sheets are hidden. Each of these is
merged three ways on its own (both sides changing one differently is a conflict on it), written by
either writer, and held to the three-way rule by the self-check. Extended (x14) data validation and
conditional formats, which Excel keeps in a sheet's extension list, are compared but kept as the
writer leaves them: a change to one is named in a notice, not written. A note is its text: who wrote
it, its formatting and the size of its box are not compared, and a note added by a merge gets a box of
Excel's default size. Threaded comments are not compared. Charts and pivot tables are not compared.
Charts and other parts are kept
when a merge is written by patching Main's file; they can be lost when the patch writer cannot be used
and the file is rebuilt with ExcelJS: when sheets are added, removed, renamed or reordered, when
columns are inserted or deleted, or when a row edit does what Excel itself would not: deletes the
header row of an Excel table or every row it or a pivot table's source has, or inserts or deletes
rows inside a pivot table's output. Rows inserted or deleted elsewhere are patched, and a sheet's
parts move with them: Excel tables and their filters, notes and threaded comments and the boxes that
show them, extended conditional formats and data validation, sparklines, the anchors of embedded
objects and form controls, and the source range of a pivot cache fed by the sheet (marked to refresh
when Excel opens the file). All 19 real workbooks in the tests take a row insert and a row delete on
the patch writer.

Column inserts and deletes, and sheet renames, stay on the rebuild writer in 1.0, whatever the sheet
holds: the patch writer shifts rows only. The rebuild moves every cell, formula and defined name, and
keeps a renamed sheet's tables. What it cannot carry it names, one by one, before anyone merges:
on a sheet whose columns moved, its Excel tables, hyperlinks, filter and sort, protected ranges,
ignored error checks, watched cells, scenarios, data consolidation, sparklines and page breaks, and
the workbook's charts, pivot tables, drawings, threaded comments and form controls; notes are kept
but their boxes are drawn again beside their cells. When what is left would be a file Excel repairs
on opening (a formula still naming a table the rebuild dropped, a table whose header cells no longer
match its columns), the merge is refused instead, with the change and the way through: "Inserting or
deleting columns on “Data” cannot be merged by Countersign yet. Make the change in Excel on top of
Main as it is now, and propose that file instead." This was checked for every kind of place a
reference can live, on a column insert, a column delete and a rename
([`reference-places.test.ts`](../tests/engine/reference-places.test.ts)): each is moved, named, or
the merge is refused; none is left silently.

Documents: the visible text of each paragraph and table in the body, paragraph styles and simple run
formatting (bold, italic, underline); and, each as its own kind, the text of headers, footers,
footnotes and endnotes. A header or footer is keyed by its section, counted in order, and its type
(default, first page, even pages): inserting a section before others makes the later ones read as
changed. A note goes with the paragraph holding its reference, and is merged three ways with it; a
merge takes a whole header, footer or note from one version, never words from two. Pictures and links
in a paragraph, header or note taken from the draft are carried into Main's file with the parts they
point at. Comments are merged comment by comment: one the draft added (the first in the document
too), reworded or deleted arrives in the merged document with its replies, done marks and authors;
one both sides reworded keeps Main's words and is named. They are not compared in a diff. A bookmark
the draft added, renamed or removed in a paragraph it did not otherwise change is named, Main's kept
(Word's own `_GoBack`, where the cursor was, is no change). The engine
does not represent, so neither compares nor merges: text boxes and shapes; images, charts and embedded files as such; field codes (a field's last displayed result is read
as text, and is not updated); numbering as displayed (a list item's number); section and page
properties other than headers and footers. A merge or a redline keeps all of these as Main has them.
Tracked changes already in an uploaded document are read as if accepted; how many there are and who
made them is said in a notice on the version, and a paragraph written unchanged keeps them as tracked
changes. A redline keeps them, with their authors.

Only `.xlsx`, `.xlsm` and `.docx` are accepted. Macros in an `.xlsm` are not compared; every writer keeps them byte for
byte ([`tests/engine/macros.test.ts`](../tests/engine/macros.test.ts)). Old binary files (`.xls`, `.doc`), binary workbooks (`.xlsb`)
and password-protected files are refused at upload.

## Files the engine refuses

The engine has one reader of an uploaded file
([`src/engine/common/archive.ts`](../src/engine/common/archive.ts)). It reads the archive's directory
once, inflates every part once with a cap at the size it declares and checks its checksum, and scans
once every XML part that one of the engine's readers or writers parses
([`xml-scan.ts`](../src/engine/common/xml-scan.ts)), counting what the file declares as it goes. No
parser is ever given the uploaded bytes: ExcelJS, the document reader and the writers get only the
parts this reader verified and scanned. A part no reader parses (custom XML, the calculation chain,
printer settings, embedded objects) is carried as verified bytes: counted for size, never scanned and
never given to a parser. Every writer copies a part it did not change (that one, a picture, a
chart) as the compressed bytes the upload held, neither inflated nor compressed again, and
compresses only what it changed. A file is refused, with a message naming the
limit or the problem, when it goes past one of these limits:

| Limit (default)                                   | Counts                                                                                                                                   |
| ------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------- |
| `zipEntries` (10,000)                             | parts in the archive                                                                                                                     |
| `uncompressedBytes` (128 MB), `partBytes` (64 MB) | the size of all parts, and of the largest, unpacked                                                                                      |
| `elements` (2,000,000), `depth` (256)             | XML elements in all scanned parts together, and how deep they nest                                                                       |
| `text` (32,000,000)                               | characters of text, counted before any parser runs: every shared string (used or not), inline string and formula, a document's text      |
| `sheets` (500), `cells` (500,000)                 | sheets, and cells, counting every cell of a merged range, a data validation range and a named range                                      |
| `rows` (1,572,864)                                | the last row of each sheet, added over the sheets: one and a half sheets' height, so a sheet reaching the last row can sit beside others |
| `columns` (524,288)                               | the last column a cell or merged range of each sheet reaches, added over the sheets                                                      |
| `styledRows` (50,000)                             | rows formatted as whole rows, each of which ExcelJS gives a copy of its style                                                            |
| `themeBytes` (1 MB)                               | the workbook's theme parts together, which ExcelJS keeps as text and writes into every workbook it saves                                 |
| `mergedRanges` (10,000)                           | merged ranges in a workbook                                                                                                              |
| `stringLength` (32,767), `formatLength` (255)     | one text and one number format; these are Excel's own maxima                                                                             |
| `documentNodes` (600,000), `paragraphs` (100,000) | XML nodes (elements, attributes and runs of text) in a document's text part, and its paragraphs                                          |

Each limit bounds something the parsers allocate or loop over. ExcelJS creates an object for every
cell of a merged range, a data validation range and a named range, so a single
`<mergeCell ref="A1:J1000000"/>` would otherwise cost it gigabytes; it creates a column object for
every column up to the last one used; it walks every row up to the last when it writes a workbook
(about 50 ms for a sheet that reaches row 1,048,576); and it checks every merged range against all
the others in its sheet. A column format that spans every column (`<col min="1" max="16384">`, what
Excel writes after formatting whole columns) would make it build 16,384 column objects per sheet, so
in the copy of a sheet ExcelJS is given, column formats are clipped to the last column the sheet's
cells and merged ranges reach. They cost nothing and count towards no limit. The patch writer keeps
them as they were; the rebuild writer, which writes the whole workbook again through ExcelJS, keeps
them up to that column. The cell limit, 500,000, is set by the three-way merge, not the read: a workbook of 750,000 cells reads in under 2 seconds, but merging three of them, writing the result, reading it back and checking it took up to 30 seconds, most of it lining up rows. The check no longer lines rows up again (it takes the merge plan's layout and compares every cell there), which saves about 8 seconds a merge at 500,000 cells; the limit has not been raised for it. The row limit is one and a half sheets' height (1,572,864), so a sheet reaching the last row can sit beside others.

The defaults are set so that, on the costliest files they accept, no operation of the engine takes
more than 30 seconds or grows memory by more than 1.5 GB: a read, a diff, a merge written, read back
and checked, a typed cell, a recalculation, a redline, a stamp, a page of comments followed to a
later version. That holds with V8's heap capped at 1.25 GB (`--max-old-space-size=1280`), as the
server should run; its start scripts do not set the cap yet. Without one, V8 on a machine with
plenty of memory lets garbage pile up, and typing one cell into the costliest workbook grew the
process by 1.8 GB. It holds for one operation at a time, and the engine makes sure of that: its
operations that read or write a file take turns in a process, so three versions read at once, or
two requests, do not add up. The demo deployment gives a function 1,024 MB in all, less than the
costliest files need. The files and operations are in [`benchmarks/engine/`](../benchmarks/engine/), run by
`npm run bench:bar`, and their numbers are in [`benchmarks/engine/RESULTS.md`](../benchmarks/engine/RESULTS.md).

Counting fails closed. A cell reference, range or column bound must be written the way Excel writes
it (upper-case letters, digits without leading zeros, within the sheet); a defined name must be plain
text. Anything else is refused rather than guessed at. Defined names are counted with ExcelJS's own
reading of them. Whole-column and whole-row names are not expanded and not counted.

Whatever the limits, a file is also refused when its zip directory is inconsistent (an end record
that does not sit right after the directory, counts that disagree, a local header that disagrees with
the directory), when a part's name could be read two ways (outside the archive, a `.` or empty
segment, a backslash, a control character, two names alike but for case, a non-ASCII name not marked
UTF-8, a Unicode Path field that spells a different name), when parts overlap or a part unpacks to
more than it declares (the constructions zip bombs use), when it is encrypted or split, when its
directory is ZIP64 (Excel and Word do not write it for a file this size; the message asks the person to open the file in Excel or Word, save it and upload the saved copy), when a part is compressed with a method Office does not use, or when it is
damaged. A Unicode Path field that repeats the name (JSZip writes one for every non-ASCII name) is
read, and so are local headers that defer their sizes to a data descriptor or give them in a ZIP64
field, as streaming writers do. Archives inside a file (such as embedded workbooks) are never opened,
so a nested bomb or a quine stays inert. There is no limit on how much a file compresses: Office
files with large blank images compress a thousand times, and the size limits stop a zip bomb
whatever its ratio.

An XML part that a reader parses must be the plain XML Office writes: UTF-8 (a byte order mark is
allowed), no document type declaration, no entities beyond XML's five, attribute values quoted, and
in a worksheet every row and cell giving its reference (`r`). An unescaped `>` in an attribute value,
which XML allows, is read. The trade-off is the reference: the format lets a writer leave `r` out,
and a sheet that does is refused, not misread. Of the programs that could be run here, ExcelJS 4.4
writes `r` on every row and cell, in its buffered and its streaming writer; this was checked by
reading the sheet XML of files each wrote with gaps between rows, empty cells, formulas and a cell
far from the rest. Excel, LibreOffice, Google Sheets, SheetJS and openpyxl could not be run here, so
whether any of them leaves `r` out was not checked. The same check found that ExcelJS escapes `>` in
attributes (`formatCode="[&gt;100]0"`); what Excel writes there was not checked either.

## Edits refused, and what a merge cannot carry

Wrong and silent is the outcome the engine is built to avoid; it refuses an edit, or names what it
could not carry, instead. In a browser edit, these are refused with the reason, as Excel refuses them
or because the engine cannot do what Excel would:

- a row or column insert or delete that changes part of an array formula, a spilled range or a data
  table (Excel: "You can't change part of an array"); in a merge, the same cut is a conflict, with
  the line kept;
- typing over or clearing a table's header cell: Excel renames the column in every formula that uses
  it (`Table1[Amount]`), and the engine does not, so it refuses; do it in Excel;
- a row edit that deletes a table's header row, or every data row of a table: it goes to the
  rebuild writer, which drops the table and names that; when a formula names the table (its own
  totals row, say), the file would be one Excel repairs, so the edit is refused with that reason;
- a row edit that deletes every row of a pivot table's source, or falls inside a pivot table's
  output, goes to the rebuild writer, which names what it loses;
- a column insert or delete, or a sheet renamed, added or removed, that would leave a file Excel
  repairs on opening (see [What is compared](#what-is-compared)): refused, with what to do instead.

What the engine does not model (a table's definition, a chart, a sheet's filter and sort, page setup,
frozen panes, the workbook's protection, slicers, links to other workbooks) is merged three ways as a
whole ([`unmodelled.ts`](../src/engine/xlsx/unmodelled.ts)): the draft's change is carried when only
the draft made it and the draft's rows and columns are where the merged file's are; otherwise Main's
is kept and the change is named in a notice, and the "Nothing is lost in writing" check fails. Changes
to a whole part the draft added or removed are named, not merged. View state (the selected cell, the
scroll position, the active sheet) is not a change. Two draft changes cannot be carried at all, and
are named: a differential format (the formatting a conditional format applies) removed or added in
the middle of the list, which gives every one after it another number; and a sheet's link to a
table removed or written twice while the table itself stays. A cell's font, fill, border and number
format are carried by value, however the draft's application numbered its style lists.

When rows move, every part of the file is read for references to the moved sheet
([`ref-scan.ts`](../src/engine/xlsx/ref-scan.ts)). A reference in a place the writer does not move
is named in a notice ("they still point at the old rows"), not left silently. Over the real
workbooks the scan finds none: slicer and timeline caches name tables and pivot caches, not cells; a
pivot cache fed by the sheet is moved; a reference into another workbook (`[1]Sheet1!A1`) is left
as it is. A formula that refers to a deleted row reads `#REF!`, as in Excel, and a notice says how
many on which sheet.

A workbook whose sheets are kept under part names other than `xl/worksheets/sheetN.xml` is refused:
ExcelJS, which reads every sheet the engine models, does not read them, and they would be left out.
Saving the file again in Excel names the parts the usual way. Parts numbered in another order than
the sheets are read through the workbook's relationships, and a rebuilt workbook names its parts
again in sheet order, its relationships and content types with them.

Every written file is checked before it is handed back ([`validate.ts`](../src/engine/common/validate.ts)),
against problems Excel or Word would repair on opening: the order of a sheet's parts, merged ranges
that overlap or leave the sheet, a hyperlink or rule pointing nowhere, a table whose columns,
filter or names disagree with its range or header cells, two tables or sheets of one name, a defined
name on a sheet that is not there; in the cells, rows and cells out of order or repeated, a style or
shared string that does not exist, a value its type does not allow, `#REF!` in a formula, a
structured reference to a column a table does not have; in a document, a footnote, endnote or
comment referred to and not there, two notes or comments of one number, a header that is not one,
a section with two headers or footers of one type. A problem the written file has and
Main's did not blocks the write: an edit is refused with the reason, a merge's self-check fails, and
the command line and the Git merge driver exit with the merge undone. What it does not check:
drawing and chart parts beyond their relationships, styles beyond their count, and anything Excel
accepts but shows wrongly. Which faults Excel or Word repair was learned from their documentation
and from files they saved, not by opening the written files in them (see the first section). A
Word redline larger than the limits the engine reads is written without this check, as reading it
back would be refused.

Tests use an oracle apart from the engine: after a row insert or delete on every sheet of every real
workbook (first, middle and last row), each worksheet part must be the original moved by a separate,
simple shift, whole, nothing stripped ([`untouched-cells.test.ts`](../tests/engine/untouched-cells.test.ts)).
The shift's own rules are that a written `dimension` covers the cells from A1, and an inserted row
takes the formatting of the row above it (the row below, at row 1); values a recalculation changes
are taken as written.

## Which files were tried

[`tests/engine/real-writers.test.ts`](../tests/engine/real-writers.test.ts) builds workbooks and
documents with the writers installed alongside the app, and packages built by hand to the shapes
Excel and Word are documented to write. Each must be read, and so must everything each of the
engine's writers (a browser edit, an inserted row, a recalculation, a stamp, a merge; for documents a
paragraph edit, a redline, a stamp and a merge) makes from it:

- ExcelJS 4.4, its buffered writer and its streaming writer (archiver underneath);
- the docx library 9.16;
- fflate 0.8, its one-shot writer and its streaming writer (sizes in data descriptors);
- archiver 5.3, from buffers and from streams (sizes in data descriptors);
- JSZip 3.10 with streamed files (sizes in data descriptors);
- a workbook built by hand in Excel's shape: a line break after the declaration,
  markup-compatibility namespaces and revision ids, alternate content in the workbook, a column
  format over every column, shared formulas, a calculation chain, printer settings and custom XML;
  also rewritten by fflate's streaming writer;
- a document built by hand in Word's shape: paragraph and revision ids, proofing marks, bookmarks, a
  content control, a field, a rendered page break, an image with a non-ASCII name, settings and
  custom XML; also rewritten by archiver.

All of them are read. One writer option is refused: archiver's `forceZip64` writes a ZIP64 directory
for a file of any size.

[`tests/engine/real-files.test.ts`](../tests/engine/real-files.test.ts) takes 19 workbooks and 16
documents saved by Office and LibreOffice (`tests/fixtures/real`, from Apache POI, with their
checksums and the program that saved each in its `manifest.json`): charts, drawings, a pivot table,
comments, data validation, conditional formats, Excel tables and structured references, shared and
array formulas, a Strict Open XML workbook, right-to-left sheets and text, characters beyond the
Basic Multilingual Plane, numbered lists, fields, footnotes, tracked insertions and deletions,
pictures and embedded files. Each must be read the same twice, and must come through a stamp, one
typed cell or edited paragraph, a merge with itself and (documents) a redline with only that change
in the diff, every part the writer had no reason to touch identical, and the merge self-check
passing. A few values are pinned by hand from the XML. Not tested: files saved by a current
Microsoft 365 desktop build, files larger than 150 KB, a workbook with a slicer or a timeline (none
of the real files has one, so their merge is tested only on parts built by hand), and how Excel and
Word display what the engine writes.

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

## The demo has no sign-in, and nothing is sent by email

An instance has accounts: a person signs in with an email address and a password (kept as a scrypt
hash), the browser keeps a session cookie, and scripts use API tokens. What a person may do in a
workspace follows their role there, and sign-ins, role changes, invitations and the like are written
to an audit log. No email is sent: an invitation or a password reset is a link that an administrator
or the operator's command line makes and someone passes on by hand.

A demo server (`COUNTERSIGN_DEMO=true`) has no sign-in: a menu switches between five sample people,
so one browser can author, review and approve, and anyone who can reach a demo server can act as any
of them. Run one only with sample data.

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
