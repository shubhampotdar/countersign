# Limitations

What a reviewer should know before trusting Countersign 1.0 with real files, most important first.
Each item says what the engine does not do, what it does instead, and how that was checked. Where it
cannot do something, the rule throughout is the same: refuse, or name what it could not carry. It
never leaves a change out silently.

## 1. Written files have not been opened in Excel or Word

Neither Microsoft Office nor LibreOffice was available where this was built, so no file the app wrote
(a merge, a browser edit, a stamped download, a Word redline) has been opened in them. Written files
were checked by reading them back with ExcelJS, JSZip and the app's own parsers, by comparing package
parts byte for byte with their sources, by the validator ([item 6](#6-written-files-are-checked-for-what-excel-and-word-repair)),
and by the merge self-check. Those checks show the files are well-formed and hold the intended
changes. They do not show that Excel or Word display them as intended.

The other way round is tested: 38 files saved by Excel, Word, Excel Online, Outlook and LibreOffice,
from Apache POI's test data, are read and put through every writer
([item 7](#7-which-files-were-tried)). They test fidelity, not scale: none is larger than 150 KB, and
none is known to have been saved by a current Microsoft 365 desktop build (the newest say 16.0300,
the version every Excel since 2016 writes).

## 2. Recalculated values are HyperFormula's, not Excel's

Recalculated values (the "recalculated" cells in a diff, the key outputs after a merge, the values
written into merged files) come from [HyperFormula](https://hyperformula.handsontable.com/), an
independent implementation of Excel's formula language. It does not cover every Excel function, and
where it does, results can differ from Excel's. Every workbook the engine writes with a cell changed
is marked `fullCalcOnLoad`, so Excel recalculates on opening and shows its own numbers; the diff and
the impact panel show HyperFormula's until then.

**What is recalculated.** A merge or a browser edit recalculates only the formulas its changes feed,
directly or not; every other formula keeps the value Excel saved. A formula that only moved with
inserted or deleted rows keeps Excel's value too, unless the move can change it: it uses a position
function (`ROW`, `COLUMN`, `ROWS`, `COLUMNS`, `OFFSET`, `INDIRECT`, `CELL`, `ADDRESS`), reads a
range the move made longer or shorter (or a whole column or row along the moved lines), or now refers
to a deleted row (`#REF!`); then it, and what reads it, is recalculated. A formula's value is
rounded and compared as Excel does, to 15 significant digits; a number typed or stored as a constant
is compared exactly, so a cent on 12,345,678.90 is a change. A sum or difference whose two operands
agree to 15 digits is 0 only when it is the formula's last operation, as in Excel: `=0.5-0.4-0.1` is
0, while `=(0.5-0.4-0.1)*1`, `=(0.5-0.4-0.1)` and `=SUM(0.5,-0.4,-0.1)` keep the remainder,
-2.8E-17. A defined name's own arithmetic keeps its remainder (Excel's rule for a name used inside
another formula is not known). A name over one empty cell is that empty cell: `Field=""` is TRUE and
`LEN(Field)` 0. Text Excel stores escaped (a carriage return as `_x000D_`) is read as the character
and written escaped again.

**A kept value is checked against its inputs.** A formula no change feeds keeps Excel's value only
while that value is still what its inputs give. Every such formula is computed too, and where the
engine's value is not the one stored, the formula is held to the file its stored value came from (the
version calibrated against, at its place, holding that formula and that value): where the engine
reproduced it there, it is recalculated; where the engine computed there what it computes now, its
inputs are as they were and Excel's value stands; otherwise it keeps Excel's value, marked not
recalculated, with what it feeds. When no version was compared, each is compared whole and the
change recalculated again. This caught a merge that laid the draft's edit of a record on Main's moved
copy of it: the edit read as Main's own, and the formulas it fed were written with Main's values,
unmarked (realcheck r17, F9: 75 cells of an Enron workbook, `=+T210-R210` written 24 over
5,825 − 6,956). Not checked: an array formula, one with no stored value, and one a volatile function
feeds, whose stored values are of another moment and which Excel computes on opening
([`real-file-values.test.ts`](../tests/engine/real-file-values.test.ts)).

**Typed numbers, dates and times.** A number typed with more than 15 significant digits is stored as Excel
stores it, the first 15 digits with zeros for the rest (1234567890123456789 is 1234567890123450000),
and the edit says so. A date is stored as a date when it can mean one day only: 2024-03-04, 4 March
2024, March 4, 2024, or 25/3/2024 (no month 25). "3/4/2024" could be either of two days, so it is
refused, with both written out to type instead; a day that does not exist (30 February) stays text,
never another day. A time (9:30, 9:30:15, 9:30 PM) is stored as a fraction of a day, and a date with a
time (2024-03-04 09:30) as the day's serial plus that fraction, in the workbook's date system; a cell
with no format showing it gets one. Not read, and refused with what to type: Excel's elapsed hours
past 23 (25:30, which only an [h]:mm format shows, so its typing cannot be checked here), a time zone
or offset (a cell keeps none), and more than three digits after the seconds (a format shows at most
thousandths, so more could not be seen to be kept).

**What changes values without changing a cell.**

| Setting                                    | What it changes         | A merge that carries the draft's change            | An edit in a file that has it        |
| ------------------------------------------ | ----------------------- | -------------------------------------------------- | ------------------------------------ |
| a hidden row, a filter                     | `SUBTOTAL`, `AGGREGATE` | those over the row marked, Excel recalculates      | (an edit hides no row)               |
| a hidden column                            | nothing                 | carried                                            | computed                             |
| precision as displayed (`fullPrecision`)   | every formula           | every formula marked, Excel recalculates           | what the change reaches marked       |
| iteration (`iterate`, its count and delta) | circular formulas       | every formula marked, Excel recalculates           | a circular formula is never computed |
| the date system (`date1904`)               | every date              | not carried: Main's kept, the draft's change named | computed in the file's own system    |

"Marked" is marked not recalculated: the cell keeps Excel's value and says so, and the file asks
Excel to recalculate when it is opened.

**Calibration: where the engine does not reproduce Excel, it does not guess.** Before a change is
recalculated, the version its unchanged cells come from (the file before an edit, Main for a merge)
is computed in full, and each formula the change can reach is compared with the value Excel stored.
A formula the engine does not reproduce from the same inputs keeps Excel's value after the change,
marked "not recalculated", and so does everything it feeds. One it reproduces is recalculated.
Reproduced means equal at 15 significant digits, or one apart in the 15th: a value Excel stored just
under half way between two 15-digit numbers and the engine's just over are the same value. A formula
no edit can change is given to the engine as the value Excel stored, and what reads it is computed
from that: a link to a cell of another workbook (`='[2]Budget'!N43`, which the engine cannot open), and
a formula reading only its own cell (`=A1` in A1, a circular formula Excel keeps). Typed anew, each is
marked. `INDEX` with its row or column left out (`INDEX(O20:Q20,,$H$16)`) is read as Excel reads it.
A circular formula is still never computed: what it feeds is marked. A few
are kept and marked even when reproduced, because the engine is wrong on some inputs only: `SUMX2MY2`,
`SUMX2PY2`, `SUMXMY2`, `DEVSQ`, `AVEDEV`, and `T` or `CONCATENATE` given a range; `ISFORMULA`
or `FORMULATEXT` given a reference a function returns (`ISFORMULA(INDEX(Field,1,1))`, which the
engine reads as `#N/A`); the functions Excel computes by iterating to a tolerance, whose result is
where its own iteration stopped: `XIRR`, and the inverse distributions `T.INV`,
`T.INV.2T`, `CHISQ.INV`, `CHISQ.INV.RT`, `F.INV`, `F.INV.RT`, `BETA.INV`, `GAMMA.INV` and their
older names (Excel stored an `XIRR` of 0.10699663758277894 where the cash flows' exact rate, which the
engine computes, is 0.10699663867161531). `IRR` and `RATE` are computed: Excel iterates them to the
last digit, and every one it stored in the real files is reproduced; and any formula
whose new inputs give `#VALUE!` or `#NUM!` where Excel stored something else. A formula calibration
cannot judge (an array formula, one with no stored value, one fed by `NOW`, `TODAY`, `RAND`,
`RANDBETWEEN` or `RANDARRAY`, one the draft wrote in a merge) follows fixed rules instead: it keeps
Excel's value when its function is `ISREF` or `ISLOGICAL`, or when the engine gives `#NAME?`,
`#ERROR!`, `#VALUE!` or `#NUM!` and Excel stored something else. A formula HyperFormula cannot read
(a function saved with Excel's `_xlfn.` prefix such as `XLOOKUP`) or does not implement keeps
Excel's value even when it is fed. A reference into an Excel table (`Prices[Amount]`,
`Prices[[#This Row],[Qty]]`) is handed to it as the range it names, so the formula is computed; one
that names no fixed range (a part a table does not have, a row outside it) keeps Excel's value. An error
outside Excel's own set (`#CYCLE!`) is never written. HyperFormula reads names in Latin letters only;
a defined name or a sheet's name in another script (`Ставка`, `売上`, `Лист1!A1`) is given to it
under an alias or in quotes, so formulas using one are computed like any other
([`names-any-script.test.ts`](../tests/engine/names-any-script.test.ts)). A name of one cell
(`=Voyage!$C$16`) is given as that cell, since Excel reads it as the reference: `ISBLANK` of a name
of an empty cell is `TRUE` and `COUNT` of it 0, where HyperFormula computed the name to 0 first
(realcheck r17, F10: `IF(ISBLANK(name),"",name)` was written as the date 30/12/1899). Tests:
[`calibration.test.ts`](../tests/engine/calibration.test.ts) plants a stored value the engine does
not reproduce, in an edit and in a merge.

**Arguments converted as Excel converts them.** A table of 111 formulas, one per function and kind
of argument (a fraction where a whole number is taken, an empty cell, a logical value, text that
reads as a number), holds the engine to Excel's value, from the function's page where it says it
([`coercion-table.test.ts`](../tests/engine/coercion-table.test.ts)). A fraction is truncated as
Excel truncates it in `INDEX` (realcheck r17, F11: `INDEX(A:A,97.7)` gave the column's first cell),
`CHOOSE`, `MID`, `FIND`, `SEARCH`, `ADDRESS`, `EDATE`, `EOMONTH`, `ISEVEN`, `ISODD`, and
`VLOOKUP`'s and `HLOOKUP`'s index; `INDEX` of one row given one index takes it as the column, and
past its range is `#REF!`. `PERMUT` is not implemented and keeps Excel's value, marked. Marked
because Excel's value is not established: `INDEX` of a range of several rows and columns given a row
only, and `INDEX` given a row or column from a cell that is empty or under 1 (a whole column).
Not established and left as the engine computes them: `LARGE` and `SMALL` given a fractional k
(the engine truncates), a lookup finding an empty cell compared with `""` (the engine: `FALSE`), and
the text `"TRUE"` given to `IF` or `AND` (the engine reads it as `TRUE`).

**Text read as a number.** Arithmetic on a text (`A1*1`, `A1+0`, `--A1`, `VALUE(A1)`) reads it
by Excel's rules where those are written down
([`text-numbers.ts`](../src/engine/xlsx/text-numbers.ts)): plain spaces around it, thousands commas
in threes, a leading dollar, a minus in parentheses, a trailing percent, an exponent, a time of day.
A formula reading a text HyperFormula reads otherwise keeps Excel's value, marked: a number beside a
no-break or a thin space (#VALUE! to Excel, the number to HyperFormula), a thousands comma or a
minus in parentheses (the other way round). So does one reading a text whose reading by Excel is not
known here: a tab, digits other than 0 to 9, a currency after the number, a fraction, a date by the
computer's settings, a time with AM or PM. A table of seventeen texts under five ways of reading
each, and a generated check that HyperFormula reads none of 3,000 texts as a number where Excel's
rules give #VALUE!, hold this ([`text-numbers.test.ts`](../tests/engine/text-numbers.test.ts)).

**Where the two differ on new inputs, marked.** Every real workbook is recalculated in full against the values Excel stored ([`recalc-excel.test.ts`](../tests/engine/recalc-excel.test.ts)). Calibration catches a difference on the inputs Excel saw, not on new ones. POI's formula test workbook, which collects edge cases on purpose, has these that differ on some inputs only, and each is now read from the formula's arguments and the cells they name, on the inputs as the change leaves them: where they are of the kind that differs, the formula keeps Excel's value, marked not recalculated ([`unsure-inputs.ts`](../src/engine/xlsx/unsure-inputs.ts)). An approximate `VLOOKUP`, `HLOOKUP`, `MATCH` or `LOOKUP` (Excel's search and the engine's stop at different cells over data not in order) is marked unless its searched line is a range written out in strict order (ascending, or descending for `MATCH(…, -1)`; no value twice, no error, no empty cell between values; a date is the number Excel stores for it, in order with the numbers); an exact one is recalculated. `AND` and `OR` given only references holding no logical value or number (Excel `#VALUE!`, the engine `FALSE`), and `PRODUCT` given only references holding no number (Excel 0, the engine 1), are marked. So are `REPLACE`'s start or count and `SUBSTITUTE`'s instance given a fraction or text, `SUBSTITUTE` of an empty text, `SUMPRODUCT` given a range holding text or a logical value, an error as the criterion of `COUNTIF`, `SUMIF`, `AVERAGEIF` or their `-IFS` forms (and a `COUNTIF` the engine computes to an error, which Excel's never is), and `DAY`, `MONTH` and `YEAR` of day 0 (an empty cell or a number under 1). `SUBTOTAL` and `AGGREGATE` with a function or option that skips hidden rows (`SUBTOTAL(109, …)`, `AGGREGATE` options 1, 3, 5 and 7), or one not written out, are marked where they read a row the file hides: the engine computes them as if every row showed, which calibration sees only where a hidden row's value already counted. Any of these functions reached only through a defined name is marked. What is left unmarked: `DAY`, `MONTH` or `YEAR` of a calculation that comes to day 0, an error a formula gives as the criterion of a `SUMIF` or `AVERAGEIF`, and `REPLACE` or `SUBSTITUTE` given a calculated fraction: a calculation is not read, and a formula a criterion names is read at the value it held before the change ([`wrong-unmarked-closed.test.ts`](../tests/engine/wrong-unmarked-closed.test.ts); every cell of POI's workbook once listed here as differing unseen is now marked, and [`recalc-excel.test.ts`](../tests/engine/recalc-excel.test.ts) holds each by name). A filter leaves its rows out of every `SUBTOTAL`, `SUBTOTAL(9, …)` too, which calibration catches when a row was already filtered out, and a merge that hides or shows a row one covers marks it (the table below).
`TRUE` and `FALSE` written bare
(`VLOOKUP(…, FALSE)`, `IF(…, TRUE, FALSE)`) are Excel's logical values and are computed as such.
Tests: [`guard-right-or-marked.test.ts`](../tests/engine/guard-right-or-marked.test.ts) runs 23
formula templates through ten edits, each as an edit and through a merge, and holds every value to a
model of Excel's: none is wrong, and the three it cannot compute (`OFFSET`, `INDIRECT`, a range ended
by `INDEX` of a cell) are marked; [`guard-extra-cases.test.ts`](../tests/engine/guard-extra-cases.test.ts)
does the same for groups, filters and the two date systems.

**The financial functions are computed.** `FV` follows Excel's order of evaluation, and takes a
whole number of periods as a power by repeated squaring, which reproduces every `FV` Excel stored in
the real files to the last bit (HyperFormula's own differed by up to the tenth digit on a loan paid
off at a high rate, where two large terms cancel). `PV`, `PMT`, `NPER`, `NPV` and `IRR` agree with
Excel to 15 digits on every formula in the real files, and `RATE`, found by iteration, to within one
unit of the fifteenth digit ([`financial.test.ts`](../tests/engine/financial.test.ts)). `IPMT`,
`PPMT`, `XNPV` and `XIRR` appear in none of the real files, so are not held to Excel's values.

**A mark lasts until Excel has recalculated.** A formula the app could not recalculate stays marked, and keeps value checks from running, until the file comes back recalculated: its formula or value changed, or it no longer asks to be recalculated on opening. This rests on Excel dropping that request when it saves, which was not checked in Excel on the machine this was built on. A file saved by other software is trusted for the values it stores, and a file edited by hand to drop the request is taken at its word (see “What a mark does not protect against” in security.md).

HyperFormula is licensed under GPLv3 (or a commercial licence). Distributing this app, or a product
built on it, means complying with the GPL or buying that licence.

## 3. Some merges are rebuilt, not patched

A merge is written one of two ways. The patch writer edits Main's file in place and keeps every part
it had no reason to touch, byte for byte. The rebuild writer writes the whole workbook again through
ExcelJS, and loses what ExcelJS does not keep. In 1.0 the patch writer inserts and deletes
rows and columns, and renames, reorders, removes and adds sheets. A sheet the draft added is brought into Main's file with its
formats (as Main's style indexes), strings, row heights and column widths; one with parts of its own
(drawings, notes, tables, links, printer settings) or extensions (sparklines, newer rules) is not. A
sheet removed takes with it every part only it reached; one that a part staying behind still reads
(a chart's series, a validation list, a pivot cache, a formula naming a table on it) is not. So the
rebuild writer is used for those sheets added or removed; when a row edit does what Excel itself
would not (deletes a table's header row, or every row of a table or of a pivot table's source, or
falls inside a pivot table's output); when a column edit goes through a pivot table's output, which
Excel itself refuses (only a side that had no pivot table there can make one); and when a column
inserted inside an Excel table is calculated from cells by their addresses (`=C2*2`), which are the
other side's places and which its definition does not move.

A row moved whole (every cell the same, or holding most of one deleted row's cells) is read in a merge as that record moved, as described under rows below: the other side's edits go with it, a deletion on the other side sticks, a record moved by both appears once, and a formula pointing at one of its cells follows it. A range covers its records, not its two end rows. In a table of two or three columns, a row moved and edited holds too few cells to be read as moved: it is a deletion and an insertion, and where the other side moved the same row and a formula points into it, the self-check refuses the merge rather than pass it. A column cut from one place and inserted at another, and a row moved and changed beyond that, are read as one deleted and one inserted. Where the other side edited the one deleted, the merge asks, and says when the inserted one holds the same content, so the move shows for what it is; it is never merged silently. A two-way diff shows every moved row and column as deleted and inserted.

When both sides add a column of the same name to one table, which cannot have two, the draft's is
named as Excel names a second one, the next free number after it ("Note2"), in its header cell and
in the draft's formulas, defined names, data validations and conditional formats that name it, and
the merge says so. A column both sides added at the same place, which the merge pairs as one, is
one column and keeps its name. A table column Main renamed reaches the draft's names, validations
and conditional formats the same way.

Rows and columns inserted or deleted anywhere else are patched, and a sheet's parts move with
them: Excel tables and their filters and sorts, notes and threaded comments and the boxes that show them,
extended conditional formats and data validation, sparklines, page breaks, the anchors of drawings,
embedded objects and form controls, and the source range of a pivot cache fed by the sheet (marked
to refresh when Excel opens the file). A column inserted or deleted inside a pivot table's source
widens or narrows the range and keeps the cache's fields as they were, as Excel saves it before a
refresh: the refresh on opening makes the new column a field and takes a deleted one away. Each column's own settings (its width, style, hiding and
outline level) move with it and go with a deleted column; a column the draft inserted has the
draft's; a sheet filter's filtered columns keep their own. Lines added after the last move nothing.

A column inserted or deleted inside an Excel table, or added at its edge, is patched too. The table
gains the inserting side's own column, as Excel wrote it: its name (its header cell's text), its
calculated formula, its totals function, and its id, numbered anew when the other side gave that
number to a column of its own. A deleted column's definition goes, and so do the table filter's
condition and the sort condition on it. A formula that names a deleted column breaks the way Excel
breaks it: in the table's own calculated or totals formulas it becomes `#REF!`, and a formula the
other side added or edited that names it is a conflict that says so, with the choice to keep it
as `#REF!` or clear the cell. A chart series, a sparkline or a pivot table's source left reading
cells the other side deleted shows `#REF!` too; the merge names it in a notice, not a conflict, as
the engine has no model of charts to decide on.
All 19 real workbooks take a row insert and a row delete on the patch writer.

A sheet renamed by either side is renamed in place: in the workbook, the document properties, every
formula, defined name, chart series, rule, link, table formula, form control and pivot source that
names it, with the rest of Main's file kept byte for byte. A table renamed with it is carried the
same way, and a macro workbook keeps its macros exactly.

The rebuild moves every cell, formula and defined name. What it
cannot carry it names, one by one, before anyone merges: on a sheet whose columns it moved, its Excel
tables, hyperlinks, filter and sort, protected ranges, ignored error checks, watched cells, scenarios,
data consolidation, sparklines and page breaks; in the workbook, charts, pivot tables, drawings,
threaded comments and form controls. Notes are kept, but their boxes are drawn again beside their
cells. When what is left would be a file Excel repairs on opening (a formula still naming a table the
rebuild dropped, a table whose header cells no longer match its columns), the merge is refused
instead, with the way through:

> Inserting or deleting columns inside the table “Prices” on “Data” cannot be merged by
> Countersign yet. Make the change in Excel on top of Main as it is now, and propose that file
> instead.

What it does not keep of Main's settings and formats (views, page setup, default sizes, the default
format) the check of the merged file names, place by place.

This was checked for every kind of place a reference can live, on a row insert, a row delete, a column
insert, a column delete and a rename ([`reference-places.test.ts`](../tests/engine/reference-places.test.ts)):
on the patch writer each is moved; none is left silently.

## 4. What a merge compares, and what it carries whole

**Workbooks.** Compared, and merged three ways each on its own (both sides changing one differently
is a conflict on it): cell values, formulas, number formats, a fingerprint of each cell's visual
style (font, fill, border, alignment), rows, columns and sheets, defined names, cell notes, data
validation, conditional formats, sheet order and which sheets are hidden. A note is its text: who
wrote it, its formatting and the size of its box are not compared, and a note added by a merge gets a
box of Excel's default size. Extended (x14) data validation and conditional formats are compared, but
a change to one is named, not written.

Not compared, but merged three ways as a whole ([`unmodelled.ts`](../src/engine/xlsx/unmodelled.ts)):
everything else in the file, such as a table's definition, a chart, a pivot table, threaded comments,
a sheet's filter and sort, page setup, frozen panes, the workbook's protection, slicers and links to
other workbooks. The draft's change is carried when only the draft made it and the draft's rows and
columns are where the merged file's are; otherwise Main's is kept and the change is named. A part the
draft added or removed is named, not merged. View state (the selected cell, the scroll position, the
active sheet) is not a change. Two draft changes cannot be carried at all, and are named: a
differential format (the formatting a conditional format applies) removed or added in the middle of
its list, which gives every one after it another number; and a sheet's link to a table removed or
written twice while the table itself stays. A cell's font, fill, border and number format are
carried by value, however the draft's application numbered its style lists: an empty cell's too,
below or right of the last value, and a row's or a column's own style, whichever writer writes
the file.

A change outside the cells that a merge cannot carry is named: the merged file is compared with
both sides, and each place where it has neither the change nor what the side kept is said, in one
sentence per place and side. The workbook sweep finds none of its 8,246 merges silent.

When rows move, every part of the file is read for references to the moved sheet
([`ref-scan.ts`](../src/engine/xlsx/ref-scan.ts)). A reference in a place the writer does not move is
named ("they still point at the old rows"). Over the real workbooks the scan finds none: slicer and
timeline caches name tables and pivot caches, not cells; a pivot cache fed by the sheet is moved; a
reference into another workbook (`[1]Sheet1!A1`) is left as it is. A formula that refers to a
deleted row reads `#REF!`, as in Excel, and a notice says how many on which sheet.

**Documents.** Compared and merged: the visible text of each paragraph and table in the body,
paragraph styles and simple run formatting (bold, italic, underline), and, each as its own kind, the
text of headers, footers, footnotes and endnotes. A header or footer is keyed by its section, counted
in order, and its type (default, first page, even pages): inserting a section before others makes the
later ones read as changed. A note goes with the paragraph holding its reference. A merge takes a
whole header, footer or note from one version, never words from two. Pictures and links in a
paragraph, header or note taken from the draft are carried with the parts they point at.

A paragraph moved in a merge is that paragraph: a deletion on the other side sticks, an edit goes
with it. Two sides moving one paragraph to different places are asked, also where one side's move is a
swap of neighbours the alignment reads the other way round (Main moving clause 2 above clause 1, read
as clause 1 moving down, while the draft moves clause 2 to the end). A swap across more than one
paragraph is still read as the alignment reads it, so the same move made past several paragraphs can
go unasked, the draft's order kept. A paragraph moved and reworded below 60% of its words, or shorter
than thirty characters, is a deletion and an insertion.

Comments are merged comment by comment but not shown in a diff: one the draft added, reworded or
deleted arrives with its replies, done marks and authors; one both sides reworded keeps Main's words
and is named. A bookmark the draft added, renamed or removed in a paragraph it did not otherwise
change is named, Main's kept (Word's own `_GoBack`, where the cursor was, is no change). A bookmark name Main and the draft each placed anew, in different paragraphs (Word ignores its case), is asked: one side's bookmark stays and the other's markers go, so a cross-reference resolves to the paragraph chosen; every bookmark written gets an id of its own ([`docx-bookmarks.test.ts`](../tests/engine/docx-bookmarks.test.ts)). A style or list a side's
removal leaves still used is kept defined: when the other side's new paragraph uses it, that is
said; when the side's own document still uses it, its removal is named, as a change the merged
document cannot hold.

The text of a text box is not compared word by word: it goes with the paragraph that holds the
box. A side that changed it changed that paragraph: the comparison names it (_the text in text boxes
in paragraph 4_) and the merge takes the paragraph from that side; both sides changing that paragraph is a conflict, whichever part each changed.

Not represented, so neither compared nor merged, and kept as Main has them: shapes;
images, charts and embedded files as such; field codes (a field's last displayed result is read as
text, and is not updated); numbering as displayed (a list item's number); section and page
properties other than headers and footers. Tracked changes already in an uploaded document are read
as if accepted; how many there are and who made them is said in a notice on the version, and a
paragraph written unchanged keeps them as tracked changes. A redline keeps them, with their authors.

**Conflicts are cell by cell and paragraph by paragraph.** Two changes conflict only when both sides
change the same cell (or paragraph), or one side changes what the other deleted. Changes to different
cells merge without a conflict even when they interact through formulas; the merge screen shows those
interactions and the key outputs both sides feed, but does not block on them.

**Alignment is a heuristic.** Which row of the old sheet is which row of the new one, and which
paragraph is which, is inferred from content ([how the diff works](how-the-diff-works.md)). It is
right for the edits people usually make (rows and columns inserted or deleted, formulas changed,
paragraphs edited or moved). It can pair rows wrongly when a table is sorted, or when many similar
rows change at once; the diff then lists more or different changes than were made. A changed cell is
not hidden by a wrong pairing, because every cell of the new sheet is either compared with a cell of
the old one or reported as inserted. A row moved within a sheet is listed as deleted at its old place and inserted at its new one, and also as one record moved, with the columns of it that changed (`SheetDiff.movedRows`; the summary says, for example, "1 record moved and edited"). A move is found when the row is the same, or holds most of one deleted row's cells, or, with a named key, holds the same key value. A moved record that changed in most of its cells and has no named key is still shown only as deleted and inserted. Columns moved are shown as deleted and inserted.
A person can name a sheet's key column (a value in every record, none twice). Its rows are then paired by that column, and a record that moved, even with every other cell of it changed, is that record moved ([`row-keys.test.ts`](../tests/engine/row-keys.test.ts)). The key column is read in the earlier version (the starting point, in a merge). The comparison says how each sheet's rows were matched: by the named column, by a key column it found itself (shown only where that key paired rows differently than their content would), by content, or partly by position once the work budget ran out. It also lists the columns that could key the rows: text or whole numbers (dates with no time of day among them), none twice, at least two of them in both versions, and not a numbering of the rows. A named column that cannot key them (a value twice, a record with nothing in it, nothing in it at all in one version, no value in it in both versions, a column that numbers the rows 1, 2, 3 and is renumbered when one comes or goes, or a column of formulas) is reported with the reason, and the rows are matched as if no column had been named. A row holding a formula below or among the records counts as a total, not as a record without a key. Rows paired by a named key are never asked about as another reading. Moves are listed only for the named key: a key the comparison found itself pairs rows in place but does not, by itself, make a record moved.
Where a change reads two ways about equally (inputs pasted one row up, two names swapped) and the other side edited one of the rows involved, a merge asks which was meant rather than choosing ([how the diff works](how-the-diff-works.md)); a near tie it does not see is still chosen silently, though on a sheet with a key column a second check that finds each record by its key, not by the pairing, refuses a merge that laid an edit on the wrong record ([how the diff works](how-the-diff-works.md#the-self-check)). When one side's rows can be read two ways equally and the other side edited one of them, the merge asks, even where a person would see the answer at a glance (an entry dropped from a ledger and one added, against its amounts moved up a row). A row a side moved whole, every cell the same (or holding most of one deleted row's cells), is read as that record moved: the other side's edits go with it, a deletion on the other side sticks, and a record moved by both appears once (two different orders are asked) ([`record-moves.test.ts`](../tests/engine/record-moves.test.ts), which checks this for random sorts, moves, deletions and edits on both sides). One case is refused by the self-check rather than written: both sides reorder rows, and a block of rows the merge asks about is decided against a side that moved and edited a record in it; the record is kept with its edit, which the check cannot yet tell from an unexplained change (about one generated case in 1,500).
A row with no label whose every cell one side changed (an input and the formula beside it, say) is
also taken for a row deleted and another inserted. In a merge where the other side edited that row,
this is a conflict worded as a deletion ("This draft deleted this row, but Main edited it"):
_delete the row_ gives the right result, and _keep it with the edits_ keeps both the old row, with
the other side's edits, and the new one. The self-check passes either way, because each is a
decision.
On a sheet with no key column where names repeat, one side may sort the rows and edit one record
while the other side deletes a record with the same name and region. If the two records cannot be
told apart, the edit may be read as made to the record that was kept. It is then written without a
question: about 1 case in 400 in the review's generated runs (p01, run 261).

### What a comparison leaves out

A comparison compares the packages after the models ([how the diff works](how-the-diff-works.md)),
less this noise, which every save makes or every file keeps as a cache:

- the calculation chain, the request to recalculate on opening, and the version of Excel that last
  calculated;
- the time a file was first and last saved, who saved it last, its revision number and when it
  was last printed;
- the application's statistics and version (pages, words, the list of sheet names, the program);
- revision ids (Word's `rsid` and paragraph ids, Excel's `xr:uid` and revision pointer);
- Countersign's own stamp in the custom document properties, and the thumbnail picture;
- where the window and the cursor were at the save: the window's size and place, the selected sheet
  and cells, the scroll position, Word's zoom and proofing state, and Word's hidden bookmark at the
  place last edited (`_GoBack`);
- where the file was saved (Excel's `absPath`), the used range a sheet caches, a sheet's internal
  number, and how many items a list says it holds;
- a formula's stored result, which the comparison computes again.

And what no reader can see: a cell format, font, fill or border no cell, row or column uses; which
parts of a cell format Excel is told to apply (it applies what the format says); how spaces are
kept around text; whether a column's width was set by hand (the width is compared); how phonetic
guides would show in a string that has none; an empty element, or an empty cell whose format is the
default, taken out. Each is a rule of the mutation guard
([`package-complete.test.ts`](../tests/engine/package-complete.test.ts)), which prints how many
changes fell under each.

A difference the comparison finds there is named, not listed item by item: a reworded comment is
_the comments in paragraph 3_, a link pointed elsewhere is _the hyperlinks on “Rent”_ or _where
links point in paragraph 2_ ([roadmap](roadmap.md#comparing-more)). A part the comparison cannot
move with inserted columns (a table, a drawing, a note's box) is compared without its cell
positions. A model the engine made rather than read from a file (a merge's, before it is written)
has no package, and is compared on its model alone.

## 5. Edits the engine refuses

In a browser edit, these are refused with the reason, as Excel refuses them or because the engine
cannot do what Excel would:

- a row or column insert or delete that changes part of an array formula, a spilled range or a data
  table (Excel: "You can't change part of an array"); in a merge, the same cut is a conflict, with
  the line kept. A dynamic-array spill is refused the same way, although Excel lets a row be
  inserted through one and spills again: the engine does not compute a spill's new shape;
- a value typed into any cell an array formula, a spilled range or a data table covers, its first
  cell included: Excel refuses part of an array, and a value in a spill blocks it (`#SPILL!`),
  which the engine does not write. A value one side typed in a spill in Excel (the file holds
  `#SPILL!` in the formula's cell) merges as that side's change: the merged file has the value, and
  the formula is marked not recalculated and named, with the reason;
- an edit of a kind the engine does not know (anything but a typed value, a row inserted or a row
  deleted), or one missing what its kind needs; and, in a merge, a decision that is not one of the
  conflict's own choices. Nothing is written;
- typing over or clearing a table's header cell: Excel renames the column in every formula that uses
  it (`Table1[Amount]`), and the engine does not; do it in Excel;
- a row edit that deletes a table's header row, or every data row of a table, when a formula names
  the table (its own totals row, say): the rebuild writer would drop the table and leave a file Excel
  repairs. Without such a formula the edit goes ahead, and the dropped table is named;
- a column inserted inside a table and calculated from cells by their addresses, or a sheet added
  or removed, that
  would leave a file Excel repairs on
  opening ([item 3](#3-some-merges-are-rebuilt-not-patched)).

A row edit that deletes every row of a pivot table's source, or a row or column edit through a pivot
table's output, goes to the rebuild writer, which names what it loses.

## 6. Written files are checked for what Excel and Word repair

Every written file is checked before it is handed back
([`validate.ts`](../src/engine/common/validate.ts)) for problems Excel or Word would repair on
opening: the order of a sheet's parts, merged ranges that overlap or leave the sheet, a hyperlink or
rule pointing nowhere, a table whose columns, filter or names disagree with its range or header
cells, two tables or sheets of one name, a defined name on a sheet that is not there; in the cells,
rows and cells out of order or repeated, a style or shared string that does not exist, a value its
type does not allow, `#REF!` in a formula, a structured reference to a column a table does not have;
in a document, a footnote, endnote or comment referred to and not there, two notes or comments of
one number, a header that is not one, a section with two headers or footers of one type.

A problem the written file has and Main's did not blocks the write: an edit is refused with the
reason, a merge's self-check fails, and the command line and the Git merge driver exit with the merge
undone. Not checked: drawing and chart parts beyond their relationships, styles beyond their count,
and anything Excel accepts but shows wrongly. Which faults Excel or Word repair was learned from their
documentation and from files they saved, not by opening the written files in them
([item 1](#1-written-files-have-not-been-opened-in-excel-or-word)). A Word redline larger than the
limits the engine reads is written without this check, as reading it back would be refused.

The self-check reads every merged file back and holds each cell, item and paragraph to the merge's
decision. A sweep tests the whole ([`sweep-all.ts`](../tests/engine/sweep-all.ts)): in every real
file, each kind of attribute changed and each kind of list element removed or doubled, one at a
time, on Main and on the draft, and merged (19,514 merges in about 38 minutes; a sample runs in the
suite). Each change is carried, named, or the
merge refused; none is silent. Tests also use an oracle apart from the engine: after a row insert or
delete on every sheet of every real workbook (first, middle and last row), each worksheet part must be
the original moved by a separate, simple shift, whole, nothing stripped
([`untouched-cells.test.ts`](../tests/engine/untouched-cells.test.ts)).

## 7. Which files were tried

[`real-files.test.ts`](../tests/engine/real-files.test.ts) takes 19 workbooks and 16 documents saved
by Office and LibreOffice (`tests/fixtures/real`, from Apache POI, with their checksums and the
program that saved each in its `manifest.json`): charts, drawings, a pivot table, comments, data
validation, conditional formats, Excel tables and structured references, shared and array formulas, a
Strict Open XML workbook, right-to-left sheets and text, characters beyond the Basic Multilingual
Plane, numbered lists, fields, footnotes, tracked insertions and deletions, pictures and embedded
files. Each must be read the same twice, and must come through a stamp, one typed cell or edited
paragraph, a merge with itself and (documents) a redline with only that change in the diff, every part
the writer had no reason to touch identical, and the merge self-check passing. Each is also converted to Strict Open XML (every namespace and relationship type in its Strict form) and must pass the same tests; parts the engine adds to a Strict file it patches (notes, comments, a stamp, a sheet) are written in Strict form, and relationship ids are carried under either form's namespace and any prefix ([`document-items.test.ts`](../tests/engine/document-items.test.ts), [`workbook-items.test.ts`](../tests/engine/workbook-items.test.ts) run both forms). A Strict workbook the merge has to rebuild (the rebuild writer, see above) comes out in Transitional Open XML, the only form that writer writes; the merge's notice says so, and Excel opens both forms ([`strict-rebuild.test.ts`](../tests/engine/strict-rebuild.test.ts)).

[`real-writers.test.ts`](../tests/engine/real-writers.test.ts) builds files with the writers
installed alongside the app, and packages built by hand to the shapes Excel and Word are documented to
write; each must be read, and so must everything each of the engine's writers makes from it: ExcelJS
4.4 (buffered and streaming), the docx library 9.16, fflate 0.8 (one-shot and streaming), archiver 5.3
(from buffers and from streams), JSZip 3.10 with streamed files, a workbook in Excel's shape (markup
compatibility, revision ids, alternate content, a column format over every column, shared formulas, a
calculation chain, printer settings, custom XML), and a document in Word's shape (paragraph and
revision ids, proofing marks, bookmarks, a content control, a field, a rendered page break, an image
with a non-ASCII name, settings, custom XML). One writer option is refused: archiver's `forceZip64`
writes a ZIP64 directory for a file of any size.

Not tested: files saved by a current Microsoft 365 desktop build, files larger than 150 KB, a workbook
with a slicer or a timeline (none of the real files has one, so their merge is tested only on parts
built by hand), and how Excel and Word display what the engine writes.

## 8. How big a file can be

The cell limit, 500,000, is set by what is done to one workbook, not the read: a workbook of
750,000 cells reads in under 2 seconds. A three-way merge, which holds three workbooks and writes,
reads back and checks a fourth, has a smaller budget of its own ([below](#how-large-a-merge-can-be)). The defaults are set so that, on the costliest files they accept, no operation
of the engine takes more than 30 seconds or grows memory by more than 1.5 GB: a read, a diff, a merge
written, read back and checked, a typed cell, a recalculation, a redline, a stamp, a page of comments
followed to a later version. The files and operations are in
[`benchmarks/engine/`](../benchmarks/engine/), run by `npm run bench:bar`, with their numbers in
[`RESULTS.md`](../benchmarks/engine/RESULTS.md).

On the machine they were measured on (an Apple M3 Pro with 18 GB), all 88 cases are within the bar
(16 December 2026, two runs). The slowest, the largest merge the size limits allow,
written by the rebuild writer, read back and checked, takes about 24.5 s (24.4 s and 24.5 s), so a machine about a fifth slower would reach the bar on it. The bar is a test of the engine, not a limit in the
product: a page says the merged file is being checked after 10 seconds and the work goes on, and
the server stops a task only after 120 seconds, about four times this machine's time for that case
([the closest case](../benchmarks/engine/RESULTS.md#the-bar-every-operation-with-v8s-heap-capped-at-1280-mb)). Memory growth varies by up to 200 MB from run to run of
one case, so memory has a margin of its own: the worst of three runs of a case is at least 10% under
the bar, 1,382 MB, and `npm run bench:bar` fails a case over it. To meet it, the size of a file
unpacked was lowered from 128 MB to 80 MB and the text limit from 32,000,000 characters to
24,000,000; the largest growth is recalculating the costliest workbook of cells, 1,343 MB at worst
of three ([the memory margin](../benchmarks/engine/RESULTS.md#the-memory-margin)). Memory does not
depend on the processor, but another Node or V8 version can move it.
The limits were not lowered for a slower machine: on one, the costliest files take longer than 30
seconds.

What a person feels: on an ordinary model it is not noticeable. In the 12-sheet sample portfolio
model, with 3,445 formulas, typing one input and getting the recalculated file back takes 0.15 to
0.22 seconds. On the largest workbooks the engine recalculates, it takes 7 to 18 seconds on this
machine (the six shapes below), because the engine computes the whole workbook twice: once
unchanged, to compare with Excel's values
([item 2](#2-recalculated-values-are-hyperformulas-not-excels)), and once with the change. A merge
computes it four times (Main, the draft and the base are each compared with Excel's values, then
the result), so it gets half the budget and takes about as long on a workbook half the size. The
breakdown, for the `SUMIFS` summary of 300 keys over 51,721 data rows (16.9 s typing one number):
reading the file and writing it back about 1 s, counting the work 0.1 s, computing the unchanged
workbook to compare with Excel's values 6.7 s, computing it again with the change 6.3 s, the rest
garbage collection on a machine running other work. The two computations are the cost, and the
first cannot be skipped while every formula is compared with Excel.

That holds with V8's heap capped at 1.25 GB (`--max-old-space-size=1280`), as the server should run;
its start scripts do not set the cap yet. Without one, V8 on a machine with plenty of memory lets
garbage pile up, and typing one cell into the costliest workbook grew the process by 1.8 GB. It holds
for one operation at a time, and the engine makes sure of that: its operations that read or write a
file take turns in a process, so three versions read at once, or two requests, do not add up. The demo
deployment gives a function 1,024 MB in all, less than the costliest files need.

### How much formulas can read

The file limits do not bound what formulas read: a 20 KB file can hold thousands of formulas that
each read a million cells. So before it recalculates or traces, the engine counts the work, without
expanding a range ([`formula.ts`](../src/engine/xlsx/formula.ts), "The formula budget"), and stops at
one million units. A unit is what one empty cell read costs the calculation engine (about 650 bytes).
A range no other formula reads costs a unit for every 8 of its cells. A range another formula already
reads costs only time, since the calculation engine keeps one copy of it, and is counted by what the
function reading it was measured to cost per call ([`recalc.ts`](../src/engine/xlsx/recalc.ts),
`READ_COSTS`): a unit for every 32 cells read by `COUNTIF`, `SUMIF`, `SUMIFS` and the other
conditional functions, the costliest measured (about 0.16 to 0.25 microseconds a cell); about a fifth
of that by `SUM`, `AVERAGE`, `MAX` or `INDEX`; a lookup (`VLOOKUP`, `MATCH`) by the rows it
searches; and a function not measured as the costliest. A range one row longer than one already read
from the same start (a running total, `SUM($A$1:A9)`) is built from the shorter one, so it costs its
new row and 64 more cells, not its whole length. A whole column or row counts at the used size of its
sheet. A range written out past the data, such as `SUM(B1:B1048576)` from selecting to the bottom
of the sheet, is cut where the data ends too, when nothing can change by it: it is a whole argument of
a function that skips empty cells (`SUM`, `SUMIFS`, `SUMPRODUCT`, `COUNT`, `AVERAGE`, `MAX`, `MIN`,
the statistics ones), and every range cut keeps its shape beside the others. `COUNTBLANK`, `ROWS`,
`INDEX`, `MATCH`, the lookups and arithmetic on a range (`AVERAGE(B1:B1048576+0)`) are not cut,
since the empty cells count there. An edit evaluates the workbook twice and has the whole budget; a
merge evaluates it four times and has half.

Beyond the budget the file is still accepted and nothing is recalculated. Every formula a change
reaches (found by testing the changed cells against the areas each formula reads) keeps Excel's
value, marked not recalculated, and the file asks Excel to recalculate when it opens; nothing is
written as if it were current. The merge still finds which change on one side feeds a cell the other
changed. The diff view's "what feeds this" is not traced, and says so.

Where recalculation stops, for six ordinary shapes, found by building each at every size and
timed near the edge on this machine with other work running (the time is the whole operation from
the files, the memory the process's peak, not its growth; the bar's own figures, under its 1.25 GB
heap cap, are in [RESULTS.md](../benchmarks/engine/RESULTS.md)). Each is a
bar case at its edge (`recalc-shape-…` in [`cases/recalc-shapes.ts`](../benchmarks/engine/cases/recalc-shapes.ts)),
and [`recalc-shapes.test.ts`](../tests/cli/recalc-shapes.test.ts) checks that one step past each,
the engine stops.

| Shape                                                                                          | Typing one number: largest recalculated | Merging: largest recalculated | Stopped by                           |
| ---------------------------------------------------------------------------------------------- | --------------------------------------- | ----------------------------- | ------------------------------------ |
| `SUMIFS` summary: 300 keys, each `SUMIFS($B:$B,$A:$A,key)` over a data sheet                   | 51,772 data rows (16.9 s, 465 MB)       | 25,882 (17.4 s, 456 MB)       | the budget                           |
| Whole-column `VLOOKUP`: a price list of 2,000 rows, one lookup per row of another sheet        | 20,808 lookups (13.8 s, 316 MB)         | 10,391 (15.4 s, 313 MB)       | the budget                           |
| `INDEX`/`MATCH` grid: 12 months by key, each cell `INDEX` of the data by two `MATCH`es         | 926 keys (14.4 s, 287 MB)               | 654 (15.2 s, 289 MB)          | the budget                           |
| Running totals: `SUM($A$1:A2)`, `SUM($A$1:A3)`, …                                              | 117,677 rows (7.6 s, 956 MB)            | 58,854 (11.9 s, 875 MB)       | the budget                           |
| A chain of sheets: 1,000 rows each reading the same row of the sheet before, a total on each   | 499 sheets (11.4 s, 1,245 MB)           | 146 (12.5 s, 856 MB)          | the cell limit; a merge's size limit |
| A table with a totals row: item, quantity, price, amount = quantity × price, `SUBTOTAL(109,…)` | 124,998 rows (17.8 s, 1,388 MB)         | 56,453 (23.7 s, 1,150 MB)     | the cell limit; a merge's size limit |

A `SUMIFS` or a lookup over whole columns on every row of the same table (`=SUMIFS($B:$B,$A:$A,A2)`
filled down) grows with the rows squared: it is recalculated up to about 3,990 rows when typing and
2,790 when merging (the bar's `applyEdits-shared-ranges` and `merge-recalc-shared-ranges`). The diff
view counts each read in full, so it stops tracing that shape at about 2,000 rows.

### How large a merge can be

The largest of a merge's three workbooks may count 300,000 cells, each formula counted twice,
every 200 characters of text as one more cell, and every empty cell that holds only a format (a
`<c>` with a style and no value, which ExcelJS holds and writes like any cell) as a cell. An
ordinary workbook can be past it: 60,000 rows of 5 columns, one of them a formula, counts 360,000
(300,000 cells and 60,000 formulas counted again) and is refused; at 50,000 rows it counts 300,000
and is merged. Past it the merge is refused before any work, with a
message that says so and what to do: the three can still be compared and reviewed, and the draft's
changes made in Excel on top of Main.

It is one of the limits, `mergeCells` (`COUNTERSIGN_LIMIT_MERGE_CELLS` on a server, see
[configuration](configuration.md#limits-on-a-file)), so a smaller server can lower it. The default
was measured for the default worker memory, as below: raised without giving the workers more
memory, a merge that would have been refused runs out of memory instead.

The budget comes from trying shapes on the 1.25 GB heap. A merge holds the three models, two diffs,
the plan, the merged model and its calculation, then writes the file and reads it back; a formula
costs about what a second cell does, text about 12 bytes a character, and one sheet more than the
same cells over several, as the patch writer holds a sheet at a time. Before the budget, a merge of
one sheet of 480,000 cells (160,000 formulas) ran out of memory after 58 s, and at 300,000 cells took
26.8 s and 1.69 GB; on the same machine, after the memory was cut (the writer reads only the draft's
rows it takes, indexes only what lies outside the cells to move ranges, and checks the inputs for
faults only when the written file shows one), one sheet of 399,000 plain cells took 28.5 s and a
1,334 MB peak and of 498,000 still ran out. At the budget the worst shapes found, in
[`cases/merges.ts`](../benchmarks/engine/cases/merges.ts), take 11 to 20 s and grow memory by 500 to
780 MB in the bar (11 December 2026): plain cells, 200 characters of text a row, a third formulas,
both sides changing every other row, and the whole workbook rebuilt.

The review of 10 December tried seven more shapes, each just under the budget, merged, written, read
back and checked ([`cases/budget-shapes.ts`](../benchmarks/engine/cases/budget-shapes.ts)), measured
in one run of the bar on 11 December 2026:

| Shape at the budget                                                                   | Time   | Memory growth |
| ------------------------------------------------------------------------------------- | ------ | ------------- |
| `SUMIFS` over two whole columns on every row (3,900 rows, the recalc guard)           | 12.6 s | 91 MB         |
| a rolling `SUM` of the last 100 numbers on every row                                  | 15.0 s | 633 MB        |
| two empty cells with a format after every row of values                               | 7.5 s  | 389 MB        |
| many sheets of 1,000 rows, both sides changing each                                   | 7.2 s  | 192 MB        |
| 80 columns, Main inserting a column near the left                                     | 11.4 s | 477 MB        |
| one shared formula down a whole column                                                | 13.8 s | 377 MB        |
| the shared formula, both sides changing every other row, a row each added and removed | 16.9 s | 579 MB        |

All are within 30 s and the 1,382 MB memory line. Two causes were found and removed on the way: the
shared-formula shape took 24 to 26 s because the checks copied a shared formula group's list of
cells each time they added one (now 13.8 s); and the review's
shape of formatted empty cells grew memory by 1,351 MB because those cells were not counted: they
are now, and its 487,855 cells are refused before any work.

## 9. Files the engine refuses

Only `.xlsx`, `.xlsm` and `.docx` are accepted. Macros in an `.xlsm` are compared as one
whole, not line by line: a changed macro project is named. A merge takes it from the side that
changed it; a removal, or both sides changing it, keeps Main's and is named. Every writer writes
the macro project it keeps byte for byte ([`macros.test.ts`](../tests/engine/macros.test.ts)). Old binary files
(`.xls`, `.doc`), binary workbooks (`.xlsb`) and password-protected files are refused at upload. A
workbook whose sheets are kept under part names other than `xl/worksheets/sheetN.xml` is refused:
ExcelJS does not read them, and they would be left out; saving the file again in Excel names the
parts the usual way. Parts numbered in another order than the sheets are read through the workbook's
relationships. The main part must be where Excel and Word keep it, `xl/workbook.xml` or `word/document.xml`: spelled in another case (`xl/Workbook.xml`) or with a plain character percent-escaped it is the same part and is read, and written back under its own spelling; under any other name (`word/document2.xml`, `a/xl/workbook.xml`) the file is refused in plain words, as the engine reads the parts around it at fixed places ([`main-part.test.ts`](../tests/engine/main-part.test.ts)).

The engine has one reader of an uploaded file
([`archive.ts`](../src/engine/common/archive.ts)). It reads the archive's directory once, inflates
every part once with a cap at the size it declares and checks its checksum, and scans once every XML
part that one of the engine's readers or writers parses
([`xml-scan.ts`](../src/engine/common/xml-scan.ts)), counting what the file declares as it goes. No
parser is ever given the uploaded bytes: ExcelJS, the document reader and the writers get only the
parts this reader verified and scanned. A part no reader parses (custom XML, the calculation chain,
printer settings, embedded objects) is carried as verified bytes, never given to a parser. Every
writer copies a part it did not change as the compressed bytes the upload held, and compresses only
what it changed. A file is refused, with a message naming the limit or the problem, when it goes past
one of these limits:

| Limit (default)                                   | Counts                                                                                                                                   |
| ------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------- |
| `zipEntries` (10,000)                             | parts in the archive                                                                                                                     |
| `uncompressedBytes` (80 MB), `partBytes` (64 MB)  | the size of all parts, and of the largest, unpacked                                                                                      |
| `elements` (2,000,000), `depth` (256)             | XML elements in all scanned parts together, and how deep they nest                                                                       |
| `text` (24,000,000)                               | characters of text, counted before any parser runs: every shared string (used or not), inline string and formula, a document's text      |
| `sheets` (500), `cells` (500,000)                 | sheets, and stored cells; the cells of merged ranges are bounded apart, at the same limit                                                |
| `rows` (1,572,864)                                | the last row of each sheet, added over the sheets: one and a half sheets' height, so a sheet reaching the last row can sit beside others |
| `columns` (524,288)                               | the last column a cell or merged range of each sheet reaches, added over the sheets                                                      |
| `styledRows` (50,000)                             | rows formatted as whole rows, each of which ExcelJS gives a copy of its style                                                            |
| `themeBytes` (1 MB)                               | the workbook's theme parts together, which ExcelJS keeps as text and writes into every workbook it saves                                 |
| `mergedRanges` (10,000)                           | merged ranges in a workbook                                                                                                              |
| `stringLength` (32,767), `formatLength` (255)     | one text and one number format; these are Excel's own maxima                                                                             |
| `documentNodes` (600,000), `paragraphs` (100,000) | XML nodes (elements, attributes and runs of text) in a document's text part, and its paragraphs                                          |

Each limit bounds something the parsers allocate or loop over. ExcelJS creates an object for every
cell of a merged range, so a single `<mergeCell ref="A1:J1000000"/>` would otherwise cost it
gigabytes; merged ranges are counted against the cell limit apart from the stored cells. It would
do the same for a data validation's and a defined name's range, so it is not given those: the
engine reads them itself, and they cost nothing however far they reach (templates validate whole
columns, and a 39-cell template once counted as 1,049,275 cells); it creates a column object for
every column up to the last one used; it walks every row up to the last when it writes a workbook;
and it checks every merged range against all the others in its sheet. A column format that spans
every column (`<col min="1" max="16384">`, what Excel writes after formatting whole columns) would
make it build 16,384 column objects per sheet, so in the copy of a sheet ExcelJS is given, column
formats are clipped to the last column the sheet's cells and merged ranges reach. They count towards
no limit. The patch writer keeps them as they were; the rebuild writer keeps them up to that column.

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
directory is ZIP64 (Excel and Word do not write it for a file this size; the message asks the person
to open the file in Excel or Word, save it and upload the saved copy), when a part is compressed with
a method Office does not use, or when it is damaged. A Unicode Path field that repeats the name
(JSZip writes one for every non-ASCII name) is read, and so are local headers that defer their sizes
to a data descriptor or give them in a ZIP64 field, as streaming writers do. Archives inside a file
(such as embedded workbooks) are never opened, so a nested bomb or a quine stays inert. There is no
limit on how much a file compresses: Office files with large blank images compress a thousand times,
and the size limits stop a zip bomb whatever its ratio.

An XML part that a reader parses must be the plain XML Office writes: UTF-8 (a byte order mark is
allowed), no document type declaration, no entities beyond XML's five, attribute values quoted, and
in a worksheet every row and cell giving its reference (`r`). An unescaped `>` in an attribute value,
which XML allows, is read. The trade-off is the reference: the format lets a writer leave `r` out,
and a sheet that does is refused, not misread. ExcelJS 4.4 writes `r` on every row and cell, in its
buffered and its streaming writer; Excel, LibreOffice, Google Sheets, SheetJS and openpyxl could not
be run here, so whether any of them leaves `r` out was not checked. ExcelJS escapes `>` in
attributes (`formatCode="[&gt;100]0"`); what Excel writes there was not checked either.

## 10. The demo has no sign-in, and nothing is sent by email

An instance has accounts: a person signs in with an email address and a password (kept as a scrypt
hash), the browser keeps a session cookie, and scripts use API tokens. What a person may do in a
workspace follows their role there, and sign-ins, role changes, invitations and the like are written
to an audit log. No email is sent: an invitation or a password reset is a link that an administrator
or the operator's command line makes and someone passes on by hand.

A demo server (`COUNTERSIGN_DEMO=true`) has no sign-in: a menu switches between five sample people,
so one browser can author, review and approve, and anyone who can reach a demo server can act as any
of them. Run one only with sample data.

## 11. One process, files in memory

The server is a single Node.js process with SQLite and an in-memory cache of parsed files. It does not
scale horizontally, and two server processes on the same data folder would each keep their own cache.
Each upload is held in memory while it is parsed, which bounds file size (uploads over 100 MB are
refused). The database schema is not migrated: a database from an older layout is refused with a
message to run `npm run reset`.

## 12. What stamps and signed evidence prove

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

## 13. Checks are a fixed set

Five checks are built in (three for workbooks, two for documents) and run in the server process. There
is no way to add a check without changing the code. The remote runner and the streaming file store in
`src/server/checks` and `src/server/storage` are unconnected stubs that show where those would go.

## 14. The browser suite runs locally only

`npm run e2e` drives the app in a local Google Chrome and has been run on macOS only. It is not part of
CI, because it has not been tried on a hosted runner.
