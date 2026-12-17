# How the diff works

This document explains how two versions of a workbook or a document are compared, how a three-way
merge is built from two such comparisons, how the merged file is written, and how the result is
checked. The examples come from the seeded demo; the paths in brackets (`/cr/13`) open them on a
freshly seeded demo at http://localhost:4300.

The code is in [`src/engine/xlsx`](../src/engine/xlsx) and [`src/engine/docx`](../src/engine/docx),
with the alignment both use in [`src/engine/common/align.ts`](../src/engine/common/align.ts).

## Workbooks

### Reading a workbook

[`parse.ts`](../src/engine/xlsx/parse.ts) reads an .xlsx with ExcelJS into a plain model: for each
sheet, its cells keyed by row and column, each with its formula (if any), its value (the value Excel
cached for a formula), its number format, the text Excel would display, and a short fingerprint of
its visual style (font, fill, border, alignment). Everything after this step works on that model, not
on XML, so the diff does not depend on how Excel happened to lay out the file.

A shared formula is stored once, in its first cell. Each other cell of the group gets that formula
moved to it as Excel fills it, by the engine's own reference scan (`formula.ts` `scanRefs`, the same
scan every later step uses). Only real references move. Text in a string literal (`"WD1"`), a quoted
sheet's name, a structured reference's column name and a defined name stay as written.

### Matching sheets

Sheets are matched by name first. Sheets left over on both sides are compared by content: each cell
becomes a signature (the formula with every reference replaced by a placeholder, or the value), and
two sheets whose bags of signatures overlap by at least half (Jaccard similarity 0.5) are the same
sheet renamed. Anything still unmatched was added or removed.

### Aligning rows and columns

If a row is inserted near the top of a sheet, every cell below it moves down one row. Comparing
`B10` with `B10` would then report every one of those cells as changed. So before comparing cells,
the engine decides which row of the old sheet is which row of the new one, and the same for columns.

Alignment works on sequences: one signature per row. A row's signature joins the signatures of its
cells, where a formula is written in relative terms (R1C1 style: "the cell two columns to the left",
not "`D7`"). A formula filled across a row, or one that moved down because a row was inserted above
it, therefore has the same signature wherever it sits.

[`alignSequences`](../src/engine/common/align.ts) aligns two such sequences in two passes:

1. **Exact anchors.** The longest common subsequence of the signatures. Identical rows that appear
   in the same order on both sides are paired. (For very large sheets, where the LCS table would
   exceed six million entries, it uses signatures that occur exactly once on each side instead, as
   patience diff does.)
2. **Gaps.** Between two anchors there may be rows on both sides that are not identical. They are
   paired by similarity with a small dynamic program that maximises total similarity, where a pair
   counts only if its similarity clears a threshold. Unpaired old rows are deletions, unpaired new
   rows are insertions.
3. **Shifts undone.** A row inserted and one deleted with only paired rows between them (at most 16) move those rows by one, which no single Excel edit does. They are paired by position
   instead, each row changed in place, when every row is still like the row at its place and
   together they score at least as much (an exact row counts one). A row typed to equal the row
   above it at the starting point is then that row edited, not the row above moved down a row.

Three refinements place rows a side put in or took out where they are (the real-file run, report
2). Each was a merge of edits that did not touch, which asked conflicts or reported rows gone:

- **Displaced anchors.** A run of exact anchors is dropped when its offset (new row less old) differs
  from both neighbouring runs' offsets by at least its own length, and each of its rows is wholly
  like the row the neighbours' offset would pair it with. Below a row put in, a block of formulas
  that reads rows above it changes every relative signature, and one formula can then match
  another by chance (`=A111` at one row reads, relative to it, as `=A95` at another). The gap is
  paired by similarity instead. A sorted record is never dropped this way: it is not wholly like the
  row at its old place.
- **Formulas written alike.** Row similarity gains up to 0.01 for formulas whose text is the same,
  character for character. That is never enough to pair two rows, but it breaks a tie: below a row
  taken out, a column of one formula shape all look alike, and the rows that keep their text are
  the same rows.
- **What a row reads elsewhere.** Rows equal by signature, or every row of a gap too large to pair by
  similarity, cannot place a block put in or taken out among them. A sheet of one formula filled
  down is like this, and so is one where a range down the sheet ends a row sooner and changes every
  row. The block then goes where the most pairs read the same cells on other sheets, because a row
  that moved still reads what it read.

Row similarity is the share of cells (by formula shape or value) that agree, with text cells weighted
three times, because a row's label says more about its identity than one number in it. Two rows
with the same label (the first text cell in the row) get at least 0.65, which clears every
threshold: a row whose every formula was rewritten is still the same row. Columns are compared the
same way, mixing formula shapes (80%) with values (20%), because a time series often has the same
formula in every column and only the values tell them apart.
A label more than one row holds (Cash and Revenue down a journal) names no record, so a row holding
one is scored like any other: its text is not weighted three times, and another label with more
changed besides is not by itself another record. Any other value repeated down its column still
counts here (only the key rule below sets repeated values aside): measured on every sweep workbook
and mutation, giving them no weight split no rows and joined only 18, but it swapped the rows of a
sheet of small repeated numbers (side-changed test), so it was not adopted.

A cell an array formula spills into holds the formula's output, not a value anyone typed, so it is
compared by the formula and its place in it: a row whose input changed, with the array's value beside
it, is the same row ([`spilledCells`](../src/engine/xlsx/align.ts)). The merge and the self-check
compare such a cell the same way. A row with no label whose every cell one side changed is still
taken for a row deleted and another inserted; in a merge where the other side edited it, that is a
conflict worded as a deletion ([limitations](limitations.md#4-what-a-merge-compares-and-what-it-carries-whole)).

Where a sheet holds records, their identity is decided by a key before similarity
([`byKey`](../src/engine/xlsx/align.ts)). In each block of rows, a column is a key when its values are
constant (numbers, dates or text, not formulas), unique and non-empty over at least three
consecutive rows of the starting point, and at least two of those values are still there in the new
version. A column numbering its rows (1..n or n..1 in row order, on either side, as a "No." column
renumbered when rows come and go) is where a row stands, not which record it is: never a key, and
where every number of it on both sides is such a numbering, rows are not compared by it. Of the
keys left, the most persistent is chosen; then text over numbers; then the one whose pairing keeps
more of the rest of each row together. Where a key exists, rows pair by key: a row whose key
changed pairs only with the row at its place, and only when no other row holds that key, and a row
is never paired with one whose key belongs to another row. A key that two new rows share is not
used. A pairing by key is kept only where the paired rows agree in their other cells (values
repeated down a column aside) at least as well as the alignment's pairing did; a number key, only
where they agree better, since a number may be a value typed over another's. So relabelling a record, or a delete and an insert beside an edit,
pairs each record with itself. Where no column is unique, similarity above decides.

Rows and columns depend on each other: to compare two rows you need to know which columns line up.
[`alignSheets`](../src/engine/xlsx/align.ts) aligns columns over all rows, then rows over the paired
columns, then columns again over the paired rows, then rows again.

Past the end of the data, nothing is inserted. A sheet's size is counted from its cells, so a cell
typed below the last used row adds rows to the count, but they are rows typed into, not rows put in
above what lies beyond. A data validation, a conditional format, a merged range or a name past the
old end moves only as far as the last paired row did, less the rows deleted after it. On a sheet
that had no cells, it does not move at all. For the same reason, a last column (or row) that lost
all its cells to a deleted row (or column) is not taken as deleted: it is paired with the position
it keeps past the new end. A row edit that deletes a row below the data moves what lies past it up,
as inserting one there moves it down. `tests/engine/typing-against-rows.test.ts` checks this over
every real workbook. One side types at three distances below the data, on up to three sheets, and
the other inserts or deletes a row inside the data or below it. The merge must have no conflict,
every such address must land where the row change alone puts it, and every typed cell must move
with its row only when the row change moved cells.

The thresholds (`ROW_THRESHOLD`, `COLUMN_THRESHOLD` and their equal-gap variants in `align.ts`) were
set against the seeded change requests, which cover each kind of structural change. The unit tests in
`tests/engine/xlsx-engine.test.ts` (small workbooks) and `tests/engine/kinds-at-size.test.ts` (the seeded
12-sheet model) fail if a change of thresholds makes any of those kinds come out differently.

![Rows inserted and deleted on the rent roll, tinted across the row and labelled at the row number](images/rows-inserted-and-deleted.png)

### Rewriting the old formula

Once rows and columns are aligned, each sheet has a map from old positions to new ones (`AxisMap` in
[`formula.ts`](../src/engine/xlsx/formula.ts)). Before comparing an old formula with a new one, the
engine rewrites the old formula's references through those maps, the way Excel rewrites formulas
when you insert or delete a row: `=SUM(K5:K53)` becomes `=SUM(K5:K54)` if one row was inserted inside
the range, a reference to a deleted cell becomes `#REF!`, and a reference to a renamed sheet takes the
new name. Only if the rewritten old formula differs from the new one is the cell a formula change.

This is why a request that inserts a column on the rent roll and deletes another (`/cr/17`) reports
exactly that: _1 column inserted, 1 column deleted_, and no formula changes, although every formula
that reads the rent roll to the right of those columns now has different text.

### Classifying a changed cell

[`classify.ts`](../src/engine/xlsx/classify.ts) compares each aligned pair of cells:

| Old cell | New cell | Result                                                                                                                                                  |
| -------- | -------- | ------------------------------------------------------------------------------------------------------------------------------------------------------- |
| formula  | formula  | **formula** if the rewritten old formula differs; else **recalculated** if the value differs; else **formatting** if the number format or style differs |
| formula  | constant | **formula**, flagged as _typed over_ (a hard-code)                                                                                                      |
| any      | formula  | **formula** (added)                                                                                                                                     |
| constant | constant | **input** if the value differs; else **formatting** if format or style differs                                                                          |

Two numbers are equal when they differ by less than a billionth of the larger one (or by less than
10⁻⁹ when both are smaller than 1), because Excel and HyperFormula round the last digits of long
calculations differently. A formula that calls a
volatile function (`NOW`, `TODAY`, `RAND`, `OFFSET`, `INDIRECT`, and a few more) is never reported
as recalculated, since its value changes every time the file is opened.

Inputs and formulas are what someone did. Recalculated cells are the effects. A typical change
request has a handful of the first and hundreds of the second: the Bayview rent growth request
(`/cr/13`) is _120 formulas, 994 recalculated; 2 rows inserted_.

### What a comparison counts

The counts and the one-line summary are taken from what the comparison lists, never counted
apart from it ([`diff.ts`](../src/engine/xlsx/diff.ts)). Every row or column inserted or deleted
inside the data is a change, an empty one too: an empty column inserted moves every cell and table
after it. Past the end of the data an empty line is not a line
([`pastTheEnd`](../src/engine/xlsx/align.ts), the rule the merge keeps for records added past the
end): one row typed at row 7 of a four-row sheet is _1 row added at the end_, not three rows
inserted, and rows 5 and 6 are where they were. A line that holds something past the earlier
version's end is listed as added at the end (`atEnd`) and counted apart (`rowsAdded`,
`colsAdded`); one that held something and is gone is deleted. A
table (Insert > Table) that changed is an item of its own, saying what it is now, for example
_named Sales; covers A1:C12 on Data; columns Name and Amt; a header row and no totals row_. A
table that only moved with inserted or deleted rows and columns is not listed
([`tables-diff.ts`](../src/engine/xlsx/tables-diff.ts)). What the model holds that no list has
an item for (column widths, merged cells, the date system, precision as displayed, the parts
beyond the cells) is named after the counts as _also different: …_
([`also-different.ts`](../src/engine/xlsx/also-different.ts)). Two guards hold this over every pair of real
files and every mutation the sweep makes
([`comparison-complete.test.ts`](../tests/engine/comparison-complete.test.ts)). On the comparison
before this rule they found 56 pairs of workbooks and 207 pairs of documents whose counts left out
what the grid showed, and 1,102 pairs called equal that were not.

After the models, the packages are compared ([`residue.ts`](../src/engine/xlsx/residue.ts) for
workbooks, [`residue.ts`](../src/engine/docx/residue.ts) for documents). Every part, and every
block of the parts the model reads, is compared in a canonical form, less what the model accounts
for and less a short named list of noise ([limitations](limitations.md#what-a-comparison-leaves-out)).
The earlier version's rows, columns, blocks and positioned parts (tables, drawings, charts) are first
moved into the later one's layout, so what only moved with an inserted row is no difference. Each
cell is compared by everything its format says (font, size, borders, alignment, protection), not
only the bold, italic and colours the cell list shows. A document is compared paragraph by paragraph
as the diff paired them, for what a paragraph holds beyond its text and markup: the codes of its
fields, where its links point, the bytes of its pictures, the text of its comments, text boxes and
tracked deletions. What is left is named through a table of phrases (_the page setup on “Rent”_,
_hidden rows on “Rent” (row 3)_, _the codes of fields in paragraph 4_), or by the place it is in
(_something else on the sheet “Rent”_). So _No changes_ is said only of two files alike in all but
that noise. A mutation guard holds this: every real file, and the sweep's mutations of a few, are
changed at random one place at a time (an attribute, the text of an element, an element taken out, a
binary part's bytes), and each changed file is refused, or found different, or changed only where a
rule of the noise list says
([`package-complete.test.ts`](../tests/engine/package-complete.test.ts)). On the comparison before
it, the review's 22 pairs were each called _No changes_
([`package-differences.test.ts`](../tests/engine/package-differences.test.ts)).

One number says how many changes a comparison holds: `counts.changes`, the number of entries it
lists. For a workbook that is one per sheet added, removed or renamed, one per cell change
(recalculated values too, as the summary names them), one per row or column inserted or deleted,
one per item of every item list, tables included, and one per _also different_ phrase. For a
document it is one per paragraph or table changed, added or removed, one per move (counted once),
one per header, footer or note item, and one per _also different_ phrase. It is 0 exactly when the
summary is _No changes_, and the server shows it rather than adding up counts of its own.

Every other number a page shows about a comparison is a count of its own, taken from the lists the
same way, so nothing outside the engine adds counts up. On a workbook and on each sheet: each kind
of cell change; `formulaOnly`, formulas changed and not typed over; rows and columns inserted,
added at the end and deleted, and `linesInserted` and `linesDeleted` for all of them; `edits`,
every change but recalculated values; and `changes`, the sheet's entries (one more for a sheet
added, removed or renamed). The sheets' `changes` add up to the workbook's with `items` (the
entries of the item lists) and `alsoDifferent` (its phrases), which belong to no sheet. On a
document: each kind of paragraph change, the words added and removed, `items` (headers, footers
and notes) and `alsoDifferent`. The guard checks every one of them against the lists for every
pair ([`comparison-complete.test.ts`](../tests/engine/comparison-complete.test.ts)). The
parts beyond the cells leave out the custom document properties, where Countersign keeps its stamp
([`stamp.ts`](../src/engine/stamp.ts)), so a file and the same file stamped are _No changes_.

### Runs

Adjacent cells that changed the same way are one entry ([`runs.ts`](../src/engine/xlsx/runs.ts)).
"The same way" means: the same formula before and after in relative terms, the same typed value, or
the same number format change. Every recalculated cell is the same kind of change, so a block of
recalculated cells is one run.

In `/cr/13` the monthly rent formula changed in each of 120 months:

```text
before  ='Rent Roll'!$J$54/12*(1+Assumptions!$B$24)^(B$4-1)
after   ='Rent Roll'!$J$54/12*INDEX('Annual CF'!$B$6:$K$6,1,B$4)
```

That is one entry, _Gross potential rent · B7:DQ7 · 120 cells_. In `/cr/15` the twelve monthly
operating expense formulas were overwritten with the property manager's numbers; that is one entry,
_Operating expenses · B12:M12 · 12 cells_, flagged as typed over, and the _No formulas replaced by
typed numbers_ check fails on it.

![The 120-month rent formula change in /cr/13: one entry in the list, the run outlined in the grid, the formula before and after](images/formula-run.png)

### Labels

Every change is shown with a label built from the sheet itself
([`labels.ts`](../src/engine/xlsx/labels.ts)): the text to the left of the cell in its row, and the
header above it in its column, for example _Golden Gate Dermatology · Rent ($/SF)_. A cell that is
itself a label gets no heading appended. Labels are a reading aid only; nothing is matched by them
except rows and columns inside an alignment gap.

### Tracing an output to its drivers

A key output (say levered IRR in `Summary!B20`) is recorded by position and followed through every
later version with the same alignment maps, so it stays on the same cell when rows are inserted
above it. For two versions, the engine reads the output on both sides and reports the change, in
basis points for percentages.

To say _why_ it moved, [`trace.ts`](../src/engine/xlsx/trace.ts) takes the direct edits of the diff
(input runs, formula runs, typed-over runs, inserted and deleted rows and columns, added and removed
sheets; never recalculated cells, which are effects) and walks formula references backwards from the
output. An edit drives the output if one of its cells is reachable. Deleted rows only exist in the
old workbook, so they are traced there. In `/cr/13`, levered IRR moves from 11.0% to 11.6% (+58 bps)
and the drivers are the 120-month rent formula run and the two rows inserted on _Annual CF_ that it
reads. In `/cr/14` a single formula, the exit value in `Returns!L9`, drives every output that moved.

![Key outputs of /cr/14, each with the edit that drives its move](images/outputs-driven-by.png)

What it cannot follow: references built at run time (`INDIRECT`, `OFFSET`), whole-column and
whole-row references such as `A:A`, references into other workbooks, and defined names. Ranges are
expanded up to 20,000 cells per formula. An output that moved without a driver found is shown as
moved with no explanation rather than with a guessed one.

## Three-way merge

A merge has three versions: the **base** (the Main version the draft started from), **Main** now,
and the draft's **head**. [`merge.ts`](../src/engine/xlsx/merge.ts) diffs base → Main and base →
head with everything above, then combines them in base coordinates: sheets first, then rows and
columns ([`merge-axis.ts`](../src/engine/xlsx/merge-axis.ts)), then cells
([`merge-cells.ts`](../src/engine/xlsx/merge-cells.ts)). The result is a merged model and a plan
([`plan.ts`](../src/engine/xlsx/plan.ts)) recording where every row, column and cell style came from,
which the writers follow.

**Sheets.** A sheet added on one side is added. A sheet removed on one side is removed, unless the
other side edited it, which is a conflict (_delete the sheet_ or _keep it with the edits_). Both sides
renaming the same sheet differently is a conflict. Two different sheets that would take one name (sheet names do not depend on case: Main renames T to "q2" while the draft renames S to "Q2", or adds a sheet "Q2") is a conflict too: one keeps the name, the other its own name (or "Q2 (2)" for an added sheet), and neither sheet's content is lost. Both sides adding a sheet of one name with different contents is asked: Main's, the draft's, or both, the draft's as "Q2 (2)" with its formulas pointing at it there.

**Renames carried.** Excel renames every reference in a workbook when a sheet, a table or a table
column is renamed, so each side writes its own names; the merge does the same for the other side.
A formula the draft added with `Table1[Amt]`, where Main renamed the table to Sales, arrives as
`Sales[Amt]` ([`renames.ts`](../src/engine/xlsx/renames.ts)). A side's table is the starting point's
by its id, which Excel keeps through a rename, and each column by its id the same way. When both
sides renamed the same table or column, Main's name stands. A defined name one side deleted, or a
table or table column the other side removed, that a side's new or edited formula uses is a conflict
naming the formula and what it uses: _keep it as merged_ (as `#NAME?` or `#REF!`, which Excel
opens as it is), _clear the cell_, or a typed value.

**Rows and columns.** For each base row, each side either kept it (at some position) or deleted it,
and each side may have inserted rows in each gap between base rows. The merged order is: for each
gap, Main's insertions then the draft's, with identical insertions from both sides collapsed into
one; then the base row itself, unless a side deleted it. A deletion wins unless the other side edited
a cell in that row, which is a conflict (_delete the row_ or _keep it with the edits_). When the
deleting side put rows of its own in that place (it replaced the row) and the other side edited it,
the conflict offers _the draft's row_, _Main's row_ or _both_ (Main's first), the replacing side's
first. When both sides replaced the same rows differently, only one side's can stay. Every option of
these replace conflicts lists the rows it writes, in the order it writes them.

**Two readings of one side's rows.** Some changes read two ways about equally, and an edit the other
side made lands on a different record in each. Inputs pasted one row up (a rolling window) are new
values typed down one column, or the top row deleted and one added at the end; two names swapped are
names corrected in place, or the two records moved past each other. Where the other reading takes
about as few edits as the one chosen (at most 1.25 times as many, plus one: a row deleted or added is
one edit, and so is each run of cells changed down one column, so a pasted block is one) and the
other side changed a row whose record differs between them (a cell typed, the row deleted, a row
inserted beside it), the merge does not choose: the conflict names both readings, as a person would
say them (_Main either dropped the first entry (row 2) and added one at the end (row 7) or moved the
Amount values up a row; this draft changed row 4_), in each side's own row numbers, and offers each:
_follow_ (the edit goes with its record) or _stay_ (it stays on its row), each listing the rows it
writes, which are exactly the rows written. Each disputed block is asked on its own. A stretch starts
at any row deleted or added, whatever was inserted above it, and is read in place only where each row
keeps its shape (the same cells filled, the same formulas, only typed values changed: a header is
never read as retyped into a title), and never where a row would take another row's name. How many
columns changed does not matter; how close the readings are does. Two columns moved up a row together (an invoice number and its amount) is records moved whole, the other reading needing two pastes that happen to agree, so nothing is asked. Where the two are equally good
(inputs moved up a row against an entry dropped and one added) the merge asks, even where a person
would see the answer at a glance. Where the other side changed nothing in the disputed rows, the merge chooses as before.

**Records moved.** A row a side moved (every cell the same as one row it deleted, and no other; or,
failing that, the one deleted row it holds most cells of, at least two, with at most a quarter
changed) is that record moved, and each record appears once in the merge
([`moves.ts`](../src/engine/xlsx/moves.ts)). The other side's edits of it go with it, and nothing is
asked (a sort); where both changed the same cell of it, the same change agrees and a different one is
a cell conflict at the record's place. A record one side deleted and the other moved is deleted, or a
conflict (_delete the row_ or _keep it_) where the mover also edited it. Where both sides moved rows
and the records both hold end in the same order, that is one order: Main's arrangement of it, with
the draft's edits laid on Main's rows. Where they end in different orders and some record moved on
both sides, the merge asks whose order (_Keep Main's order_ or _Keep the draft's order_), each option
listing the rows where the orders differ; the other side's moves are undone and its edits laid on
the winner's rows. Different records moved by each side are combined. Whatever a block of rows taken
from one side by a decision holds, a record's moved copy is left out where its own line stays, and
its own line stays where a decision left its copy out; the self-check is told which rows these are.

A reference to one cell of a moved record follows the record: a line of any version the merged rows
left out because its record moved (its old place, or a moved copy a decision left out) is named on
the one merged line that holds the record, so a formula pointing at it points there rather than at
`#REF!`. A formula a side left exactly as the starting point typed it, while that side's rows moved
under it (a sort, which Excel does not move references for), is that side's untouched: the other
side's edit of it is taken, unasked, and where neither edited it, it reads as the sorting side's
file does.

**Ranges over records.** A range in a formula that all three versions hold in one shape, where each
side changed its ranges only by its own rows (inserting, deleting, moving, sorting), covers every
record any version's range covered ([`range-records.ts`](../src/engine/xlsx/range-records.ts)): a
footer `SUM` covers a record Main inserted next to its last row while the draft deleted that row,
and a sort or a move on one side and an insertion on the other leave none out. Moving a range by its
two end rows alone, as before, could leave records out silently. The self-check holds every such
range to the same rule by its own pairing of rows: the records each side's range covered and the
merged file kept are inside the merged range, and nothing else is.

Each range inside a formula is placed on its own, apart from the rest of the formula's text. A side's
own edit of the text, such as a wrapper (`ROUND(…, 0)`) or a constant (`*1.1`), is merged as text,
and each range in it still covers the records. If both sides edited the text differently, the merge
asks as before. A range a side lengthened or shortened itself keeps that side's intent, and it also
takes in rows the other side inserted strictly inside the starting point's range, next to a record
it keeps. Where a range is stored decides nothing: a formula on another sheet, a defined name, a
conditional format, a validation, a print area, an autofilter and a chart series all map their rows
as records, by the record identity the moves give (a sorted record is where the sort put it). The
self-check holds names, conditional formats and validations to the same rule. Rows below a version's
last row hold no records, so an open-ended range such as `B2:B1000` and a whole column stay as
written.

**The same new record added on both sides.** When the sheet has a text key column (its first such
column whose every record holds a different value), and both sides add a record under the same key
with different values, the merge asks: Main's row, the draft's row, or both rows. Rows that fill
different columns are one record, and a word typed below the data is not a record, so neither is
asked. The record check accepts both rows when the decision was to keep both.

**A sort against inserts.** A record a side moved (a sort) is not deleted, and its moved copy is not
a row that side added. So a sort on one side and inserts on the other combine: the sorted order, with
each inserted record placed by where it was inserted relative to its neighbours, or after the sorted
records when it was appended. Nothing is said of both sides adding rows past the end.

**Records added past the end.** The lines both sides add below (or right of) the data form one run:
Main's first, then the draft's, one line where both wrote the same line alike. A range a side
stretched from its data to the last of its own added records, such as Main's `=SUM(B2:B5)` over its
new row 5, means "through the last record": it reaches the last line of the run with content in the
range's own columns, so it takes in the draft's records too, and two sides extending the same total
agree instead of conflicting. A note typed beside the records, in other columns, neither stops it nor
is taken in. The same holds for a defined name, a table, a validation or conditional-format range and
a print area. A range ending just before the run, covering none of it, is left as written. The merge
names each formula carried, and each left short, in a notice; a line holding a record a sort
moved there is no record added, and is named in neither. The self-check knows the rule
([`formula.ts`](../src/engine/xlsx/formula.ts) `AxisMap.rangeEnd`).

**Cells.** Every cell is compared in merged coordinates, with formulas from all three versions
rewritten for every structural change on both sides. One side changed it: take that side. Both
changed it to the same content: take it. Both changed it differently: a conflict, with _keep Main_,
_use the draft_, _revert to the starting point_, or type a value or formula. Formatting is merged
separately from content: a cell takes the draft's number format and style if only the draft changed
them, and Main's otherwise. A formula from one side that refers to cells the other side deleted would
become `#REF!`; that is reported as a conflict too (_keep it as merged_ or _clear the cell_) rather
than written silently.

After the cell merge, the formulas the merge's changes feed are recalculated with HyperFormula
([`recalc.ts`](../src/engine/xlsx/recalc.ts)), because a merged workbook can contain combinations of
inputs that neither side ever calculated. A change here is any cell that differs from Main's file,
which the merge is written into ([`changed.ts`](../src/engine/xlsx/changed.ts)): a value or formula
Main does not hold there, a cell Main holds that is now empty, every cell of a row or sheet Main does
not have. A formula that only moved with its row is not a change, unless the merge dropped one of
Main's rows, columns or sheets, since a range that lost a row reads the same once moved. Every other
formula keeps the value Excel saved: HyperFormula is not Excel, and where nothing a formula reads has
changed, Excel's value is the right one. A formula HyperFormula cannot read, or a function it does not
implement, keeps Excel's value too, rather than showing `#ERROR!` or `#NAME?`. A browser edit
recalculates in the same way, from the cells typed.

Before that, the engine is calibrated against Excel. Main (for an edit, the file before it) is
computed in full, and every formula the change can reach is compared with the value Excel stored. A
formula the engine does not reproduce from the inputs Excel saw keeps Excel's value after the change,
marked "not recalculated", and so does everything it feeds; one it reproduces is recalculated. The
first computation is let go before the second starts, so the two are never in memory together. What
calibration cannot judge, and the functions kept even when reproduced, are in
[limitations](limitations.md#2-recalculated-values-are-hyperformulas-not-excels).

**Example: `/cr/19/merge`.** The Pacific Western term sheet draft started before Main took a Bank of
the West quote and deleted a tenant. The merge finds three conflicts:

- _Rent Roll, row 36, Pine Street Lab Services_: Main deleted the row, the draft edited it.
- _Assumptions!B12, Loan amount_: both sides rewrote the sizing formula, Main to
  `=MIN(B5*B11,'Annual CF'!B14/B20/(-PMT(B13/12,B17*12,1)*12))` and the draft to
  `=MIN(B5*B11,'Annual CF'!B14/B18)`. Both evaluate to $50,700,000 on their own side, which is why
  conflicts compare formulas, not values.
- _Assumptions!B13, Interest rate_: 6.15% at the base, 6.00% on Main, 5.95% in the draft.

Everything else merges: 126 cell changes from Main and the draft's edit on a sheet Main renamed.
While someone decides the conflicts, each decision is sent to the server, which runs the merge again
and returns the key outputs for that combination.

**Interactions.** Two changes in different cells never conflict, even if one feeds a formula that
reads the other. The merge screen lists those cases as _these changes interact_: Main changed a cell
the draft's changes depend on, or the other way round (from the dependency graph in
[`deps.ts`](../src/engine/xlsx/deps.ts)), and the key outputs both sides feed. It informs; it does
not block.

## Writing the merged file

There are three ways the merged workbook becomes bytes, tried in this order:

1. **Copy.** If Main has not moved since the draft started, the merge is the draft's head, byte for
   byte. Every seeded merge is of this kind.
2. **Patch** ([`patch.ts`](../src/engine/xlsx/patch.ts)). Open Main's own .xlsx package and change
   only what the merge changed. Every zip entry that is not touched is copied byte for byte: charts,
   drawings, images, pivot tables, themes, macros. On a sheet whose rows and columns did not
   move, only the changed `<c>` elements are rewritten. On a sheet where rows or columns were
   inserted or deleted, the cell data is regenerated with each cell keeping its original
   style, each column's own settings move with it, and every other address in the
   sheet (merged ranges, conditional formats, data validation, hyperlinks, the autofilter, drawing
   anchors), chart series that point at it, and defined names are shifted the way Excel would shift
   them. So are the parts the sheet owns ([`shift-parts.ts`](../src/engine/xlsx/shift-parts.ts)):
   its Excel tables and their filters, notes and threaded comments with the VML boxes that show
   notes, extended (x14) conditional formats, data validation and sparklines, the anchors of embedded
   objects and form controls, the pivot tables placed on it, and the source range of every pivot
   cache it feeds, which is also marked to refresh when Excel opens the file. A rule, note or
   sparkline whose cells were all deleted goes with them, and the lists that held it keep true counts. Formatting that the draft changed is carried by copying the draft's cell styles into Main's
   style table ([`styles.ts`](../src/engine/xlsx/styles.ts)). Sheets put in another order keep
   their parts, and what refers to a sheet by its place (a defined name's sheet, the selected tab)
   moves with it; a sheet removed takes out every part only it reached; a sheet the draft added is
   its own part brought in, its formats as Main's style indexes and its strings in its cells
   ([`patch-sheets.ts`](../src/engine/xlsx/patch-sheets.ts)). The calculation chain is dropped and
   the workbook is marked to recalculate fully when Excel opens it.
3. **Rebuild** ([`rebuild.ts`](../src/engine/xlsx/rebuild.ts)). When the patch writer declines (a column
   edit through a pivot table's output, which Excel itself refuses; a column inserted inside an Excel table whose calculated
   formula names cells by their addresses; a sheet added with parts of its own, or removed while a part staying behind
   reads it ([`patch-sheets.ts`](../src/engine/xlsx/patch-sheets.ts)); a row edit that deletes an Excel
   table's header row or every row of a table or of a pivot table's source, or that falls inside a
   pivot table's output), the workbook is rebuilt with ExcelJS on top of
   Main's file. This keeps cells, formulas, styles, widths and heights, but can lose charts, pivot
   tables and other parts ExcelJS does not round-trip; each is named, and the change request page
   says so before anyone merges. When what is left would be a file Excel repairs on opening (a
   formula naming a table the rebuild dropped), the merge is refused and says to make the change in
   Excel on top of Main instead.

After either writer, one pass ([`items-write.ts`](../src/engine/xlsx/items-write.ts)) reads the
written file's defined names, notes, data validation, conditional formats and hidden sheets back and
rewrites only those that differ from the merge: the patch writer's output keeps Main's bytes wherever
Main's items stand (the pass is skipped when Main's items, moved into the merged layout, are the
merge's), and the rebuild writer's is put right. A note added to a sheet without notes gets a comments
part, its drawing and their relationships.

To see the patch writer, merge `/cr/3` on _120 Harbor Way_ (approve as Elena and as Sarah, then
merge): Main has changed the interest rate and removed a tenant since the draft inserted a row, so
the file cannot be copied; it is patched, and the chart and the conditional format on the cash flow
sheet are still there.

## The self-check

Before Main moves, the merged bytes are parsed again and compared with both sides
([`selfcheck.ts`](../src/engine/xlsx/selfcheck.ts)):

- every change the draft made (base → head) must be in the merged file, and every difference between
  Main and the merged file must be one of the draft's changes;
- the same the other way round for Main's changes;
- cells, rows and sheets decided by a person in a conflict are exempt, and are listed as decisions;
- formatting is checked the same way: each side's formatting changes must arrive;
- every defined name, note, data validation rule, conditional format and sheet's visibility, moved
  into the merged file's layout, and in documents every header, footer and note, is held to the
  three-way rule on its own: the merged file has the value both versions agree on, or the one side's
  change, or (where both changed it) one of the three values
  ([`items-check.ts`](../src/engine/xlsx/items-check.ts));
- a cell cleared with its formatting, or typed with a new one, has its format checked too, as a
  change of format; cells the patch writer gave Main's formatting because the draft's style table
  differs are counted as lost, as its notice says;

- the written file is validated: a fault Excel or Word would repair on opening that none of the
  three versions had is residue ([`validate.ts`](../src/engine/common/validate.ts)).

The check needs to know where each side's rows and columns landed in the merged file. It takes that
from the merge's plan ([`plan-layout.ts`](../src/engine/xlsx/plan-layout.ts)) instead of aligning
each side with the file again, which was most of its cost (on 500,000 cells, 9.6 s became 1.8 s in the bar).
This does not take the plan's word for what is in the file: every cell is still compared at the
place the layout gives, and a wrong layout can only make the check compare cells that differ, which
it names. When the file read back does not have the plan's sheets in the plan's order, or has a row
or column past the plan's, the check aligns as before.

Anything left over is _residue_: something the merge or the writer lost or invented. A merge with
residue is refused, Main does not move, and the attempt is kept in the merge record with the residue
listed. When the residue is a fault Excel would repair, and a change the patch writer cannot make yet
(columns, a sheet added or removed) caused it, the check also says what to do instead, apart
from the residue (`wayThrough`): make the change in Excel on top of Main as it is now. Merging `/cr/3` as above gives _confirmed: 2 changes from Main, 9 from the draft, residue:
none_.

The self-check uses the same diff as everything else, so on its own it cannot catch a mistake the
diff itself makes (for example, a wrong row pairing that hides on both sides). A second check does
not use the pairing ([`record-check.ts`](../src/engine/xlsx/record-check.ts)). In each of the four
versions it reads each sheet's header row, matches columns by their header text, and takes as the
key the first column whose constants are unique on every version and do not simply number the rows.
Each record of the merged file, found by that key, must be what the three versions give for that
key: a side's change where only one side changed a cell, either side's (or the starting point's) where
both did; a record one side deleted is gone unless the other side changed it, and a record a side
added is there as added. A key a side changed is followed when the rest of the record stayed the
same. Anything else is residue, so an edit laid on the wrong record refuses the merge
([`record-check.test.ts`](../tests/engine/record-check.test.ts) forces a wrong pairing and shows the
self-check passing it and this check naming it). Only constants are compared, and it skips sheets
with no such key, sheets not under one name in all four versions, columns a decision kept or deleted
whole, and records whose key and contents a side changed together. On a sheet where a decision chose a
reading of rows, only what no decision can explain is held: a record in the merged file twice. It does catch writer mistakes: a
formatting change the writer failed to carry would be residue. `tests/engine/kinds-at-size.test.ts` merges
the formatting-only request after Main has moved and checks that it arrives.

![A merge with decided conflicts: the writer used and what the self-check confirmed](images/merged-and-verified.png)

## Documents

### Reading a document

[`docx/parse.ts`](../src/engine/docx/parse.ts) reads the body of `word/document.xml` into a list of
blocks: paragraphs and tables, each with its visible text, its style, whether it is a heading (and
at what level) or numbered, and simple run formatting. Word splits a paragraph into runs
unpredictably on every save, so the diff never compares XML or runs, only the text. Text inside
tracked deletions is skipped, so a document with pending tracked changes is read as if they were
accepted; the model counts them (`DocModel.tracked`: insertions, deletions, authors) and says so in a
notice.

Headers and footers are read through each section's references (`w:headerReference`,
`w:footerReference`) and keyed by section and type, for example `header:2:first`. Footnotes and
endnotes are read through the references in each paragraph, so each note belongs to the paragraph
that holds it ([`docx/items.ts`](../src/engine/docx/items.ts)). A diff lists their changes apart
from the paragraphs (`headersFooters`, `notes`), a note keyed by its paragraph as the paragraphs
were aligned and its place among that paragraph's notes. A merge takes each one from the version the
three-way rule gives; the writer points each section at the chosen header and footer parts, rebuilds
Main's notes parts from the chosen notes, and carries every relationship (pictures, links, headers)
of XML taken from another version into Main's package ([`docx/carry.ts`](../src/engine/docx/carry.ts)).

### Aligning paragraphs

Paragraphs are aligned with the same two-pass alignment as rows: exact anchors on (kind, style,
normalised text), then gaps paired by word-bag similarity with a threshold of 0.45 (0.2 when the gap
has the same number of paragraphs on both sides, which is usually the same paragraphs edited).

### Word diff

Inside a paragraph that changed, words are compared with the `diff` library's array diff, where a
token is a whole whitespace-delimited word with its punctuation attached. A changed percentage such
as _(3%)_ to _(3.5%)_ therefore reads as one replaced word, the way a lawyer marks it up, rather than
an inserted _.5_. Deletions are shown before insertions.

A paragraph whose wording is the same but whose formatting changed (bold, alignment, numbering,
spacing) is a changed paragraph, its words all the same; an empty paragraph added or removed is
counted like any other; and tracked changes a document arrived with that another version accepted
are named as _also different_. Formatting is read as a reader sees it: with tracked changes
accepted, without bookmarks and comment ranges, and without the cuts Word makes between runs of
one format, so a redline read as accepted, or a paragraph Word saved in more pieces, is not
reformatted ([`parse.ts`](../src/engine/docx/parse.ts) `shapeOf`).

A paragraph whose text is replaced by an edit typed in Countersign keeps its note and comment
references, pictures, bookmarks and comment ranges, each where its neighbouring words still are,
else where the edit starts; a redline keeps them the same way among its revisions
([`word-xml.ts`](../src/engine/docx/word-xml.ts) `contentBeyondText`). Before, both dropped them.

### Moved paragraphs

Alignment keeps order, so a paragraph moved to another section first appears as one deletion and one
insertion. [`detectMoves`](../src/engine/docx/diff.ts) then pairs deleted and inserted paragraphs of at
least eight words whose words overlap by 60% or more, best match first. A pair is shown once: a marker
where the paragraph was, and the paragraph where it is now with any word changes inside it.

In `/cr/21` the seller moved the survival clause from section 5 to section 13 and changed it on the
way (_twelve (12) months_ to _nine (9) months_, among others). The diff shows _1 moved_ with those
word changes, alongside 2 paragraphs added, 1 removed and 3 edited.

![The moved survival clause in /cr/21: a marker in section 5, the paragraph and its word changes in section 13](images/moved-paragraph.png)

### Merging documents

[`docx/merge.ts`](../src/engine/docx/merge.ts) merges paragraph by paragraph: changed on one side,
take it; changed on both sides differently, a conflict (keep Main, use the draft, revert, or type the
final wording); deleted on one side and edited on the other, a conflict; inserted by both sides at the
same place, both kept with Main's first, and identical insertions collapsed.

Two edits to different sentences of one paragraph are combined, both kept
([`docx/word-merge.ts`](../src/engine/docx/word-merge.ts)): Main changed "shall" to "must" in the
first sentence, the draft "advance" to "arrears" in the second, and the merged paragraph holds both.
Two edits in one sentence are a conflict, however far apart their words: each side wrote its
sentence whole, and the two together can say what neither wrote ("may not sublicense … to any
Affiliate"). A sentence ends at a full stop, question or exclamation mark followed by a capital letter, an
opening quote or bracket, or the paragraph's end; not after an abbreviation ("Mr.", "No.", "Sch.",
an initial) or a dotted run ("a.m.", "U.K.", "e.g."), so "5 p.m. on 1 June" and "2.5 per cent. a
year" stay one sentence. In doubt it is no end, and the paragraph is asked; a whole sentence inserted or deleted touches no other, and an edit that joins
or splits sentences touches both. Words side by side, the same words changed differently, or two
insertions at one place are still a conflict too. The draft's formatting, style, list and notes of that paragraph must be as they
were, since only its words cross over. Its words are laid on Main's own runs, so Main's bold words,
note references, bookmarks and comment ranges stay where they were; where an edit would cross a
tab, a break, a reference or a bookmark, the paragraph is written as its combined text in its first
run's format instead, its notes and markers kept by their neighbours in the text. Edits in different
sentences can still clash in meaning, so the merge names every paragraph it combined ("One
paragraph holds both Main's edit and the draft's…"), never silently. The self-check holds each such
paragraph to the three texts' combination. A workspace can turn it off (`combineWords: false` in
the merge options), and each such paragraph is asked as before.

A block a side moved is the same block, not one deleted and one inserted
([`docx/moves.ts`](../src/engine/docx/moves.ts)). Every kind of block has this identity: a paragraph
by its style and wording, a table by its cells' text. It is the same wording deleted in one place and
inserted in another (one of each, at any length, so a short heading such as "Notes:" too), or, for
blocks of thirty characters or more, at least 60% of the same words, the one block of its kind each is
most like, or the same wording beside a block that moved with it: an empty paragraph, or a heading the
document repeats, moves with the clause next to it. A wording deleted and inserted more than once that
no neighbour tells apart is unsure; where the other side deleted it, it is asked (_delete_, leaving out
the side's paragraphs of that wording elsewhere, or _keep_ them), never guessed. Where the other side
deleted a moved block, the deletion sticks; a
move that also reworded it is asked (_delete_ or _keep_, "moved it and edited it"). Where the other
side edited it, the edit goes with the move to its new place, unasked; both rewording it differently
is asked as one paragraph. Both moving it to different places is asked: _where Main moved it_ or
_where the draft moved it_. A paragraph one side rewrote whole where it stands (deleted, one new
paragraph in its place) that the other side edited is asked as two wordings of one paragraph
("Main rewrote this paragraph, and this draft edited it"), with both texts, never as a deletion with
the rewrite kept besides.

Two paragraphs a side joined into one, or one it split in two, are read as such
([`docx/regroup.ts`](../src/engine/docx/regroup.ts)): the side's paragraphs hold the starting
point's text end to end (spaces aside), or with an edit, 80% of each part's words and 80% of theirs
from the parts. Where the other side left those paragraphs as they were, the join or split is taken.
Where it deleted or edited one of them, the region is asked as one block, each option written whole:
"Main deleted one of them, and this draft joined these paragraphs into one", _keep Main's version_
(clause k alone) or _use the draft's joined paragraph_. A join is never taken with a deleted clause's
words inside it, and keeping Main's version never removes the clause Main kept.

Where both sides replaced the same paragraphs differently, only one version stays, and the
question is about the rewrites only. A side's rewrite is as many of its new paragraphs there as it
deleted (at least one), those most like the replaced text or the other side's version. Any further
new paragraph is an addition of its own, kept in place whichever rewrite is chosen and named in the
question ("Main's new paragraph … is added beside it and stays either way"), even when its wording is
like the clause beside it. The exceptions: a paragraph with three quarters or more of its words from
the replaced text is a piece of a rewrite split in two and goes with its side's version, and one like
a further new paragraph of the other side's is both sides adding it differently, so the question
holds it.

The merged document is written from Main's .docx by rebuilding the body from the original paragraph
XML of whichever side each paragraph came from, so numbering, styles and formatting survive. Only a
paragraph typed during conflict resolution gets new runs, copying the formatting of its first run. A
The parts around the body are merged whole when one side changed them, with one exception: when both
changed the styles (`word/styles.xml`) or the lists (`word/numbering.xml`), they are merged item by
item ([`docx/keyed-parts.ts`](../src/engine/docx/keyed-parts.ts)), a style by its id and a list by
its number. Each item only the draft changed, added or removed is carried; one both changed
differently keeps Main's and is named, as is a list each side added under the same number, since the
draft's paragraphs in it would show Main's list. Comments are merged comment by comment. A
self-check like the workbook one ([`docx/selfcheck.ts`](../src/engine/docx/selfcheck.ts)) runs before
Main moves. Every difference it accepts is tied to one paragraph of the starting point: the side's own
edit of that paragraph, a person's decision about it, or a paragraph the side inserted, each insertion
explaining one paragraph of the result. So a decision about one paragraph never excuses a difference in
another, and a paragraph written twice is caught even when both sides inserted it.

The merge says, for each conflict, which merged blocks its outcome occupies (`placed` on the merge
result, by conflict id): the blocks its decision wrote, or before it is decided the ones standing in
for it (Main's version: its edit, or nothing where Main deleted it). It is empty where the outcome
leaves nothing, and for a conflict about a header, footer or note.

### Tracked-changes output

[`redline.ts`](../src/engine/docx/redline.ts) writes the diff of a document request as a Word file
with real revisions (`w:ins` and `w:del`, with author and date), built on the head document's own XML.
Accepting all changes gives the draft's text; rejecting all gives the base text. A paragraph inserted
or deleted as a whole also has its paragraph mark tracked, so rejecting it removes the empty line. A
table inserted or deleted as a whole has every row tracked (`w:trPr`) and every paragraph in it. A
table edited in place is marked word by word in each cell when both versions have the same rows,
cells and paragraphs; when rows or cells were added or removed, it is shown as the old table deleted
and the new one inserted. The redline has been verified by reading it back with this project's parser
after accepting and after rejecting all revisions; it has not been opened in Word.

## Where it is approximate or wrong

- **Row pairing is a heuristic.** Sorting a table, or rewriting many similar rows at once, can make
  the aligner pair rows differently from how a person would. The result then lists changes that are
  correct for that pairing but longer than necessary. A row or column moved within a sheet is
  reported as deleted and inserted; in a merge where the other side edited it, that is a conflict
  that names the content found inserted elsewhere.
- **Thresholds are tuned on the demo data.** They work for the seeded models and the unit tests,
  which cover each kind of change, not for a corpus of real models.
- **Recalculated values are HyperFormula's.** See [limitations](limitations.md).
- **What is not compared:** charts, pivot tables and threaded comments in workbooks; comments, text
  boxes and images in documents (comments are merged, comment by comment, but not shown in a
  diff). Extended (x14) validation and conditional formats are compared but not written when they
  change.
- **Merges are cell by cell and paragraph by paragraph.** Interacting edits in different cells merge
  without a conflict (the merge screen shows the interaction); edits to different sentences of one
  paragraph combine and are named; two edits in one sentence conflict.
- **Tracing stops** at `INDIRECT`, `OFFSET`, whole-column references, external links and defined
  names.
