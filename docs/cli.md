# The command line

`countersign` has two sets of commands. The operator commands (`serve`, `migrate`, `user`) run and
look after an instance and are described in [self-hosting](self-hosting.md). The file commands
below work on files alone: they need no server, no database and no data folder, and run the same
engine the server does (`src/cli`, which imports nothing from `src/server`).

| Command                               | What it does                                                                    |
| ------------------------------------- | ------------------------------------------------------------------------------- |
| [`diff`](#diff)                       | Compares two versions of a workbook or document and prints what changed         |
| [`merge`](#merge)                     | Merges two versions changed from the same starting point, and writes the result |
| [`verify-evidence`](#verify-evidence) | Checks an evidence pack's signature, offline                                    |
| [`stamp`](#stamp)                     | Shows the version stamp in a copy downloaded from an instance                   |

From a checkout, run them through npm:

```bash
npm run countersign -- diff before.xlsx after.xlsx
```

Relative paths are read from the folder the command was started in, even though npm runs the
script from the package's own folder (npm passes that folder on in `INIT_CWD`). To call it from
anywhere as `countersign`, put a small script on your `PATH`, with the path of the checkout:

```sh
#!/bin/sh
exec npm run --silent --prefix /opt/countersign countersign -- "$@"
```

`countersign --help` lists the commands, `countersign <command> --help` (or `countersign help
<command>`) gives one command's arguments, and `countersign --version` prints the version.

## Exit codes

Every file command uses the same four:

| Code | Meaning                                                                                                                                                                  |
| ---- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| 0    | Done: no differences, a merge written, a signature or stamp that checks                                                                                                  |
| 1    | Done, with a finding: differences, a merge not written (conflicts, a failed self-check, parts that would be lost), a signature or stamp that does not check, or no stamp |
| 2    | The command was not used right: an unknown command or option, missing or extra arguments                                                                                 |
| 3    | A file could not be read or written: missing, a folder, damaged, over a limit, or neither a workbook nor a document                                                      |

`diff` follows `diff(1)` here, so `countersign diff a.xlsx b.xlsx && echo same` works in a script.
Messages go to the error stream; results (the diff, the merge's summary, JSON) to standard output.

Files are refused at the same limits as uploads ([limitations](limitations.md#9-files-the-engine-refuses)),
and before they are read when they are larger than 80 MB.

## diff

```text
countersign diff <before> <after> [--json] [--all] [--limit <n>] [--key <sheet>!<column>]...
```

Compares two versions of a workbook (`.xlsx`, `.xlsm`) or a document (`.docx`). The kind comes from
the file name, or, without a known extension, from what the package holds.

For a workbook it lists, sheet by sheet, the rows and columns inserted or deleted that hold
something, then each run of cells changed the same way: one cell with its value or formula before
and after, or a range with the number of cells and its first cell as an example. Each change is an
input (a typed value), a formula, a value recalculated because something it depends on changed, or a
format. Then the defined names, notes, data validation, conditional formats, sheet order and hidden
sheets that changed, and any notices (what the diff simplified because it was over its budget).

```text
Workbook: 3 cells changed on 1 sheet: 1 input, 2 recalculated; 1 row inserted

Sheet “Inputs”: changed (1 input, 2 recalculated)
  Rows inserted: 8
  B4  Interest rate  input: 5% → 6%
  D10:D11  recalculated, 2 cells, e.g. D10: 1,250 → 1,500

Defined names
  changed  TaxRate: =Inputs!$B$4 → =Inputs!$B$5
```

For a document it lists each paragraph changed, inserted, deleted or moved, with the words changed
marked as `git diff --word-diff` marks them, `[-removed-]{+added+}`, and long unchanged stretches
cut to their ends; then headers, footers, footnotes and endnotes. Paragraphs are numbered from 1;
a deleted paragraph by where it was.

```text
Document: 1 paragraph changed, 1 added (+6 / −2 words)

Paragraph 3: inserted
  {+A paragraph added+}

Paragraph 6 (Rent): changed
  The rent is [-1,000-]{+1,200+} a month.
```

Each sheet and each list stops after 50 entries with a line saying how many more there are;
`--limit <n>` changes the number and `--all` lists everything. What the reader says about a file (a
document with tracked changes, text it could not read) goes to the error stream.

`--json` prints `{"kind": "xlsx" | "docx", "changed": boolean, "diff": …}`, where `diff` is the
engine's diff as the server stores it: for a workbook `sheets` (each with `rows`, `cols`,
`changes`, `runs`, `structural` and `counts`), `counts`, `summary`, `notices` and a list for each
other kind (`definedNames`, `cellNotes`, `dataValidations`, `conditionalFormats`, `sheetOrder`,
`sheetVisibility`); for a document `blocks` (each with `status`, `oldIndex`, `newIndex`, `segments`
and `move`), `counts`, `summary`, `notices`, `headersFooters` and `notes`. Every item in the other
lists has at least `kind`, `key`, `label`, `change`, `before` and `after`. The shapes are the
`WorkbookDiff` and `DocDiff` types in `src/engine`, described in
[how the diff works](how-the-diff-works.md).

`--key <sheet>!<column>` matches a sheet's rows by one column of the earlier version, as a person
chooses a key column on an instance: `--key Ledger!A`, `--key 'Q1 sales'!C` or `--key Ledger!1`, the
sheet in any letters, once per sheet. Each record then pairs with the row holding its value, and a
record moved is listed as moved, however the rest of it changed. A column that cannot key the rows
(a value twice, a record without one, nothing in it, no value in both versions, a column numbering
the rows, or formulas) is named in `rowMatching.keyNotUsed` of `--json`, and the rows are matched
by what they hold. A malformed `--key` exits with 2.

`diff --git` is the form Git calls as a diff driver; see [Git](git.md).

## merge

```text
countersign merge <base> <main> <draft> --out <file>
                  [--resolve <id>=<choice>]... [--resolutions <file.json>]
                  [--key <sheet>!<column>]... [--accept-losses] [--json]
```

Merges what Main and the draft each changed since `<base>`, the version both started from: the same
three-way merge an instance runs when a change request is merged. Cells, rows, columns, sheets,
defined names, notes, rules, paragraphs, headers, footers and footnotes are each merged on their
own, so changes to different things never conflict. `--key <sheet>!<column>` matches a sheet's
rows by a column of `<base>`, for both Main's changes and the draft's, as `diff --key` does.

When both changed the same thing differently, that is a conflict, and nothing is written until
every conflict is decided. The conflicts are listed on the error stream, each with an id, what the
starting point, Main and the draft hold, and the choices:

```text
Not merged: 1 conflict to decide in main.xlsx. Decide each with --resolve <id>=<choice>:

cell|Inputs|4|2
  B4 on “Inputs”: Both versions changed this cell to different values.
  base:  5%
  main:  6%
  draft: 5.5%
  choices: main, draft
```

Decide them on the command line, `--resolve 'cell|Inputs|4|2=draft'`, or many at once in a JSON
file of id to choice given with `--resolutions`. A choice is one of those listed: `main`, `draft`,
and for some conflicts `base`, `keep`, `delete`, or `custom:<text>` (a value of your own). Quote
the argument: ids hold `|`.

A value of your own is read as a cell typed in Excel would be, by one grammar, the same in the web
app: a number as 1234.5, 1,234.5, -1234.5, (1,234.5), $1,234.5, $-5, 1.5E+3, 50% or 1 1/2; a date as
2024-03-04, 2024/03/04, 4 Mar 2024 or March 4, 2024; a time as 9:30, 9:30:15 or 9:30 PM; a date and a time as 2024-03-04 09:30; TRUE or FALSE; a formula after =. In detail:

- a number has an optional sign and `$`, digits plain or in threes between commas, a fraction and an
  exponent; in parentheses it is negative, with `%` after it a percentage. Past 15 significant
  digits it keeps the first 15, as Excel does, and says so; past Excel's largest number it is refused.
  The sign may follow the `$` ($-5). A whole number, a space and a fraction (1 1/2, -2 3/4, 0 1/8) is
  the number, as Excel stores it, and a cell with no format gets a fraction's (`# ?/?`, or `# ??/??`
  for a denominator of two digits); a denominator of 0 keeps it as text.
- spaces around a value are trimmed, ordinary ones only: a no-break space is kept, and what it holds
  stays text, as in Excel.
- a formula after = must be whole, judged by its shape, not by the functions it names: its brackets
  and quotes closed, each operator with what it applies to, a group's brackets not empty. One that is
  not (=SUM(, =+, ==1) is refused, saying what is wrong.
- a date is ISO (2024-03-04) or the year first with slashes (2024/03/04), a day with a month's name and a four-digit year (4 Mar 2024,
  4-Mar-2024, March 4, 2024), or day and month in numbers with a four-digit year (31/12/2024) when only
  one reading is a day of the calendar. When both are (3/4/2024) it is refused, naming both. A date
  that is no day of the calendar (2024-02-30) stays text.
- a time is hours and minutes, with seconds and up to three digits of their fraction if wanted, on
  the 24-hour clock (0:00 to 23:59:59) or from 1 to 12 with AM or PM in any case (9:30 pm, 9:30PM).
  It is stored as Excel stores it, a fraction of a day. After a date, with a space or (after an ISO
  date) a T, it is that day and time (2024-03-04 09:30, 2024-03-04T09:30:15), counted in the
  workbook's date system as a date is. A cell with no format showing a time gets one (h:mm, h:mm:ss,
  h:mm AM/PM, yyyy-mm-dd h:mm). Refused, saying what to type: an hour past 23 (Excel's elapsed hours,
  as 25:30, are not read), minutes or seconds past 59, a time zone or an offset (09:30Z, +05:30: a
  cell does not keep one), more than three digits after the seconds, and a time after a date that
  reads two ways (3/4/2024 9:30, refused as the date alone is).
- an apostrophe first keeps the rest as text, as in Excel: `custom:'1,50`.
- anything else written only as numbers are, in none of those forms (1,50, 1.234,50, 100), --1), and
  anything else written as a date or a time is (3/4/24, 1/2, 5 Jan), is refused, with the
  forms to use: reading it would be guessing (1,50 is 150 in one country and 1.5 in another).
- anything else is text, exactly as typed, its spaces included.

Every refusal ends by offering the apostrophe, which keeps what was typed as text.

A merge has a budget, one of the limits but counted over the merge rather than one file: the largest
of the three workbooks may hold 300,000 cells (the default; the command line uses the defaults), each formula counted twice and every 200 characters of text as one
more cell. Past it the merge is refused before any work, exit 3, and the message says so; the
three can still be compared with `diff`, and the draft's changes made in Excel on top of Main.
See [limitations](limitations.md#how-large-a-merge-can-be).

The merged file is written by patching Main's file where the merge allows it, so everything the
engine does not compare (charts, pivot tables, images, macros, styles) is kept byte for byte. Some
merges (a column inserted or deleted through a pivot table's output, a column inserted inside an Excel table calculated from cells by their addresses, a sheet added with drawings, notes or tables of its own, a sheet
removed that a chart or a formula elsewhere still reads) rebuild the file instead, which can lose
parts. What the engine does not compare is also merged three ways as a
whole: a change only the draft made to one of them (a table's definition, a filter, page setup) is
carried, and one it cannot carry (both sides changed it, or rows it is about moved) is named. When
the merged file would not hold everything, the merge is not written unless `--accept-losses` is
given, and what is lost is listed either way. Before the file is kept it is read back and compared with both
sides (the self-check); if a change from either side is missing, nothing is written. Nor is it
when the merged file holds a fault Excel or Word would repair on opening that none of the three
versions had; `--accept-losses` does not change that. When a column edit Countersign cannot patch, or a sheet
added or removed, made the merge rebuild the file, the last line says what to do instead:

```text
Not merged: the merged file is one Excel or Word would repair on opening.
  Excel would repair the merged file on opening: Data: Data!D2: Prices[Amount] names no table of the workbook
Inserting or deleting columns inside the table “Prices” on “Data” cannot be merged by Countersign yet. Make the change in Excel on top of Main as it is now, and propose that file instead.
```

With `--json` the advice is the outcome's `wayThrough`, apart from `residue`.

The output file is written whole or not at all: it is written beside `--out` and renamed over it,
so a merge that fails part-way leaves whatever was there. A file already at `--out` keeps its
permissions (a file only its owner may read stays so), and one you may not write is refused, exit 3,
rather than replaced. See [limitations](limitations.md) for what
the writers keep.

On success it prints one line, for example `Merged main.xlsx: 4 changes from main, 2 from the
draft, 1 decision applied; written by patching main’s file.`, and any notices. What a side changed
that the merged file, read back, does not carry (a format it could not place, a part it could not
keep) does not stop the merge, as on the server: the line counts it (`…; 2 changes not carried,
listed below.`) and each place follows on its own line, `Not carried: …`; past 40 places the last line says how many more, and the count is of them all. `--json` prints the
outcome instead: `written`, `out`, `writer` (`patch` or `rebuild`), `conflicts` (each with `id`,
`kind`, `sheet`, `location`, `label`, `description`, `choices` and the choice `decided`),
`confirmed` (`fromMain`, `fromDraft`, `decisions`), `residue` (what the self-check found missing), `wayThrough` (see above),
`lost`, `notCarried` (the places not carried), `notices` and, when nothing was written, `reason`.

`merge --git` is the form Git calls as a merge driver; see [Git](git.md).

## verify-evidence

```text
countersign verify-evidence <pack.json> (--key <public-key.pem> | --key-id <sha256:…>) [--json]
```

An evidence pack (downloaded from a merged change request) is signed by the instance with Ed25519
over its canonical JSON (RFC 8785, without the signature). This checks the signature offline,
against the key of the instance that should have signed it: its public key as a PEM file
(`--key`), or the key's fingerprint, `sha256:` and 64 hex digits (`--key-id`), in which case the
pack's own copy of the key is used once its fingerprint matches. Both are shown on the instance's
About page and at `GET /api/instance` (`evidenceKey`).

It exits 0 and prints `The signature checks: signed by sha256:…, and unchanged since.` and the
change request the pack is of; or exits 1 and says why not: the pack is not signed, was signed by
another key, was changed after signing, or is not an evidence pack. `--json` prints the verdict:
`{"ok": true, "keyId": …}` or `{"ok": false, "problem": "unsigned" | "malformed" | "other-key" |
"altered", "message": …}`.

## stamp

```text
countersign stamp <file> [--key-file <file>] [--json]
```

Every workbook and document an instance lets someone download carries a version stamp in its
custom document properties: the file and version it is a copy of, that version's SHA-256, and who
downloaded it and when. This prints it:

```text
File:        lease.docx (file 7)
Version:     Main version 3 (Sent to tenant) (version 3)
SHA-256:     9f2c…
Downloaded:  2026-12-01T09:30:00Z by Priya
Stamp:       not checked (give the instance’s stamp key with --key-file to check it)
```

The stamp is signed with an HMAC under the instance's stamp key, which only an operator has. Given
that key in a file with `--key-file`, it also says whether the stamp is as the instance wrote it.
It exits 1 when the file has no stamp, or when a key is given and the stamp does not check.
`--json` prints the stamp's fields and `verified` (`null` when no key was given).
