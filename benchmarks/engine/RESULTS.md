# Engine benchmarks: results

Run on 10 December 2026, on:

- an Apple M3 Pro with 12 cores and 18 GB of memory
- macOS (Darwin 25.1.0)
- Node 22.23.4

Run them from the repository root:

```bash
npx tsx benchmarks/engine/limits.ts
```

```bash
npx tsx benchmarks/engine/guard-cost.ts
```

`limits.ts` takes case names to run only those cases.

## What the limits are for

Before the workbook reader (ExcelJS) or the document reader (xmldom) sees a file, the engine reads the file itself and counts what is in it. The engine refuses any file whose counts are over its limits (`src/engine/common/limits.ts`). The limits are set so that no file they accept can grow one read's memory by more than about 1.5 GB or keep it busy for more than 30 seconds.

`limits.ts` builds the files an attacker would send. Each file sits just inside every limit it touches, so the engine accepts it. Each file is read in a fresh process, which reports:

- the read's wall-clock time
- its memory growth: the peak resident set size during the read, minus the size just before it

Memory growth varies by about 10% from one run to the next, and more for small numbers. The case of elements ExcelJS skips measured between 77 MB and 310 MB across four runs.

## Every case at the default limits

| Case                                                                                                                             | File   | Time  | Memory growth | Outcome  |
| -------------------------------------------------------------------------------------------------------------------------------- | ------ | ----- | ------------- | -------- |
| cells-numbers: 750,000 number cells                                                                                              | 2.2 MB | 1.3 s | 521 MB        | accepted |
| cells-formulas-text: formulas with text results, as many as the cell and element limits allow, at the text limit                 | 1.5 MB | 1.7 s | 686 MB        | accepted |
| cells-merged: the cell limit as merged ranges (ExcelJS makes a cell for each)                                                    | 0.0 MB | 0.2 s | 263 MB        | accepted |
| cells-validation: the cell limit as one data validation range                                                                    | 0.0 MB | 0.3 s | 133 MB        | accepted |
| cells-name: the cell limit as one defined name                                                                                   | 0.0 MB | 0.1 s | 89 MB         | accepted |
| merges: 10,000 merged ranges in one sheet (ExcelJS checks each against all)                                                      | 0.1 MB | 3.1 s | 32 MB         | accepted |
| rows: 1,048,576 empty rows                                                                                                       | 2.5 MB | 0.9 s | 525 MB        | accepted |
| columns: 524,288 columns: whole-width column formats on 32 sheets                                                                | 0.0 MB | 0.1 s | 110 MB        | accepted |
| sheets: 500 sheets sharing the cell limit                                                                                        | 2.4 MB | 1.0 s | 388 MB        | accepted |
| orphan-parts: 9,990 worksheet parts no sheet names (ExcelJS reads each)                                                          | 2.6 MB | 0.9 s | 128 MB        | accepted |
| elements-hyperlinks: the element limit as hyperlinks                                                                             | 5.0 MB | 1.4 s | 528 MB        | accepted |
| elements-styles: the element limit as cell formats in the styles part                                                            | 0.0 MB | 0.6 s | 469 MB        | accepted |
| elements-strings: the element limit as shared strings                                                                            | 0.0 MB | 0.5 s | 187 MB        | accepted |
| elements-ignored: the element limit as elements ExcelJS skips                                                                    | 0.0 MB | 0.5 s | 305 MB        | accepted |
| number-formats: a 255-character number format shown by cells up to the text limit                                                | 0.4 MB | 0.6 s | 137 MB        | accepted |
| rich-text: one shared rich text shown by cells up to the text limit                                                              | 1.5 MB | 1.4 s | 523 MB        | accepted |
| worst-workbook-rows: the worst mix found (see below)                                                                             | 3.4 MB | 5.4 s | 1,072 MB      | accepted |
| worst-workbook-cells: the cell and text limits as formula cells with text, other elements as hyperlinks, media to the size limit | 1.6 MB | 1.8 s | 929 MB        | accepted |
| worst-document: the document element and text limits, media to the size limit                                                    | 0.3 MB | 1.6 s | 927 MB        | accepted |
| document-elements: 600,000 elements in the document part                                                                         | 0.2 MB | 1.5 s | 738 MB        | accepted |
| document-text: the text limit in a document (its text is counted for paragraphs and for runs)                                    | 0.1 MB | 0.9 s | 478 MB        | accepted |
| parts: 9,990 parts filling the size limit                                                                                        | 1.4 MB | 0.1 s | 178 MB        | accepted |

The worst mix found is worst-workbook-rows. It packs:

- the row limit as empty rows
- formula cells with text, up to the element and text limits
- the rest of the cell limit as merged ranges, as many as allowed
- the column limit as column formats
- media up to the size limit

It is the costliest file found. Across three runs it took 5.4 to 6.1 seconds and grew memory by 1,072 to 1,205 MB.

## The limits, and the measurement behind each

| Limit               | Default                 | Measured at the default                                                                                                               | Why this number                                                                                                                                 |
| ------------------- | ----------------------- | ------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------- |
| `zipEntries`        | 10,000                  | 178 MB, 0.1 s for 9,990 parts; 128 MB, 0.9 s for 9,990 worksheet parts that ExcelJS reads                                             | Office files have tens to a few hundred parts. Unchanged.                                                                                       |
| `uncompressedBytes` | 128 MB (was 512 MB)     | Media up to this size are part of the three worst cases above.                                                                        | The reader holds every part once, inflated. At 512 MB, a file could take a third of the memory budget before any parser ran.                    |
| `partBytes`         | 64 MB (was 128 MB)      | Inflation stops at the size the directory declares, so a part is refused before more is made.                                         | Halved along with the total. Apart from pictures and video, Office parts this large are rare.                                                   |
| `elements`          | 2,000,000               | Between 187 and 528 MB, and up to 1.4 s, as hyperlinks, cell formats, shared strings or skipped elements                              | At 2,500,000, hyperlinks alone grew memory by 708 MB. At 4,000,000 they grew it by 974 MB, and the worst stacked file reached 1,506 MB.         |
| `depth`             | 256                     | The scanner refuses an element 257 deep as soon as it reaches it. A document nested 100,000 deep is refused in under 2 s (unit test). | Office nests a few tens deep, and deep trees overflow recursive readers.                                                                        |
| `text`              | 32,000,000              | 686 MB for formula text; 523 MB for rich text; 478 MB in a document                                                                   | The text is counted per cell as the model is built, so shared text is counted once per cell that shows it.                                      |
| `sheets`            | 500                     | 388 MB, 1.0 s                                                                                                                         | Unchanged.                                                                                                                                      |
| `cells`             | 750,000 (was 1,000,000) | 521 MB as number cells; 686 MB as formulas with text; 263 MB as merged cells                                                          | At 1,000,000, formulas with text alone grew memory by 1,141 MB, and the worst stacked file reached 1,506 MB. The product targets 500,000 cells. |
| `rows`              | 1,048,576               | 525 MB, 0.9 s                                                                                                                         | One sheet of Excel's full height. Two sheets of it (2,097,152 rows) grew memory by 1,025 MB on their own.                                       |
| `columns`           | 524,288                 | 110 MB, 0.1 s                                                                                                                         | 32 sheets of Excel's full width (16,384 columns each).                                                                                          |
| `mergedRanges`      | 10,000                  | 3.1 s and 32 MB, all in one sheet                                                                                                     | ExcelJS checks each merge against every other merge in its sheet, so the time grows with the square of the count.                               |
| `stringLength`      | 32,767                  | Bounded by `text`                                                                                                                     | Excel's own maximum length for a cell's text.                                                                                                   |
| `formatLength`      | 255                     | 137 MB with cells showing a format up to the text limit                                                                               | Excel's own maximum length for a number format.                                                                                                 |
| `documentElements`  | 600,000                 | 738 MB, 1.5 s                                                                                                                         | xmldom builds a node for every element. At 1,000,000 elements, memory grew by 1,306 MB.                                                         |
| `paragraphs`        | 100,000                 | Bounded by `documentElements`                                                                                                         | The document diff aligns paragraphs. Unchanged.                                                                                                 |

There is no longer a limit on how much a file compresses. The absolute size limits and capped inflation stop a zip bomb. A ratio limit refused ordinary files, such as a document holding a large plain bitmap, which compresses 914 times.

## What the guard costs a read

The guard is everything `readWorkbook` does before ExcelJS starts:

- find the zip directory
- inflate and check every part
- scan and count every XML part
- lay out the archive that ExcelJS reads

The table below shows the guard as a share of the whole `parseXlsx`, as the median of 7 runs.

| File                          | parseXlsx | of which the guard | Share |
| ----------------------------- | --------- | ------------------ | ----- |
| sample model (Bayview, 62 KB) | 20 ms     | 2.0 ms             | 10.1% |
| 500,000 cells (generated)     | 1,282 ms  | 137 ms             | 10.7% |

The review measured the guard committed with C1 at about 5% of a read. That guard read the directory and counted elements with patterns. The rewrite cost 15% on the sample and 19% at 500,000 cells until these three changes brought it down:

- The scanner now looks at the next few bytes before calling a native search.
- It compares short names in a loop.
- The counting parses cell references without patterns.

## The engine's scanner or saxes

ExcelJS reads XML with saxes, so the engine could have used saxes too. The table times one pass over the same XML parts:

- the engine's scan: UTF-8 checking, the strict grammar, and the workbook counting
- saxes: already-decoded text, counting elements and attributes

| File          | engine scan | saxes  |
| ------------- | ----------- | ------ |
| sample model  | 1.5 ms      | 3.4 ms |
| 500,000 cells | 122 ms      | 248 ms |

The engine keeps its own scanner. It is faster, and it counts in the same pass. It refuses what saxes would accept and the later parsers might read differently, such as a DOCTYPE, an entity Office never writes, or an unescaped `<` or `>` in an attribute. It also needs no new dependency.
