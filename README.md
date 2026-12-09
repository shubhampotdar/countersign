# Countersign

**Pull requests for spreadsheets and documents.** Drafts, change requests, review, approval and three-way merge for native Excel (`.xlsx`) and Word (`.docx`) files, on top of a diff that understands cells, formulas and paragraphs. A working proof of concept, built for people who will never use Git.

TypeScript 7 · React 19 · Express 5 · SQLite · ExcelJS · HyperFormula · Vitest

[Live demo](https://countersign-poc.vercel.app) · [The product](#the-product) · [How it works](#how-it-works) · [Architecture](#architecture) · [Run it](#run-it) · [Research](#what-the-research-found)

![A change request on a 12-sheet financial model: the list of changes filtered to formula changes, the sheet jumping to the selected cell, and the formula before and after](docs/media/diff-tour.gif)

## The explainer, in seven minutes

https://github.com/user-attachments/assets/1c98263e-fa2e-4c15-a4cb-9e7eba19f576

Narrated, and recorded from the running app; GitHub's player starts muted, so turn the sound on. This is a 720p copy sized for the player, and the 1080p original is on the [release page](https://github.com/shubhampotdar/countersign/releases/latest). How it is produced, by driving the real app in a browser, is in [`video/`](video/).

## The problem

Software teams review every change before it lands. A financial model or a contract gets `Model_v7_final_FINAL.xlsx` and an email thread. Version history can tell you that a file changed. It cannot tell you which assumptions moved, which formulas were rewritten, what that did to the IRR, or who agreed to it.

Text diff does not help, because an `.xlsx` file is a zip of XML in which one edited input changes hundreds of cached values, and inserting one row shifts the address of every cell below it. Countersign reads the workbook the way a reviewer would: it works out which rows are the same rows, separates the cells someone edited from the cells that merely recalculated, and shows what the change did to the numbers that matter.

## The product

Everything below is the app in this repository running on its seeded demo data: a property acquisition model, a 12-sheet portfolio model with 3,445 formulas, a purchase agreement and a lease.

### A diff that reads like the change

Every change is classified, and the list filters down to any one kind.

| Kind                | Meaning                                                                                                                  |
| ------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| Input changed       | Someone typed a different number or text into a cell that holds a value.                                                 |
| Formula changed     | The logic changed. A formula replaced by a typed number is flagged separately, because that is how models quietly break. |
| Recalculated        | Nobody touched the cell. Its value moved because something upstream did.                                                 |
| Formatting          | Number format, font or fill only.                                                                                        |
| Inserted or deleted | Rows, columns and whole sheets, including renamed sheets.                                                                |

A formula filled across 120 monthly columns and then rewritten is one entry in the list, not 120.

![A rent formula rewritten across 120 months, shown as one entry: the run outlined in the grid, the formula before and after](docs/images/formula-run.png)

### Structure without the noise

Insert a row and every formula below it has different text. None of them is reported, because none of them changed. Below, one tenant is added on row 14 and another removed on row 22. A formula under the new row is shown as unchanged, with a note that it was `J15` before the rows moved: `=E15+H15` then, `=E16+H16` now.

![A rent roll with one row inserted and one deleted, lined up against the previous version; a formula that only shifted is shown as unchanged](docs/media/structure.gif)

### What the change does to the numbers that matter

A workspace names its key outputs (levered IRR, equity multiple, debt service coverage). Every change request shows how each one moves, in basis points where it is a percentage, and traces the move back to the edits that caused it.

![The key outputs of a change request, each with the edits that drove its move; clicking one jumps to that edit in the sheet](docs/media/trace-output.gif)

### Documents get a real redline

Paragraphs are aligned first and changed paragraphs are compared word by word. A clause moved to another section is shown once, as a move, with the words that changed on the way. The request can be downloaded as a Word file with real tracked changes.

![A Word change request: inserted and deleted words inline, and a paragraph that moved between sections](docs/media/word-redline.gif)

### Review that binds to the bytes

An approval records the SHA-256 of the file that was approved. Upload a new version and earlier approvals are dismissed. A workspace can require a named senior approver when an output moves by more than a set amount, and checks can block a merge: a formula typed over with a number, a new formula error, a balance check that no longer equals zero.

![A change request: what it does to the key outputs, the checks, and who has to approve](docs/images/change-request.png)

### Conflicts decided on screen

If Main moved while a draft was open, both sets of changes are merged cell by cell. The ones that collide are shown side by side, and the key outputs are recalculated for each combination of decisions before anything is written.

![Two conflicts decided on screen, one by choosing a side and one by typing a value; then the merge, and the record that the merged file was read back and verified](docs/media/merge-conflict.gif)

### A merge that proves itself, and a record of it

<table>
  <tr>
    <td width="50%" valign="top">
      <img src="docs/images/merged-and-verified.png" alt="A merged change request: which writer was used and what the self-check confirmed from each side">
      <br>
      <b>Self-check.</b> The merged file is written, read back from its bytes and compared with both sides. If anything was lost or invented, the merge is refused and Main does not move.
    </td>
    <td width="50%" valign="top">
      <img src="docs/images/evidence-pack.png" alt="The evidence pack of a merged change request">
      <br>
      <b>Evidence pack.</b> One page per change request: every file by hash, every change, who approved which exact version, the checks, each conflict and its decision. Also served as JSON.
    </td>
  </tr>
</table>

### Copies that leave and come back

Files get emailed to lenders and counterparties and come back edited. Every download is stamped with the version it came from, so a returned copy is placed on that version and opens as a draft that shows only what the other side changed.

![A lease that came back by email is uploaded, recognised from its stamp as a copy of version 2, and opened as a draft from that version](docs/media/returned-copy.gif)

## How it works

The engine is about 8,000 lines of TypeScript in [`src/engine`](src/engine) with no dependency on the server or the web app. The alignment, the formula rewriting, the classification, the tracing, the merge and the writer are this project's own code; libraries are used to read and write the file formats and to recalculate.

![The ten steps: parse, align, rewrite, classify, group and trace to compare two versions; then three-way merge, recalculate, write and self-check to merge](docs/media/pipeline.svg)

### 1. Identity before comparison

![The same two versions of a rent roll compared by cell address, where five of six rows look changed, and after alignment, where the result is one row inserted, one input changed and one cell recalculated](docs/media/alignment.svg)

Before any cell is compared, the engine decides which row of the old sheet is which row of the new one, and the same for columns and sheets.

- **Signatures.** Each row becomes a signature built from its cells, with formulas written in relative terms (R1C1 style: "two columns to the left", not `D7`). A formula filled across a row, or pushed down by an insertion above it, has the same signature wherever it sits.
- **Pass one, exact anchors.** The longest common subsequence of the two signature sequences pairs the rows that are identical and in the same order. Above six million table entries it switches to signatures that occur exactly once on each side, as patience diff does.
- **Pass two, the gaps.** Between two anchors, the remaining rows are paired by similarity with a small dynamic program that maximises total similarity above a threshold. Text cells count three times as much as numbers, and two rows with the same label always clear the threshold: a row whose every formula was rewritten is still the same row.
- **Rows and columns depend on each other,** so the engine aligns columns, then rows over the paired columns, then each once more.

What is left unpaired is an insertion or a deletion. Sheets are matched by name, then by content, so a renamed sheet is recognised as renamed.

Code: [`common/align.ts`](src/engine/common/align.ts), [`xlsx/align.ts`](src/engine/xlsx/align.ts)

### 2. Formulas compared the way Excel moves them

When a row is inserted, Excel rewrites every reference that points past it. So before an old formula is compared with a new one, the old formula is rewritten through the alignment: `=SUM(K5:K53)` becomes `=SUM(K5:K54)` if a row was inserted inside the range, a reference to a deleted cell becomes `#REF!`, and a reference to a renamed sheet takes the new name. Only if the rewritten formula still differs is it a formula change.

Code: [`xlsx/formula.ts`](src/engine/xlsx/formula.ts)

### 3. Causes and effects

Each aligned pair of cells is classified:

| Old cell | New cell | Result                                                                                                                             |
| -------- | -------- | ---------------------------------------------------------------------------------------------------------------------------------- |
| formula  | formula  | **formula** if the rewritten old formula differs; else **recalculated** if the value differs; else **formatting** if style differs |
| formula  | constant | **formula**, flagged as _typed over_                                                                                               |
| any      | formula  | **formula** (added)                                                                                                                |
| constant | constant | **input** if the value differs; else **formatting**                                                                                |

Inputs and formulas are what someone did. Recalculated cells are what that did. One request in the demo is _120 formulas, 994 recalculated, 2 rows inserted_: the reviewer reads the first and the last, and the 994 stay out of the way. Numbers are compared with a relative tolerance of one part in a billion, and a formula that calls a volatile function (`NOW`, `RAND`, `OFFSET`) is never reported as recalculated.

Adjacent cells that changed the same way, in relative terms, fold into one run:

```text
Gross potential rent · B7:DQ7 · 120 cells

before  ='Rent Roll'!$J$54/12*(1+Assumptions!$B$24)^(B$4-1)
after   ='Rent Roll'!$J$54/12*INDEX('Annual CF'!$B$6:$K$6,1,B$4)
```

Code: [`xlsx/classify.ts`](src/engine/xlsx/classify.ts), [`xlsx/runs.ts`](src/engine/xlsx/runs.ts)

### 4. Tracing an output to its drivers

A key output is recorded by position and followed through every later version with the same alignment maps, so it stays on the same cell when rows are inserted above it. To explain a move, the engine takes the direct edits of the diff (inputs, formulas, typed-over cells, inserted and deleted rows and columns, never recalculated cells) and walks formula references backwards from the output. An edit is a driver if one of its cells is reachable.

In the request above, levered IRR moves from 11.0% to 11.6% (+58 bps), and the drivers are the 120-month formula run and two rows inserted on the sheet it reads. Tracing stops at references built at run time (`INDIRECT`, `OFFSET`), whole-column references, other workbooks and defined names. An output that moved with no driver found is shown as moved and unexplained, not with a guess.

Code: [`xlsx/trace.ts`](src/engine/xlsx/trace.ts), [`xlsx/deps.ts`](src/engine/xlsx/deps.ts)

### 5. Three-way merge

![A base version branching into Main and a draft and merging again; in the example three cells are decided by a person and the rest merge automatically; the merged file is written by copy, patch or rebuild and then self-checked](docs/media/merge.svg)

A merge diffs base to Main and base to the draft with everything above, then combines the two in base coordinates, structure first:

- **Sheets.** Added on one side: added. Removed on one side: removed, unless the other side edited it.
- **Rows and columns.** In each gap between base rows, Main's insertions come first, then the draft's, with identical insertions collapsed. A deletion wins unless the other side edited a cell in that row.
- **Cells,** in merged coordinates, with the formulas of all three versions rewritten for every structural change on both sides. One side changed it: take that side. Both changed it to the same thing: take it. Both changed it differently: a person decides.

Conflicts compare formulas, not values. In the example, both sides rewrote the loan sizing formula and both versions evaluate to $50,700,000, which a value comparison would have merged silently. A formula from one side that refers to cells the other side deleted is also raised, not written as `#REF!`. After the cell merge, every formula is recalculated, because a merged workbook can hold a combination of inputs that neither side ever calculated.

Code: [`xlsx/merge.ts`](src/engine/xlsx/merge.ts), [`xlsx/merge-axis.ts`](src/engine/xlsx/merge-axis.ts), [`xlsx/merge-cells.ts`](src/engine/xlsx/merge-cells.ts), [`xlsx/recalc.ts`](src/engine/xlsx/recalc.ts)

### 6. Patch, do not regenerate

Every library that writes `.xlsx` from scratch drops something: charts, pivot tables, conditional formats, macros. So the writer opens Main's own package and changes only what the merge changed. Every zip entry it does not touch is copied byte for byte. On a sheet whose rows did not move, only the changed `<c>` elements are rewritten. Where rows were inserted or deleted, the cell data is regenerated with each cell keeping its style, and every other address in the sheet (merged ranges, conditional formats, data validation, chart series, defined names) is shifted the way Excel would shift it.

When it cannot do that safely, it falls back to a rebuild with ExcelJS, which can lose charts and pivot tables, and the change request page says so before anyone merges.

Code: [`xlsx/patch.ts`](src/engine/xlsx/patch.ts), [`xlsx/rebuild.ts`](src/engine/xlsx/rebuild.ts)

### 7. Do not trust the merge

Before Main moves, the written bytes are parsed again and diffed against each side independently. Every change the draft made must be in the file, every change Main made must be in the file, and nothing else may differ, apart from the conflicts a person decided. Anything left over is _residue_: something the merge or the writer lost or invented. A merge with residue is refused and kept on record as a refused attempt.

The self-check uses the same diff as everything else, so it cannot catch a mistake the diff itself makes. It does catch writer mistakes, which is what it is for.

Code: [`xlsx/selfcheck.ts`](src/engine/xlsx/selfcheck.ts)

### Documents

Word splits a paragraph into runs unpredictably on every save, so the document engine never compares XML. It reads the body into paragraphs and tables, aligns them with the same two-pass alignment as rows, and diffs changed paragraphs word by word, where a token is a whole word with its punctuation: _(3%)_ to _(3.5%)_ reads as one replaced word, the way a lawyer marks it up. Deleted and inserted paragraphs of eight words or more whose words overlap by 60% are paired as a move. The merge is paragraph by paragraph, and the merged file is rebuilt from the original paragraph XML of whichever side each paragraph came from, so numbering and styles survive.

Code: [`src/engine/docx`](src/engine/docx)

The full explanation, with every threshold and the places where it is approximate or wrong, is in [how the diff works](docs/how-the-diff-works.md).

## Architecture

![A React app in the browser talks JSON to one Node.js process: an API, a workflow layer and a model cache on top of the file engine, with SQLite and a content-addressed blob store underneath](docs/media/architecture.svg)

| Part              | Built with                             | What it does there                                                                                                          |
| ----------------- | -------------------------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| Workbook engine   | ExcelJS 4                              | Reads `.xlsx` into the engine's model, and writes the rebuild fallback                                                      |
|                   | JSZip 3                                | Opens the `.xlsx` package so the patch writer can edit it in place                                                          |
|                   | HyperFormula 3                         | Recalculates a workbook after a merge or a browser edit. Tracing does not use it: that is the engine's own reference parser |
|                   | SSF                                    | Turns a value and a number format into the text Excel would display                                                         |
| Document engine   | JSZip 3, xmldom                        | Reads and rewrites Word XML, including real tracked changes                                                                 |
|                   | diff 9                                 | Word-level comparison inside a changed paragraph                                                                            |
| Server            | Express 5, multer                      | JSON API with one module per record type, and file uploads                                                                  |
|                   | `node:sqlite`                          | Metadata. Built into Node 22, so there is no native module to compile                                                       |
|                   | Blob store                             | File contents addressed by SHA-256: versions are immutable and identical uploads are stored once                            |
| Web app           | React 19, React Router 7, Vite 8       | The sheet grid, the redline and the review pages, rendering the engine's models directly                                    |
| Tests and tooling | TypeScript 7, Vitest 5, puppeteer-core | Strict compiler settings, 119 unit and integration tests, and 83 checks of the whole workflow in Chrome                     |
|                   | oxlint, Prettier                       | Lint with warnings as failures, and one formatting config for the repository                                                |

The dependency rule is one-way: the server and the web app import the engine, and the engine imports neither. The web app reaches it through a browser entry point that exports types and the pure tracing functions only, which keeps ExcelJS, JSZip and HyperFormula out of the browser bundle.

**The vocabulary maps onto Git on purpose,** but is written for people who do not use it:

| Here           | In Git or GitHub | What it is                                                                        |
| -------------- | ---------------- | --------------------------------------------------------------------------------- |
| Workspace      | repository       | Files and the rules for merging into them                                         |
| Version        | commit           | Immutable bytes, identified by SHA-256                                            |
| Draft          | branch           | Starts from a version of Main; each upload or browser edit adds a version         |
| Change request | pull request     | Asks to merge a draft into Main                                                   |
| Review         | review           | Approve or request changes, bound to the hash of the version reviewed             |
| Check          | CI check         | A rule run on every new version of a draft                                        |
| Merge record   | merge commit     | Every attempt: inputs, conflict decisions, writer used, self-check, output impact |
| Key output     | (none)           | A cell the team watches, followed through row and column changes to every version |

**Because every cache key is a content hash, nothing is ever stale.** Parsing the largest demo workbook (12 sheets, 4,622 cells) takes 25 to 50 ms on a laptop and diffing two versions about 180 ms. Parsed models, alignments, diffs and merge results are cached by the hashes of their inputs, so a page that needs the same three models several times parses each once.

More in [architecture](docs/architecture.md): the data model, the request lifecycle from upload to merge, storage, the API and the evidence pack.

### The code

| Area                       | Files | Lines  | What is there                                                       |
| -------------------------- | ----- | ------ | ------------------------------------------------------------------- |
| [`src/engine`](src/engine) | 48    | 8,200  | Parse, align, diff, trace, merge, write, self-check, checks         |
| [`src/server`](src/server) | 37    | 4,900  | API, the workflow rules, storage and check adapters                 |
| [`src/web`](src/web)       | 48    | 10,200 | Pages, the sheet grid, the redline, conflict resolution             |
| [`tests`](tests)           | 16    | 2,700  | Engines, writer fidelity, tracing, workflow rules, API input checks |
| [`scripts`](scripts)       | 38    | 7,300  | The seeded demo models and documents, and the browser suite         |

No `any`, no non-null assertions and no lint findings. The unit tests include the patch writer's fidelity (untouched package parts stay byte for byte identical) and every kind of change on the 12-sheet model. The browser suite drives the whole workflow in Chrome, including merges with conflicts, and reads every merged file back.

## Repository layout

| Path                                               | What is there                                                                                                                                                                   |
| -------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [`src/`](src/)                                     | The application: the file engine, the server and the web app.                                                                                                                   |
| [`tests/`](tests/)                                 | Unit and integration tests, one folder per area of `src/`.                                                                                                                      |
| [`scripts/`](scripts/)                             | The seeded demo, the browser suite and developer tools.                                                                                                                         |
| [`examples/`](examples/)                           | Sample workbooks and documents to upload to the demo.                                                                                                                           |
| [`docs/`](docs/)                                   | Start with [development](docs/development.md), which has a tour of the demo with a link for each kind of change; then the architecture, how the diff works and the limitations. |
| [`deploy/vercel/`](deploy/vercel/)                 | The build of the hosted demo.                                                                                                                                                   |
| [`docs/research/`](docs/research/)                 | Four reports: the market, the first use case, the technical approach, and why this product does not already exist.                                                              |
| [`tools/explainer-video/`](tools/explainer-video/) | The pipeline that produced the explainer video and the recordings on this page by driving the real app in a browser.                                                            |
| [`docs/media/`](docs/media/)                       | The diagrams and recordings on this page.                                                                                                                                       |
| [`PLAN.md`](PLAN.md)                               | The plan for building version 1.0 out from the proof of concept.                                                                                                                |

## Run it

Requires Node.js 22.13 or newer. There are no native build steps, API keys or external services.

```bash
npm install
npm run demo
```

Open http://localhost:4300. The first run creates the demo data: three workspaces and a set of change requests that between them show every kind of change. The home page lists where to find each one. The demo has no sign-in: a menu switches between five sample people, so one browser can author, review and approve. `npm start` runs a real instance instead, which asks you to create the first administrator.

```bash
npm run check   # type check, lint, format check and 119 unit tests
npm run e2e     # the whole workflow in a local Chrome: 83 checks
```

## What the research found

The idea looks obvious, so the last report asks why it does not already exist. The short version: it has been tried many times. Merge for Excel has been on sale for a decade and stayed small, because people arrange their work so they never need it: one person holds the file and others take turns. What people feel is the lack of review, and that is served cheaply enough today (a redline tool, two slides flipped back and forth) that nobody has paid for more. The thing that may change it is AI agents editing these files, since an agent working on a copy is exactly the parallel editor that people avoided being. The reports are in [`docs/research/`](docs/research/), each with its sources and a list of what could not be verified.

## Status and limits

This is a proof of concept, and it is honest about what that means:

- **No output file has been opened in Excel or Word.** Neither was available on the machine it was built on. Files are verified by reading them back with independent libraries and by the self-check, which is not the same thing.
- **Recalculated values come from [HyperFormula](https://github.com/handsontable/hyperformula), not Excel.** Functions it does not support keep the value Excel last cached. HyperFormula is licensed under GPL-3.0, which matters for anything built on this.
- **The alignment thresholds are tuned on the demo data,** not on a corpus of real models. Sorting a table can make the aligner pair rows differently from how a person would.
- **There is no sign-in.** The demo lets you act as any of five seeded people.
- **One process, one SQLite file.** Storage and check execution sit behind interfaces, but only the local implementations exist.
- Charts, pivot tables, defined names and cell comments are not compared. Documents merge paragraph by paragraph, not word by word.

The complete list is in [limitations](docs/limitations.md).

## How this was built

The research, the application and the video were produced in November 2026 with [Claude Code](https://claude.com/claude-code), using separate agent sessions for research, building and the video, coordinated from one conversation. The research reports say how each claim was checked. The application is covered by unit tests and a browser run of the whole workflow, both of which run from the commands above.
