# Countersign

[![CI](https://github.com/shubhampotdar/countersign/actions/workflows/ci.yml/badge.svg)](https://github.com/shubhampotdar/countersign/actions/workflows/ci.yml)

Pull requests for spreadsheets and documents: a working proof of concept of drafts, change requests, review, approval and three-way merge for native Excel (`.xlsx`) and Word (`.docx`) files, built for people who will never use Git.

[Live demo](https://countersign-poc.vercel.app) · [Explainer video (7 min)](https://github.com/shubhampotdar/countersign/releases/latest) · [How the diff works](poc/docs/how-the-diff-works.md) · [Research](research/)

![The Changes view of a change request on a financial model: the list of changes, the sheet, and the details of the selected cell](poc/docs/images/workbook-diff.png)

## The problem

Software teams review every change before it lands. A financial model or a contract gets `Model_v7_final_FINAL.xlsx` and an email thread. Version history can tell you that a file changed. It cannot tell you which assumptions moved, which formulas were rewritten, what that did to the IRR, or who agreed to it.

Text diff does not help, because an `.xlsx` file is a zip of XML in which one edited input changes hundreds of cached values, and inserting one row shifts the address of every cell below it. Countersign reads the workbook the way a reviewer would: it works out which rows are the same rows, separates the cells someone edited from the cells that merely recalculated, and shows what the change did to the numbers that matter.

## What it does

**For a workbook**, every changed cell is classified:

| Kind                | Meaning                                                                                                                  |
| ------------------- | ------------------------------------------------------------------------------------------------------------------------ |
| Input changed       | Someone typed a different number or text into a cell that holds a value.                                                 |
| Formula changed     | The logic changed. A formula replaced by a typed number is flagged separately, because that is how models quietly break. |
| Recalculated        | Nobody touched the cell. Its value moved because something upstream did.                                                 |
| Formatting          | Number format, font or fill only.                                                                                        |
| Inserted or deleted | Rows, columns and whole sheets, including renamed sheets.                                                                |

A formula filled across 120 monthly columns and then rewritten is one entry in the change list, not 120.

**For a document**, paragraphs are aligned first and changed paragraphs are compared word by word, so the view is a redline: inserted and deleted words, new and removed paragraphs, and paragraphs that moved. A change request can be exported as a Word file with real tracked changes.

**Around the diff** is the workflow that makes it a review and not a comparison:

- **A protected main version.** Nobody edits it directly. You start a draft, upload your edited file or edit in the browser, and open a change request.
- **Impact on key outputs.** Each workspace names the cells people care about (IRR, equity multiple, coverage). A change request shows how each one moves and traces the move back to the edits that caused it.
- **Comments** on a cell or a paragraph.
- **Approvals tied to a version.** An approval records the SHA-256 of the file that was approved. Upload a new version and earlier approvals are dismissed.
- **Rules and checks.** A workspace can require a named senior approver when an output moves by more than a set amount, and checks (a formula typed over with a number, a new formula error, a balance check that no longer equals zero) can block a merge.
- **Three-way merge.** If the main version moved while a draft was open, both sets of changes are merged cell by cell or paragraph by paragraph. Changes that collide are shown side by side for a person to decide.
- **A merge that proves itself.** The merged file is written, read back, and compared against both sides. If anything was lost or invented, the merge is refused.
- **An evidence record** for each change request: versions, reviewers, checks and decisions, each identified by file hash.

## How it works

```mermaid
flowchart LR
  D[Draft file] --> P[Parse into a model]
  M[Main version] --> P
  P --> A[Align rows, columns<br/>and paragraphs]
  A --> C[Classify each change]
  C --> T[Trace key outputs<br/>to their drivers]
  T --> R[Review: comments,<br/>approvals, checks]
  R --> G[Three-way merge<br/>against the common base]
  G --> W[Patch the main file]
  W --> V[Recalculate and<br/>self-check]
  V --> M
```

The ideas that carry the weight:

1. **Identity before comparison.** Rows, columns and paragraphs are aligned in two passes: exact matches anchor the sequence, then the gaps between anchors are paired by similarity. What is left unpaired is an insertion or a deletion. Everything else is compared against its true counterpart, so an inserted row does not make every row beneath it look changed.
2. **Compare formulas the way Excel moves them.** When a row is inserted, Excel rewrites every reference that points past it. Before comparing, the old formula is rewritten for the structural changes that happened, so a reference that only shifted is not reported as a formula change.
3. **Effects are not causes.** A cell whose formula is unchanged but whose value moved is recorded as recalculated and kept out of the list of edits. To explain a moved output, the engine walks the formula references backwards from that output and reports which edits sit upstream of it.
4. **Merge on structure first, then cells.** Sheets, then rows and columns, then cells in merged coordinates, each with the usual three-way rule: one side changed it, take that side; both changed it the same way, take it; both changed it differently, ask a person. Deleting a row that the other side edited is also a conflict.
5. **Patch, do not regenerate.** Every library that writes `.xlsx` from scratch drops something (charts, pivot tables, conditional formats). The writer copies untouched parts of the original package byte for byte and rewrites only the cells that changed. Where it cannot do that safely it falls back to a rebuild and says so.
6. **Do not trust the merge.** After writing, the result is parsed from its bytes and diffed against each side independently. Every change either side made must be present, and nothing else may differ, apart from conflicts a person decided.

The full explanation, with worked examples from the demo data and the places where it is approximate, is in [how the diff works](poc/docs/how-the-diff-works.md). The system around the engine is described in [architecture](poc/docs/architecture.md).

## Repository layout

| Path                     | What is there                                                                                                                                                 |
| ------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [`poc/`](poc/)           | The application: a TypeScript engine with no framework dependencies, an Express API on SQLite, and a React front end. Start with its [README](poc/README.md). |
| [`research/`](research/) | Four reports: the market, the first use case, the technical approach, and why this product does not already exist.                                            |
| [`video/`](video/)       | The pipeline that produced the explainer video by driving the real app in a browser.                                                                          |
| [`PLAN.md`](PLAN.md)     | The product plan as it stood after the first three reports.                                                                                                   |

## Run it

Requires Node.js 22.13 or newer. There are no native build steps, API keys or external services.

```bash
cd poc
npm install
npm start
```

Open http://localhost:4300. The first start creates the demo data: three workspaces, including a 12-sheet property portfolio model with 3,445 formulas, and a set of change requests that between them show every kind of change. The home page lists where to find each one.

```bash
npm run check   # type check, lint, format check and 119 unit tests
npm run e2e     # the whole workflow in a local Chrome: 83 checks
```

## What the research found

The idea looks obvious, so the last report asks why it does not already exist. The short version: it has been tried many times. Merge for Excel has been on sale for a decade and stayed small, because people arrange their work so they never need it: one person holds the file and others take turns. What people feel is the lack of review, and that is served cheaply enough today (a redline tool, two slides flipped back and forth) that nobody has paid for more. The thing that may change it is AI agents editing these files, since an agent working on a copy is exactly the parallel editor that people avoided being. The reports are in [`research/`](research/), each with its sources and a list of what could not be verified.

## Status and limits

This is a proof of concept, and it is honest about what that means:

- **No output file has been opened in Excel or Word.** Neither was available on the machine it was built on. Files are verified by reading them back with independent libraries and by the self-check, which is not the same thing.
- **Recalculated values come from [HyperFormula](https://github.com/handsontable/hyperformula), not Excel.** Functions it does not support keep the value Excel last cached. HyperFormula is licensed under GPL-3.0, which matters for anything built on this.
- **There is no sign-in.** The demo lets you act as any of five seeded people.
- **One process, one SQLite file.** Storage and check execution sit behind interfaces, but only the local implementations exist.
- The engine does not follow `INDIRECT`, `OFFSET`, whole-row or whole-column references or defined names when tracing, and it merges documents paragraph by paragraph, not word by word.

The complete list is in [limitations](poc/docs/limitations.md).

## How this was built

The research, the application and the video were produced in November 2026 with [Claude Code](https://claude.com/claude-code), using separate agent sessions for research, building and the video, coordinated from one conversation. The research reports say how each claim was checked. The application is covered by unit tests and a browser run of the whole workflow, both of which run from the commands above.
