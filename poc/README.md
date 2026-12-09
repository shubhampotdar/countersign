# Countersign: change requests for spreadsheets and documents

Countersign brings the pull-request workflow to Excel workbooks and Word documents. A change to a
financial model or a contract is made on a draft, proposed as a change request, reviewed against a
diff that understands cells, formulas and paragraphs, approved, and merged into Main with a
three-way merge that checks its own result. It is a working proof of concept, aimed at finance and
legal teams rather than developers.

![A change request on a workbook: what it does to the key outputs, the checks, and who has to approve](docs/images/change-request.png)

## What it does

- **A diff that reads like the change.** Inputs, formulas, recalculated values and formatting are
  told apart. A formula rewritten across 120 months is one entry, not 120. Inserted and deleted rows,
  columns and sheets are recognised, so the formulas that merely shifted with them are not listed.
  Documents get a word-level redline with moved paragraphs shown once.
- **What a change does to the numbers that matter.** A team marks key outputs (levered IRR, DSCR).
  Every draft and request shows how they move, and which edits moved them.
- **Merging that proves itself.** Concurrent changes merge cell by cell or paragraph by paragraph.
  Conflicts are decided on screen with the outputs recalculated live. The merged file is written by
  patching Main's own package where possible, then read back and compared with both sides before
  Main moves.
- **Review that binds to bytes.** An approval records the SHA-256 of the version it saw; a new
  version dismisses it. A workspace rule can require a named approver when an output moves more than
  a set number of basis points.
- **An evidence pack** per request: every file by hash, every change, reviews, checks, conflict
  decisions and the self-check, as a printable page and as JSON.
- **Copies that come back.** Downloads are stamped with their version, so a file returned by email
  is placed on the version it came from and can become a draft.

Everything runs locally: no external services, no API keys.

## Quick start

Requires Node.js 22.13 or newer (it uses the built-in `node:sqlite`).

```bash
npm install
npm start
```

Open http://localhost:4300. The first start creates the demo data in `data/` and sample files to
upload in `demo-files/` (about 10 seconds), and builds the web app. There is no sign-in: the menu
at the top right switches between five seeded people, so the same browser can author, review and
approve.

| Person          | Role                                   |
| --------------- | -------------------------------------- |
| Priya Raman     | Analyst, Acquisitions                  |
| Marcus Chen     | Associate, Acquisitions                |
| Elena Vasquez   | Vice President, Acquisitions           |
| David Okafor    | General Counsel, Legal                 |
| Sarah Whitfield | Managing Partner, Investment Committee |

## A short tour

The demo has three workspaces: a single-asset acquisition (_120 Harbor Way_), a medical office
portfolio with a 12-sheet, 3,445-formula model and a 76-paragraph purchase agreement (_Bayview_),
and a fund budget-versus-actuals workbook (_Fund II_). The home page links one example request per
kind of change. On a freshly seeded demo the links below are stable.

![The Changes view of a request that contains every kind of workbook change](docs/images/workbook-diff.png)

| To see                                                      | Open                                                  |
| ----------------------------------------------------------- | ----------------------------------------------------- |
| Every kind of workbook change in one request                | [/cr/22/changes](http://localhost:4300/cr/22/changes) |
| A formula changed across a 120-month run                    | [/cr/13/changes](http://localhost:4300/cr/13/changes) |
| One formula, and the values it recalculates                 | [/cr/14/changes](http://localhost:4300/cr/14/changes) |
| Formulas typed over with numbers (a check fails)            | [/cr/15](http://localhost:4300/cr/15)                 |
| Formatting only                                             | [/cr/16/changes](http://localhost:4300/cr/16/changes) |
| A column inserted and a column deleted                      | [/cr/17/changes](http://localhost:4300/cr/17/changes) |
| A sheet added                                               | [/cr/18/changes](http://localhost:4300/cr/18/changes) |
| Conflicts on a formula, a deleted row and an input          | [/cr/19/merge](http://localhost:4300/cr/19/merge)     |
| Paragraphs inserted, deleted and moved                      | [/cr/21/changes](http://localhost:4300/cr/21/changes) |
| A row inserted and a sheet added in a smaller workbook      | [/cr/24/changes](http://localhost:4300/cr/24/changes) |
| A request blocked until the managing partner approves       | [/cr/3](http://localhost:4300/cr/3)                   |
| Conflicts decided with the outputs recalculated as you type | [/cr/4/merge](http://localhost:4300/cr/4/merge)       |
| A Word redline (tracked changes) to download                | [/cr/6](http://localhost:4300/cr/6)                   |

A few things to try on _120 Harbor Way_:

1. **Make a change the normal way.** As Marcus, open the model, start a draft, download it, edit it
   in Excel and drop it back (or use _Edit in browser_, or the demo's _sample edited copy_). The
   draft shows the change and what it does to the five key outputs.
2. **Review and merge.** Ask for review. If levered IRR moves more than 50 bps the request needs
   Sarah's approval as well as Elena's. Approve as each, then merge: the request reports which
   changes from each side it confirmed in the written file.
3. **Resolve conflicts.** On request 4 (_Refinance case_), Main has changed the same cells since the
   draft started. Decide each conflict, watch the outputs update, merge, then open the **Evidence
   pack**.
4. **Place a returned copy.** On the lease, upload `demo-files/Office Lease - tenant comments.docx`.
   Its stamp says which version it was downloaded from, by whom and when; open it as a draft from
   that version.

![Conflicts decided on screen, with the key outputs recalculated for the decisions](docs/images/conflicts.png)

## How it works

The server keeps metadata in SQLite and file contents in a store addressed by SHA-256, so every
version is immutable and identified by a hash anyone can recompute. Everything specific to workbooks
or documents is behind one interface, `FileEngine` (parse, diff, merge, write, checks), which knows
nothing about the web or the database.

For a workbook, the engine aligns the rows and columns of two versions by content, rewrites the old
formulas as they would read after the structural changes, and only then compares cells, so that a
formula which merely shifted is not reported. It classifies each changed cell as an input, a formula,
a recalculated value or formatting, groups adjacent changes into runs, and traces moved outputs back
through the dependency graph to the edits that moved them. A merge applies both sides' changes to the
common ancestor, recalculates with HyperFormula, writes the file by editing Main's package in place,
reads the written bytes back and diffs them against both sides. Documents are aligned by paragraph,
diffed word by word, and can be written back as Word tracked changes.

- [Architecture](docs/architecture.md): the data model, storage, the request lifecycle from upload
  to merge, where the engine sits.
- [How the diff works](docs/how-the-diff-works.md): alignment, classification, tracing, three-way
  merge, the writer and the self-check, with worked examples from the demo data.
- [Limitations](docs/limitations.md): what has not been verified and what is out of scope.

## Scripts

| Command          | What it does                                                    |
| ---------------- | --------------------------------------------------------------- |
| `npm start`      | Seed if there is no data, build the web app, serve on port 4300 |
| `npm run reset`  | Delete `data/` and seed the demo again                          |
| `npm run dev`    | API with reload on port 4300, Vite with hot reload on port 5173 |
| `npm run check`  | Typecheck, lint, format check and unit tests, as CI runs them   |
| `npm test`       | Unit and integration tests (Vitest)                             |
| `npm run e2e`    | The browser suite in a local Google Chrome (see Testing)        |
| `npm run build`  | Build the web app into `dist/web`                               |
| `npm run lint`   | oxlint; warnings fail                                           |
| `npm run format` | Prettier, with the repository's config                          |

The server reads `PORT` (default 4300), `COUNTERSIGN_DATA` (default `./data`) and
`COUNTERSIGN_DIST` (default `./dist/web`).

## Project layout

```text
src/engine/     file engines: parse, diff, merge, write, recalculate, checks; no web, no database
src/server/     Express server: api/ (routes), workflow/ (the rules), storage/ and checks/ (adapters)
src/web/        React app
src/shared/     names the server and the web app both display
scripts/        demo data (seed, lib/), start, the browser suite (e2e/), developer tools (dev/)
tests/          Vitest
docs/           architecture, how the diff works, limitations, screenshots
vercel/         entry point for the hosted demo
```

## Testing

`npm test` runs the unit and integration tests: the workbook and document engines on generated
files and on the seeded models, the patch writer's fidelity (untouched package parts stay byte for
byte identical), key outputs and tracing, the workflow rules end to end on a temporary database, the
API's input checks and error answers, and serving the web app.

`npm run e2e` seeds its own copy of the data, builds the app into `dist-e2e/`, starts it on port 4310
and drives the whole workflow in Google Chrome (set `CHROME_PATH` if Chrome is not in the usual
place): uploads, reviews, merges with conflicts, documents, returned copies, the editor and every
kind of change. It checks each merged file by reading it back, and writes screenshots and a log to
`test-results/`. Its seed also rewrites `demo-files/`, whose stamps then point into the suite's
database; run `npm run reset` before using those files against the local demo again.

CI ([`.github/workflows/ci.yml`](../.github/workflows/ci.yml)) runs the typecheck, lint, format
check, unit tests and build on every push and pull request. The browser suite is not part of CI: it
has been run on macOS only, and has not been tried on a hosted runner.

Tooling notes:

- Linting uses [oxlint](https://oxc.rs/docs/guide/usage/linter) rather than typescript-eslint,
  because typescript-eslint does not support TypeScript 7, which this project uses. The rule names
  are the same (`typescript/*`, `react-hooks/*`, `jsx-a11y/*`, `import/no-cycle`).
- The compiler runs with `strict` plus `noUnusedLocals`, `noUnusedParameters`, `noImplicitOverride`,
  `noFallthroughCasesInSwitch` and `noImplicitReturns`. `noUncheckedIndexedAccess` is off: it
  reports about 670 sites, nearly all lookups into arrays and records inside alignment and merge
  loops whose indexes come from the same structure, where a check would add noise rather than catch
  bugs.

## Limitations

The most important ones: no file written by the app has been opened in Excel or Word; recalculation
is HyperFormula (GPLv3), not Excel; there are no accounts, so anyone who can reach the server can act
as anyone; and it is one process with an in-memory cache. The full list is in
[docs/limitations.md](docs/limitations.md).
