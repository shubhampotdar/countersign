# Countersign (codename): change requests for spreadsheets and documents

A working proof of concept of "GitHub for knowledge work": drafts, versions, change requests with a visual
semantic diff, cell- and paragraph-level comments, approvals, checks, three-way merge and conflict resolution
for **Excel workbooks (.xlsx)** and **Word documents (.docx)**, aimed at finance and legal teams rather than
developers. It is explicitly not version history: Main is protected, every change arrives through a reviewed
change request, and concurrent changes are merged cell by cell (or paragraph by paragraph).

Round 2 adds what the research says buyers pay for: **what a change does to the key outputs** (with a sign-off
rule keyed on impact), **merges that prove themselves** and a **lossless writer** that patches Main's own file,
a one-click **evidence pack** with SHA-256 hashes, **compare two files** with no workspace, **locked named
versions** with "what changed since", and **version stamps** that place a copy which went out by email and came
back edited. Two stretch items are also done: a non-blocking "these changes interact" warning, and a
tracked-changes **redline .docx** export.

The name is a placeholder kept in one constant (`APP_NAME` in `src/shared/glossary.ts`).

> **Not opened in real Excel or Word.** Neither Excel, Word nor LibreOffice is installed on the machine this
> was built on, so no output file has been opened in them. Files were verified by re-reading them with ExcelJS,
> JSZip and this project's own parsers, by byte comparison of package parts, and by the self-check.

## Run it

Requirements: Node.js 22.13 or newer (uses the built-in `node:sqlite`, so there is no native build step).
Everything runs locally and offline after `npm install`: no API keys, no external services, no LLM calls.

```bash
npm install && npm start
```

Then open **http://localhost:4300**. The first `npm start` creates the demo data (about 10 seconds), builds
the web app and starts the server. Later starts reuse the data. After upgrading from round 1, run
`npm run reset` once (the database layout changed; the app says so if you forget).

| Command | What it does |
|---|---|
| `npm start` | seed if needed, build the web app, serve on http://localhost:4300 |
| `npm run reset` | wipe `data/` and recreate the demo data (then `npm start`) |
| `npm test` | unit tests (Vitest): engines, writer fidelity, key outputs, workflow rules, stamps |
| `npm run e2e` | drives the whole workflow in your installed Google Chrome, saves screenshots to `docs/screenshots/`, verifies merged files (own data copy, port 4310) |
| `npm run dev` | API on :4300 with reload, Vite with hot reload on :5173 |
| `npm run typecheck` | TypeScript check of everything |

There is no sign-in. Use the person menu at the top right to act as one of five seeded people:

| Person | Role | Typical use in the demo |
|---|---|---|
| Priya Raman | Analyst, Acquisitions | builds the model |
| Marcus Chen | Associate, Acquisitions | drafts model and lease changes |
| Elena Vasquez | Vice President, Acquisitions | approves model changes |
| David Okafor | General Counsel, Legal | approves lease changes |
| Sarah Whitfield | Managing Partner, Investment Committee | the named senior approver for big moves in the outputs |

## Demo (click path, about eight minutes)

The seed data is one workspace, **120 Harbor Way Acquisition**, with a real-estate acquisition model
(Assumptions, Rent Roll, Cash Flow with a chart and a conditional format, Returns with IRR/NPV; genuine
formulas) and an office lease, plus nine change requests: four merged, two open that merge cleanly although
Main moved on, and two open that conflict with later changes on Main. The model has five key outputs (levered
IRR, equity multiple, NPV, year-1 NOI, year-1 debt service coverage), its Main version 2 is locked as
**IC version**, the lease's version 2 is locked as **Sent to tenant**, and the workspace rule says a move of
more than **50 bps** in a percentage key output needs **Sarah Whitfield**.

**0. One person, two files (30 s).** On the home page click **Compare two files**, then *Try two sample
workbooks* (or drop any two .xlsx or .docx files). You get the change summary and the full visual diff
instantly; nothing is stored. This is the on-ramp: value before anyone adopts a workflow.

**1. Main is protected; see who changed what (30 s).** Act as *Marcus Chen*. Open the workspace, then
*Harbor Way Acquisition Model.xlsx*. Note the locked **IC version** at the top. Click cell **B13** (Interest
rate): *Last changed by Marcus Chen in #7 Lender term sheet*. The *Key outputs* tab lists the five outputs; select
any cell on the Main tab and choose **Make this a key output** to add one.

**2. Make a change the normal way (1 min).** **Start a draft** ("2027 opex budget"). On the draft page click
*Download latest*, edit in Excel, and drag it back. (No Excel? *Demo: download a sample edited copy* raises opex
and rewrites the reserve formulas. Or **Edit in browser**.) The draft shows "52 cells changed on 3 sheets: 1
input, 5 formulas, 46 recalculated" and, at the top, **What this does to the outputs**: IRR 7.9% → 7.0% (−93 bps),
and so on.

**3. Ask for review, read the diff (1.5 min).** **Ask for review**. The request opens with the outputs panel,
the checks, and in the merge box *Needs sign-off from Sarah Whitfield* (IRR moved more than 50 bps). The
**Changes** tab shows inputs (amber), formulas (violet) and recalculated cells (pale blue). Comment on a cell.

**4. Approve, sign off, merge (1 min).** Switch to *Elena* and **Approve**: still blocked, because the rule needs
Sarah. Switch to *Sarah* and **Approve**. **Merge into Main**. The merge box now says **Merge verified**, and
the reviewer list shows which exact draft version (SHA-256) each person approved.

**5. A structural merge that proves itself (1 min).** Open **#3 Add Brightline Dental**: its draft inserted a
rent-roll row; Main has since changed the rate and deleted a tenant. The merge box shows *No conflicts*, a
**These changes interact** notice (both sides feed Levered IRR), and the impact rule. Approve as Elena and
Sarah, merge: *Merge verified: N changes from the draft and M from Main are present, and nothing else differs.
Written by patching Main's file.* The chart and the conditional format are still in the file.

**6. Resolve conflicts with live outputs, then the evidence pack (1.5 min).** As Sarah approve **#4 Refinance
case**, then as anyone open it and **Resolve conflicts**. Delete the Coastal Title row and type `6.15%` for the
interest rate: the outputs panel at the top recalculates for your decisions as you type. **Complete merge**.
Then click **Evidence pack**: the printable change-control record (reason, exact files by SHA-256, every input
and formula change, output impact, who authored and approved which version, checks, each conflict and its
decision, the self-check, the audit trail). **Download JSON** for the machine-readable version.

**7. Documents (1 min).** Act as *David*. **#6 Tenant redline** → *Changes*: inline redline or side by side.
**Redline (.docx)** downloads the same changes as real Word tracked changes. Approve and merge. **#5 Ten-year
term** → *Resolve conflicts*: type the combined wording, delete the paragraph, merge.

**8. A copy that went out and came back (1 min).** On the lease, click **Upload a returned copy** and drop
`demo-files/Office Lease - tenant comments.docx`: *This copy was downloaded from Main version 2 (Sent to tenant)
on 13 Nov, 2:05 pm Pacific (shown in your time zone) by David Okafor*. **Open as a new draft from version 2**, ask for review: it is a change request against
exactly what was sent, and it merges cleanly with everything Main has done since. On the model, drop
`demo-files/Harbor Way Model - from lender.xlsx` (no stamp; it went out before the lender term sheet was merged):
*Best guess: it is based on Main version 2 (IC version), 99% of its cells match*, stated as a guess.

**9. What changed since IC (30 s).** On the model's page click **What changed since IC version**: every change
since the committee saw it, the change requests merged in between, and the outputs then versus now. Lock the
current Main as a new named version from *Version history*.

## What works

**Key outputs and impact** (`src/engine/xlsx/outputs.ts`): a list of key output cells per workbook (seeded,
editable from the file page). Each output follows its cell through inserted and deleted rows. Every draft,
change request, conflict-resolution screen (live, for the chosen decisions), "what changed since" page and
evidence pack shows *label, before, after, change*, in basis points for percentages, x for multiples, and
amount plus % for currency. On a change request the comparison is **Main now → after merging** whenever the
merge is decided; with undecided conflicts it says so and shows the draft's own effect.
**Sign-off by impact**: a workspace rule ("a move of more than N bps in a percentage key output needs
approval from <person>"), set on the *Rules* tab, explained in the merge box, listed in the reviewers, enforced
by the server on the final merged numbers.

**A merge that proves itself** (`src/engine/xlsx/selfcheck.ts`, `src/engine/docx/selfcheck.ts`): after the
merged file is written, it is parsed back from its bytes and re-diffed independently against each side
(03a §3.7): every change the draft made must be present, every difference from Main must be one of the
draft's changes, and the same the other way round, except recorded conflict decisions. Residue blocks the merge
(Main is not changed), is recorded in the timeline and the merge record, and is shown with the exact cells.
Success records **Merge verified** with the counts. Fast-forward merges (Main had not moved) make the reviewed
draft bytes Main byte for byte and record that.

**Lossless writer** (`src/engine/xlsx/patch.ts`), tiered:
1. *Cells only*: Main's original package is patched; every untouched zip entry is copied byte for byte; only the
   changed `<c>` elements are rewritten (new strings inline, shared-formula groups expanded when touched,
   cached values recalculated); `calcChain.xml` is dropped with its content-type and relationship; Excel is
   asked to recalculate on open.
2. *Rows inserted or deleted* (on sheets without tables, comments, x14 extensions, pivots or form controls):
   that sheet's `<sheetData>` is regenerated keeping each cell's style index, and merged cells, conditional
   formats, data validations (and their formulas), hyperlinks, autofilter, drawing anchors, chart series
   (`<c:f>`) and defined names pointing at it are shifted like Excel would. So the seeded model keeps its chart
   and conditional format through the seeded row insertion and deletion.
3. *Anything else* (sheets added/removed/renamed, columns inserted or deleted, unsupported features): falls back
   to the ExcelJS rebuild, and the change request shows a plain notice before merging that charts, pivot
   tables, images, macros and comments may not survive. The same tiers apply to in-browser edits.

**Evidence pack** (`src/server/evidence.ts`, page `/cr/:id/evidence`): one click on any change request, open or
merged; printable (print stylesheet) and downloadable as JSON (`countersign.evidence/1`). Approvals record the
SHA-256 of the exact draft version approved; an approval on an earlier version shows as out of date, dismissed
approvals keep their reason and time.

**Compare two files** (`/compare`, reachable from the home page): two drop zones (or drop both files at once),
automatic comparison, the same summary and visual diff for workbooks and documents; files are compared in
memory and never stored. Sample pairs are one click away.

**Locked versions and what changed since**: name and lock any Main version from *Version history* (permanent
name, listed at the top of the file page); one click compares it with current Main using the normal diff view
and key-output panel, and lists the change requests merged in between.

**Placing a stray copy** (`src/engine/stamp.ts`): every file handed out (downloads of Main, drafts and merged
results, and the demo "sample edited copy") carries its origin in standard custom document properties
(`docProps/custom.xml`: version id, file, label, SHA-256 of the stored version, downloaded at/by). *Upload a
returned copy* on the file page reads the stamp and says where it came from, or, without a stamp, picks the
closest version by content and says it is a guess. One click opens it as a draft starting from exactly that
version (or adds it to the draft it came from, if that draft is still open), so the merge is three-way against
what was actually sent. `?raw=1` on a download gives the exact stored bytes (to check a hash).

**Stretch: these changes interact** (`src/engine/xlsx/deps.ts`): when one side's changed cells feed, through
formulas, cells the other side changed, or both sides' changes feed the same key output, the merge box and the
resolution screen show a non-blocking notice naming the cells and outputs (03a W1/W2).

**Stretch: redline .docx** (`src/engine/docx/redline.ts`): *Redline (.docx)* on a document change request
downloads the change as real Word revisions (`w:ins` / `w:del` with author and date, paragraph marks for
whole-paragraph inserts and deletes, unique ids). Tested: accept-all gives the draft, reject-all gives the
starting point. Documents that already contain tracked changes are read as if all changes were accepted.

**From round 1**: semantic spreadsheet diff (row/column alignment, shifted references not counted, inputs vs
formulas vs recalculated vs formatting), three-way merge with conflicts (same cell; row/column/sheet deleted vs
edited; sheet rename/add clashes; dangling references), document redline and paragraph-level three-way merge,
drafts, uploads, in-browser editor, change requests with reviewers, threaded resolvable comments on cells and
paragraphs, approve / request changes, authors cannot approve their own request, configurable approvals,
dismiss-on-new-version, checks (new formula errors, formulas typed over, balance checks, placeholders, section
references) with an optional "checks must pass" rule, timeline and activity, version history linked to change
requests, "last changed by".

## Verification done

- `npm run typecheck`: clean.
- `npm test`: **37 unit tests**, including:
  - item 1: outputs follow their cell through row insertion; bps, multiple and currency deltas; no relative %
    across a sign change; the impact rule blocks a merge until the named approver signs off;
  - item 2: a workbook with a **chart, two defined names, conditional formatting, data validation and a merged
    range** goes through a cell-only three-way merge and **every untouched package part is byte-identical**
    (only the one changed sheet is rewritten), with the right merged formulas and values; a row-inserting merge
    is patched in place and shifts the merged range, conditional format, chart series and defined name; a
    sheet-adding merge falls back to the rebuild with the warning; the self-check passes on good merges and
    catches a lost change and an invented one;
  - item 5: locking (permanent name), what changed since (with the requests merged in between and the output
    impact following a moved cell);
  - item 6: a stamp round-trips and changes only the custom-properties parts; a stamped copy returned after Main
    moved is placed exactly and becomes a conflict-free draft from what was sent; an unstamped copy is matched by
    content and reported as a guess;
  - stretch 8: redline accept-all equals the draft, reject-all equals the starting point;
  - everything from round 1 (diff, merge, conflicts, write, edits, documents).
- `npm run e2e`: **47 assertions, all passing**; drives Chrome through every item (see
  `docs/screenshots/e2e-results.txt` for the list): the clean path with the outputs panel and the partner's sign-off; the structural merge of #3 with the
  rule refusing the merge server-side, the interaction notice, the patched file keeping its chart and
  conditional format, and the self-check counts; the conflict path of #4 with live outputs and the evidence pack
  (SHA-256 of the merged Main equals the downloaded bytes; the partner's approval is bound to the hash of the
  final draft; decisions and who took them; self-check; impact); documents including the redline export; the
  returned stamped lease and the unstamped lender copy; adding a key output, the rules page, what changed since
  IC, locking a version; compare two files; the in-browser editor (patched, chart intact) and a failing check.

  | Screens | Files in `docs/screenshots/` |
  |---|---|
  | Home (with Compare), workspace, change requests | `01`–`03` |
  | Main with the locked IC version and "last changed by"; draft with outputs | `04`, `05` |
  | Change request: outputs, checks; diff, comment, formula, recalculated | `06`–`10` |
  | Approved and ready; merged and verified; version history | `11`–`13` |
  | Impact rule needing the partner (+ interaction notice) | `14` |
  | Conflicts: request page, decided with live outputs, merged and verified | `15`–`17` |
  | Evidence pack | `18` |
  | Document redline, side by side, conflicts, merged | `19`–`22` |
  | Returned stamped copy recognised; its change request; unstamped best guess | `23`–`25` |
  | Key outputs; rules with the impact rule; what changed since IC | `26`–`28` |
  | Compare two files; in-browser editor; failing check | `29`–`31` |

## Architecture

```
src/
  engine/                 framework-independent; no HTTP, no database
    common/align.ts       LCS + similarity alignment shared by rows, columns and paragraphs
    xlsx/                 parse, formula scanner/rewriter, diff, merge, recalc,
                          patch.ts (lossless writer), write.ts (tiers + ExcelJS fallback),
                          selfcheck.ts, outputs.ts (key outputs), deps.ts (dependency cones)
    docx/                 parse, diff, merge, write, selfcheck, redline (tracked changes)
    checks/               check definitions (pure functions of models and diff)
    stamp.ts              version stamps in docProps/custom.xml
    index.ts              FileEngine interface: parse / diff / merge / write / selfCheck / checks / mapAnchor
  server/
    storage/              StorageAdapter, LocalBlobStorage (sha-256 addressed), SpacefsStorage (STUB)
    checks/               CheckRunner, InProcessCheckRunner, BoatDevCheckRunner (STUB)
    db.ts                 SQLite (node:sqlite): users, workspaces (+ impact rule), files, drafts, versions
                          (+ lock, writer), change_requests, reviewers, reviews (+ approved SHA-256),
                          comments, events, check_runs, key_outputs, merges (decisions, self-check, impact)
    workflow.ts           the rules: drafts, versions, reviews, impact rule, merge + self-check, locks, stamps
    evidence.ts           evidence pack
    api.ts                REST API; index.ts serves API + built web app on :4300
  web/                    React + Vite: workspace, file, draft, change request, merge, editor, compare,
                          since, evidence pages
  shared/glossary.ts      every user-facing term (Main, Draft, Version, Change request, ...)
scripts/seed.ts           builds the model (with chart) and lease in code and replays a realistic history
scripts/lib/xlsx-chart.ts writes a native chart into a package (ExcelJS cannot)
scripts/e2e.ts            browser end-to-end run with screenshots
```

A merge now runs: rules (approvals, checks, impact rule on the final numbers) → three-way merge with recorded
decisions → tiered write onto Main's package → parse the written bytes → self-check against both sides →
only then a new Main version, a merge record (decisions, self-check, writer, notices, output impact,
interactions), "Merge verified" in the timeline, and key outputs re-anchored to the new version.

## Decisions made (no questions were asked)

- **A fifth person**, Sarah Whitfield (Managing Partner), so that the impact rule routes to someone other than
  the everyday approver, which is the point of the rule. The rule applies to outputs formatted as percentages
  (IRR, cash-on-cash); for amounts and multiples the change is shown but does not trigger it.
- **Impact on a change request** compares Main now with the merged result (what merging would do to Main); with
  undecided conflicts it shows the draft against its starting point and says so; the rule then takes the larger
  of the draft's move and the move after merging with Main's values kept, and is re-checked on the final merge.
- **Structural writer tier** (rows inserted or deleted) goes beyond the brief, which allowed the ExcelJS rebuild
  for all structural merges: without it, the seeded history (a row inserted and a row deleted) would already
  have lost the model's chart, and the brief asked for the demo file itself to exercise the lossless path.
  Column insertions and sheet changes still use the rebuild, with the warning.
- **Stamps are applied when a file leaves the app**, not stored: the stored bytes (and their SHA-256 in the
  evidence pack) stay exactly what was uploaded or merged. A stamp is trusted only if its SHA-256 matches the
  version it names; otherwise the copy is matched by content.
- **Locking reuses the release mark**: a locked version's name cannot be changed; versions are immutable anyway.
- **Redlines are generated from the draft's package**; formatting inside a changed paragraph collapses to its
  first run's formatting (unchanged paragraphs keep their XML).
- Round 1 decisions stand: TypeScript, Express 5 + React 19 / Vite, `node:sqlite` (no compiler on this machine),
  ExcelJS/JSZip/xmldom/jsdiff/SSF, **HyperFormula under GPLv3** for recalculation (a commercial product needs a
  licence or another engine; only `recalc.ts` depends on it), drafts per file, conflicts decided at merge time,
  both sides' row insertions kept, paragraph-level document merge, `x-user-id` instead of authentication, and
  no git repository because git is not available on this machine.

## Known limitations

- **Nothing has been opened in real Excel, Word or LibreOffice** (none is installed here). The patched and
  rebuilt packages follow the OOXML rules in `research/03a` (cell order, calcChain removal, inline strings,
  shared-formula expansion), and re-open in ExcelJS and in this app, but Excel's own "repair" behaviour is
  untested. The seed files are generated by ExcelJS, not saved by Excel.
- Patch writer: refuses (falls back to the rebuild) for column insertions/deletions, sheet add/remove/rename,
  array formulas being edited, and restructured sheets with tables, comments, x14 extensions, sparklines, form
  controls or pivot sources. Style indexes from the draft are used only when both packages' `styles.xml` are
  identical; otherwise the cell keeps Main's formatting and a notice says so. Conditional formats or validations
  on *other* sheets that point at a restructured sheet are not rewritten.
- Recalculated values come from HyperFormula, not Excel; numbers can differ from Excel for unsupported or
  differently-implemented functions (unsupported ones keep Excel's cached value). Files ask Excel to
  recalculate on open.
- Key outputs: the impact rule only considers percentage outputs; outputs are single cells.
- Self-check: compares cell content (values and formulas), sheet and row presence; it does not check formatting,
  charts or other parts (those are protected by the patch writer copying them byte for byte).
- Interaction warnings use formula references within the workbook (no INDIRECT/OFFSET resolution, ranges
  capped at 20,000 cells per formula).
- Stamps live in custom document properties; a copy that went through a tool that strips properties ("Inspect
  Document", some converters) is placed by content instead.
- Compare page: up to 100 MB per file, in memory.
- From round 1: diff/merge ignore defined names, validation and conditional-format *changes*; formula equality
  is textual after canonicalisation; documents: headers/footers, footnotes, comments, images and hyperlinks taken
  from the draft are not remapped, tables compared as whole blocks, moves shown as delete + insert; the
  in-browser document editor edits wording only; comments on single cells or paragraphs; checks run in-process;
  no real permissions.

## What changes for production

- **Storage → spacefs.com.** Swap `LocalBlobStorage` for `SpacefsStorage` (`src/server/services.ts`; already
  content-addressed). Every draft and approved version stored once and streamed; stamps make files on a spacefs
  mount or in email traceable back to their version. Notes in `src/server/storage/SpacefsStorage.ts`.
- **Checks and recalculation → boat.dev VMs.** Swap `InProcessCheckRunner` for `BoatDevCheckRunner`: each job
  runs in a throw-away Linux VM that fetches files by hash. Recalculate there with an open engine (IronCalc,
  calibrated per workbook against Excel's cached values) and a second opinion from LibreOffice, so the output
  panel and the impact rule can say which numbers are verified. Notes in `src/server/checks/BoatDevCheckRunner.ts`.
- **Office add-ins.** Excel/Word task panes: save as a new draft version, see comments and the outputs panel next
  to the cells, resolve conflicts in Excel, and read the key outputs back from Excel after a merge so the
  authoritative values are recorded against the merge (closing the loop on recalculation).
- **Writer**: extend the patch tiers to column insertions, tables, comments and pivots, and to restyling from the
  draft by appending the draft's `xf` records; optionally replay structural merges through Office.js so Excel
  itself rewrites every reference.
- **Evidence**: sign the evidence pack and the approvals (a signature over the hashes), export to PDF server-side,
  retention and legal hold.
- **Merge**: word-level auto-merge inside paragraphs ("auto-merged, please read"), move detection,
  workspace-wide drafts across files, owners per sheet or clause routed like the impact rule.
- **Platform**: SSO, workspace membership and roles, notifications, Postgres, a job queue, audit export.
