# Changelog

What changed in each release, for people who run or use Countersign. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## Unreleased

Work towards 1.0, the first release meant to be installed and relied on. The plan is in [PLAN.md](PLAN.md).

### Added

- Sign-in. A new install asks for its first administrator, and after that people sign in with an email address and a password. Passwords can be changed and reset, people join by invitation, and a session that ends mid-work asks for the password again over the page without losing what was typed.
- Roles in each workspace: owners, editors, reviewers and viewers. Viewers read. Reviewers also comment and review. Editors also draft, open change requests and merge. Owners also manage members, rules and settings, and a workspace can keep merging to its owners. Every request is checked against the role, and a workspace you are not in answers as if it did not exist.
- Anyone signed in can create a workspace and becomes its owner. An administrator can keep that to administrators.
- An audit log of who did what and when: sign-ins and failed sign-ins, accounts, roles, passwords, tokens, invitations, members, settings, merges, locked versions, and what an operator did from the command line. Entries cannot be changed or deleted. An administrator can filter the log and export it as CSV.
- Administration, in the app and the API: accounts, the audit log, instance settings and every workspace, including taking ownership of a workspace, which the audit log records.
- Settings pages. Yours: profile, password, sessions and API tokens. A workspace's: members, invitations and rules. A control your role cannot use is hidden, or disabled with the reason.
- API tokens for scripts, with read or write scope. A token cannot change who has access or what the rules are.
- Limits on failed sign-ins and other attempts, and a check that refuses writes sent from another site. What the server defends against, and what it leaves to whoever runs it, is in [docs/security.md](docs/security.md).
- A demo mode that serves the sample data without sign-in, started with `npm run demo`. A database is a demo or a real one for life, so the demo can never serve real data. `npm start` now runs a real instance.
- Operator commands: `countersign serve`, `migrate`, and `user list`, `create`, `reset-password` and `set-role`.
- Limits on what an uploaded file may contain: parts, unpacked size, XML elements and nesting, sheets, rows, columns, cells, merged ranges, text and paragraphs. One reader checks the file and hands the parsers only what it verified, and a file over a limit is refused with a message naming the limit. The limits and what each costs are in [docs/limitations.md](docs/limitations.md).
- Work budgets for what file limits cannot bound. A comparison or a trace that would take too long is cut short and says so in a notice, and a workbook whose formulas reach too many cells is accepted but not recalculated. A check that needs recalculated values then reports "not run", and where checks are required that blocks the merge like a failure.
- A formula the engine cannot recalculate, and that a change may feed, is marked "not recalculated" instead of showing a number that may be out of date: `INDIRECT`, `OFFSET`, references across a range of sheets, references into tables, newer functions and array formulas. Checks that need its value report "not run".
- A check, "Nothing is lost in writing", that fails when writing a merge would drop parts of the workbook such as pivot tables, charts or drawings, and names them.
- A warning wherever a document holds text the comparison does not cover, such as text boxes.
- More of a file is compared and merged. Workbooks: defined names, cell notes, data validation, conditional formats, and the order and visibility of sheets. Documents: headers, footers, footnotes and endnotes. Each kind has its own list in the diff, and two people changing the same item is a conflict to resolve.
- A notice when a Word document arrives with tracked changes, saying how many and by whom, and that they are compared as if accepted.
- Webhooks for a workspace, signed with HMAC-SHA256, with a delivery log, retries and redelivery.
- Checks reported by an outside system through the API, shown beside the built-in ones, with checks a workspace can require before merge.
- A notifications page with an unread count, email for them where the instance can send mail, and @mentions in comments.
- Default reviewers for a file, and a search across change requests.
- An OpenAPI 3.1 description of the API, written from the same contract the server and the web app use: `docs/api/openapi.json`, and `GET /api/openapi.json`.
- A first-run page, an About page, a list of keyboard shortcuts (press `?`), a layout for tablets, and a print layout for the evidence pack.
- The evidence page says whether the pack is signed by this instance's key, and the returned-copy page says whether the file's stamp was verified.
- Commands that work on files alone, with no server: `countersign diff`, `merge`, `stamp` and `verify-evidence`. They are in [docs/cli.md](docs/cli.md).
- Git can use those commands as its diff and merge drivers for `.xlsx` and `.docx` files. The setup is in [docs/git.md](docs/git.md).
- `countersign backup` and `countersign restore`. A backup can be taken while the server runs, and a restore checks the database and every stored file before it copies anything.
- `npm run build` makes one bundle that holds the server and the command line, and there is a `Dockerfile` and a `docker-compose.yml`. Running an instance yourself is in [docs/self-hosting.md](docs/self-hosting.md).
- A worked example of the API, from a new workspace to a merge, in [docs/api.md](docs/api.md).
- A workspace can name the accounts whose reports count for a required check. With none named, a report from someone who wrote the change does not satisfy it.
- Limits on comments (60 in ten minutes for one person) and on notification email (20 an hour to one address).
- A check of every file the engine writes, for the faults that make Excel or Word offer to repair a file. A fault becomes a notice on the version.
- A refused merge is written to the audit log, with the reason.
- The evidence pack says, for each approval, whether it counted at the merge, and why not when it did not.
- A notice on a file that arrives asking to be recalculated on opening: the values stored in it may be out of date.
- Comments in a Word document are merged comment by comment.
- A limit on reviews (30 in ten minutes for one person).
- An `Idempotency-Key` header on every request that stores a version or merges. A request asked again with the same key gets the first answer, so a save or a merge that timed out can be retried without being done twice. The web app sends one for each attempt and says "Still saving" until it knows.
- A Word table with the same rows and columns on all three sides is merged cell by cell. Styles are merged style by style and lists list by list.
- A date typed into a cell with no date format gets one.
- The time and memory bar fails a case within 10% of the memory cap, so a thin margin fails instead of passing by luck.
- `GET /api/idempotency/{key}` says what became of a request sent with that key: done, with its answer; still running; or not made. After a lost answer the web app asks this instead of sending the request again.
- A merge is sized before any work. Past 300,000 cells in the largest of its three workbooks (a formula counts twice, every 200 characters of text as one cell) it is refused with what to do instead, where before it could run out of memory. The request and its comparison can still be read. The size is a limit like the others (`COUNTERSIGN_LIMIT_MERGE_CELLS`).
- A time (`9:30`, `9:30 pm`) and a date with a time (`2024-03-04 09:30`) typed into a cell are stored as Excel stores them, and the cell gets a time format if it has none.
- A table of formulas against every operation that can change a value, by edit and by merge from the draft, from Main and from both: the value written equals one the test computes for itself, or the cell is marked "not recalculated" along with everything that reads it.
- A change request page says who was asked to review, apart from who reviewed.
- Tests against 35 files saved by Excel and Word themselves, from Office 2007 to Excel Online, with a pivot table, charts, pictures, comments and tracked changes. What they cover and what they do not is in [docs/limitations.md](docs/limitations.md).
- `npm run bench:bar` measures the costliest accepted file for every engine operation, each in a fresh process, and fails when one takes more than 30 seconds or 1.5 GB.
- The stamp inside a downloaded copy is signed with a key the instance keeps, so a returned copy says whether its stamp is genuine.
- The server listens on this machine only (127.0.0.1) unless `COUNTERSIGN_HOST` says otherwise.
- Settings from `COUNTERSIGN_` environment variables, documented in [docs/configuration.md](docs/configuration.md). A bad value stops the server with a message naming the variable.
- Health endpoints, `/healthz` and `/readyz`, and a shutdown that lets requests in flight finish.
- Security headers, a check of the Host header, and limits on how often one person can upload, compare or create a workspace.
- A setting for every file limit, `COUNTERSIGN_LIMIT_<NAME>`.
- A request id on every response and in every error, and one JSON log line per request.
- Database migrations. A database from 0.1.0 is upgraded in place.
- Keyboard movement in the sheet grid: arrow keys, Home and End, Page Up and Down.

### Changed

- The sheet grid draws only the rows in view, so large sheets scroll smoothly, and pages load their code on demand.
- Reading, comparing and merging files runs in worker threads with a fixed memory budget each, so one large file no longer holds up everyone else. How much memory an instance needs is in [docs/configuration.md](docs/configuration.md#memory).
- A merge or an edit recalculates only the formulas its changes feed. Every other formula keeps the value Excel saved.
- Uploads are written to disk as they arrive instead of being held in memory, and stored files nothing refers to are removed after a day.
- Long lists come a page at a time.
- A review names the version the reviewer saw, and approving anything but the newest version is refused. Saving a draft names the version it started from, so two saves cannot overwrite each other.
- The token for turning a returned copy into a draft is random, single use and tied to the person and the file. It was the file's hash.
- One person can run only a few engine tasks at a time, so nobody can hold up the queue for everyone.
- Inserting or deleting rows on a sheet that has Excel tables, notes, pivot tables, sparklines or form controls now keeps them and moves them with their rows. Before, the workbook was rebuilt and they were lost. Inserting or deleting columns on such a sheet still rebuilds it; see [limitations](docs/limitations.md).
- A page names only the people it refers to. Before, every page carried the name of everyone on the instance.
- An approval counts only from someone who did not write the change. Whoever opened the request, and everyone who added a version to its draft, wrote it; their reviews are recorded and marked as not counting, with the reason. The merge box says how many approvals are still needed "from someone who did not write this change".
- An approval names the version it was given for and counts only while that version is the newest one it covers. It stops counting when anyone but the request's author adds a version, whatever the workspace's setting, and closing and reopening a request does not bring it back.
- Only a draft's author, or an owner of its workspace, can add a version to it.
- Webhooks have limits. A delivery has ten seconds; people take turns, so one slow receiver cannot hold up everyone else's deliveries; a webhook whose receiver times out is held back for longer each time, and is turned off after 20 failures in a row. A webhook that is off sends nothing. Each delivery carries a timestamp that the signature covers. Only public addresses are accepted.
- An edit the engine cannot carry correctly is refused with the reason: cutting through an array formula, a spilled range or a what-if data table, and typing over the header of an Excel table. In a merge the same thing is a conflict to resolve.
- Parts of a file the engine does not model, such as the definition of an Excel table, are merged three ways. A change the merge could not carry is named, and "Nothing is lost in writing" fails.
- A formula that only moved, because rows were inserted or deleted above it, keeps the value Excel saved.
- The engine's arithmetic follows Excel's 15 significant digits in `ROUND` and in comparisons. The inputs where it still differs from Excel are listed in [limitations](docs/limitations.md).
- The engine writes a recalculated value only where it reproduced the value Excel stored for that cell before the change. Where it cannot, the cell keeps Excel's value and is marked "not recalculated", with everything it feeds. Only a short list remains of functions the engine gets wrong on some inputs.
- A "not recalculated" mark stays with a copy that is downloaded and uploaded again. It goes when the file shows it was recalculated since, or when the cell's formula or value changed.
- A merge or an edit whose written file Excel or Word would have to repair is refused: nothing is written, and the message names the problems and says what to do instead. The merge box shows this before anyone clicks Merge, and the file commands and the Git drivers write nothing and exit with an error.
- More of a draft survives a merge: row heights, hidden and grouped rows, link targets, calculation settings and cell styles in a workbook; styles, settings, numbering, theme, fonts, properties and custom XML in a document. What cannot be carried is named.
- Inserting or deleting a column, or renaming a sheet, in a workbook with an Excel table that a formula names cannot be merged yet. It is refused with the way through: make the change in Excel on top of Main as it is now. See [limitations](docs/limitations.md).
- An approval counts only while its author may still review in the workspace.
- A draft has at most one open change request. Reopening a request is refused while another is open on its draft, or once the draft has merged.
- A control you may not use shows the server's own reason, and the editor does not open for someone whose save would be refused.
- On the largest files the change request page answers at once and says the merged file is still being checked; Merge waits for that check.
- Two typed numbers are the same only if they are the same number. A tolerance is used only to decide whether a formula's value moved, and there it is Excel's 15 significant digits.
- A typed date is never guessed. A date that reads two ways, such as 3/4/2024, is refused with the form to type instead (2024-03-04), and a date that does not exist stays text.
- A merge names the versions of Main and of the draft it was previewed on, and is refused if either has moved since. The page then compares again, keeps the decisions that still apply and says which to decide again. Changing a workspace's rules, a request's reviewers or a webhook is refused the same way when it was changed by someone else in the meantime.
- A "not recalculated" mark follows the file: a stored file inherits the marks of every version it can be shown to come from, the one named by the stamp inside it included, whichever draft, file or workspace it is uploaded to.
- A formula is marked "not recalculated" only when a change reaches something it reads. Formulas over tables, lookups and array formulas are no longer marked by every edit.
- A merge that changes how a workbook calculates (precision as displayed, iteration) or hides rows that a total skips marks the formulas it can affect and asks Excel to recalculate. A different date system is not carried onto Main's dates, and is named.
- The default limits are lower, so that the largest accepted file stays clear of a worker's memory: 80 MB unpacked (was 128) and 24,000,000 characters of text (was 32,000,000). Both can be raised in the [configuration](docs/configuration.md).
- The audit entry for a refused merge carries the reason and the kinds of blocker as codes, and never words or figures from the file.
- Unsaved edits, a review note, a comment and a request's title and description are kept through a refusal, a timeout and a reload. A comment stays with the cell it was typed about.
- What a formula reads is answered in one place, for every part of the engine. The answer is the whole set of cells or "cannot tell", and a formula whose reads cannot be told is treated as reading everything, as `INDIRECT` is. Names in any script are followed.
- Typed input is read one way or not at all. A number or a date in a form that reads two ways (`1,50`, `1/2`, `3/4/24`, `5 Jan`) is refused with the forms to type; a leading apostrophe keeps anything as text; text is kept exactly as typed, spaces included. The web app shows the refusal beside the cell and keeps what was typed.
- A change, its audit entry and, for a request with an `Idempotency-Key`, its stored answer are one write. Work that follows a write (checks, moving key outputs) can no longer change the answer, and a client that goes away does not stop a write that has started.
- Everything the web app keeps in the browser (unsaved edits, typed text, a save not yet answered) belongs to the person who typed it and is cleared when they sign out.
- A refusal of a page's main action (merge, save, upload, close, reopen, review, comment) stays beside the action and holds it until something changes. It is no longer a message that disappears.
- A Word merge where both sides add a list renumbers the draft's list. A style or a list that the other side still uses is kept when one side deletes it.
- A table that either side grew or moved is carried through a merge, row and column by row and column.
- Text that looks like a date inside a formula (`="3/4/2024"+1`) is not guessed: the formula is marked.
- `SUMPRODUCT` and array arithmetic are computed where they were marked before.
- A refusal for size says what to do about it.
- The notice that a file asks to be recalculated when opened is shown on the draft and on a request's changes, not only on the version.
- A copy placed on a draft, and the message typed for it, are kept through a reload for as long as the server holds the copy.
- Every error from the API has one shape: `error`, `code`, `requestId`, and `fields` for a validation failure.
- Every field in the API is camelCase. A request with a field the server does not know is refused with a message naming the field, and so is a number, text or list past its limit.
- A file the engine refuses is answered with 413 (too large) or 400 (not a file it can read) and a plain reason.
- A workbook whose rows or cells leave out their references is refused rather than guessed at.
- The application moved from `poc/` to the repository root: `src/`, `tests/`, `scripts/`, `examples/`, `deploy/` and `docs/`. Type checking and tests can run per area, and lint enforces what each area may import.
- Seeding the sample data gives the same bytes on every run and no longer rewrites the sample files. `npm run examples` writes them again, and a test fails when they no longer match what the seed writes.
- Every request the web app makes has a time limit. When a save runs out of time, the page says it may or may not have gone through instead of waiting for ever.
- A page that fails to reload keeps what it was showing, with the error above it.
- The browser tab's title names the page you are on.
- The licence is GPL-3.0-only, the licence of HyperFormula, which the recalculation step depends on.

### Fixed

- The evidence page's breadcrumb linked to the first workspace whatever workspace the file was in.
- Selecting a cell that was already in view scrolled the grid to centre it.
- Merging or editing a workbook replaced the saved values of formulas it had not touched with recalculated ones, which could differ from Excel's: `TEXT` with month names, references into tables, `XLOOKUP`.
- Two merges into the same file at the same moment could both succeed.
- When both sides rewrote the same paragraph or the same rows, the merge kept both versions and reported no conflict.
- Text in a table inside a table, or in a content control inside a table cell, was not compared or merged.
- Formulas fed through defined names kept their old values after a change.
- Editing a workbook that uses the 1904 date system moved every date by four years.
- Deleting rows could write a workbook that could not be read back.
- An approval could count for a version the reviewer had not seen, and an edit saved while its request was being merged could reach Main unapproved.
- Deleting the last row of a sheet left defined names pointing at the deleted row.
- A workbook with an embedded object could be refused as unreadable.
- In a Word merge, pictures and links in paragraphs taken from the draft pointed at nothing.
- A formula marked "not recalculated" lost the mark once its version was stored, so checks ran on a value that might be out of date.
- A version could be added to someone else's draft by placing a copy into it.
- Search, the version list and "since you reviewed" showed "Someone no longer here" for people who were still members, and a mention offered people outside the workspace.
- When Main emptied a sheet and the draft added a row to it, the merge dropped the row without saying so.
- Array formulas became ordinary formulas when rows were inserted or deleted.
- A formula that came to refer to a deleted row kept its old value instead of showing `#REF!`.
- After rows were inserted or deleted, several kinds of reference stayed on the old rows: protected ranges, page breaks, sort ranges, links to a place in the workbook, and a colour scale's threshold cell.
- A conditional format or a validation rule whose range one side changed and whose rule the other side changed was written twice.
- A deleted paragraph mark in a Word document with tracked changes was read as a paragraph break.
- Resolving a Word conflict by keeping a paragraph could write it in the wrong place.
- A workbook with circular references had `#CYCLE!`, which is not an Excel value, written into its cells.
- After rows were inserted or deleted, formulas on other sheets that read through `INDIRECT`, a range of sheets or a name whose range grew kept their old values, unmarked.
- A table's calculated-column and totals-row formulas did not move when rows were inserted or deleted.
- A failed write from the command line could leave a half-written file.
- Uploading again after an upload was refused could put the old copy on top of someone else's newer version.
- An editor looking at someone else's draft was told their role did not allow changes; the real reason is that the draft is not theirs.
- A returned copy with a stamp that could not be verified was shown as recognised.
- Two change requests could be open on one draft, and both could merge.
- A webhook delivery that was in flight when its webhook was turned off was sent once the webhook was turned on again.
- A clock set back could stretch a rate limit or a webhook's hold-back far past its length.
- Keyboard focus was lost after posting a comment, approving, pausing a webhook and a failed sign-in.
- The page offered Review on your own change request, and the click was refused.
- A small change to a large number was treated as no change: 12,345,678.90 to 12,345,678.91 was not written by an edit, not shown in a diff and dropped by a merge.
- A date typed day first was written as another date ("31/12/2024" became 12 July 2026).
- Inserting a row rewrote a table column whose name looks like a cell (`Sales[FY24]` became `Sales[FY25]`).
- A copy of a version with formulas marked "not recalculated" lost the marks when it was uploaded into a new draft, placed on another version or added as a new file.
- A merge went through on decisions made against a Main that had since changed.
- A save that timed out threw away the editor's unsaved edits.
- Text built from a number carried too many digits (`"Total: "&A1` gave "Total: 0.30000000000000004").
- A number typed with more than 15 significant digits is cut to 15, as Excel does, and a notice says so.
- The change request page stopped asking whether the merged file had been checked, so Merge could stay held.
- A worker that died while checking a merged file gave the page an error. It now says the file could not be checked and to ask again.
- The printed evidence pack cut off the version and hash columns of its reviews table.
- `countersign merge --out` wrote over a read-only file and changed the mode of the file it replaced.
- A viewer was told that only a draft's owners can change it. The reason given is now the viewer's role.
- A webhook delivery cut off by turning the webhook off was logged as not sent when the receiver had it.
- A merge that was written while its answer was lost was reported as refused, left no `merged` entry in the audit log and could be sent again.
- A request key claimed by a server that then stopped stayed locked for 24 hours. It is released when the server starts.
- After a lost answer to a save, the editor said someone else had saved and could save the same edits twice.
- Text typed by one person could be shown to the next person to sign in on the same browser.
- Saving a workspace's rules could undo a change another owner had made in the meantime. The form now applies your changes item by item on top of theirs and shows what changed underneath.
- A formula the engine could not read was never marked "not recalculated", whatever changed.
- A formula using a name with letters outside ASCII was not followed to what the name reads.
- An edit to a row dropped the workbook's 1904 date system and "precision as displayed" from the calculation, and a merge that rebuilt the workbook wrote the file without "precision as displayed".
- Hiding a row did not mark a `SUBTOTAL` written over a table column, nor the cells that read it.
- A Word merge could leave a paragraph pointing at a style or a list that no longer existed. A style one side removed while its own document still uses it stays defined, and the merge says so.
- Typing below the data on Main while the draft inserted a row raised a conflict nobody had caused, and a last column emptied by a row deletion was read as deleted.
- Deleting a row on one sheet made rows on a sheet that reads it look deleted and inserted.
- `VLOOKUP(…, FALSE)` and every other formula with a bare `TRUE` or `FALSE` was always marked "not recalculated".
- `countersign` crashed on a typed value it refuses. It now says why and exits with 2.
- A webhook saved with nothing changed still counted as changed, so another owner's edit was refused.
- A password reset link was used up before the new password was stored, so a failure wasted it.
- After signing out, signing in as someone else went to the page the first person had been on.
- When a save was refused because someone had saved in the meantime, one message said to make the change again while another offered to put the edits on the newer version, and Save stayed enabled.
- In the document editor, pressing Enter on a paragraph left the keyboard on the paragraph, so typing went nowhere.
- A returned copy carrying another file's stamp was told it had no stamp.
- Merging a Word document could pass its own check with a paragraph written twice.
- A picture or chart anchored on a deleted row ended up on the wrong row.
- The tracked-changes export left out tables that were added or deleted.
- A sheet longer than 40,000 rows failed every merge and edit.
- One cell far from the rest of a sheet could hang a comparison or exhaust memory.
- An upload whose name had accented or non-Latin characters came back garbled.
- A dialog's error appeared behind the dialog, and a dialog could be closed while its action was still running.
- The merge box could say every check had passed while one was still running.
- Times in the future read "just now".
- The server reported success and exited with 0 when its port was taken.

### Removed

- The unused remote storage and remote check-runner stubs.

## 0.1.0 (9 December 2026)

The proof of concept: the whole workflow on sample data, with no sign-in.

- Drafts, change requests, review, approval and merge for Excel workbooks and Word documents.
- A workbook diff that understands cells, formulas, inserted and deleted rows and columns, and sheets, and traces a changed input to the outputs it moves.
- A document diff by paragraph and word, with tables, formatting and moved text.
- Three-way merge with conflicts resolved in the browser, and a merged file written by patching the original so everything untouched stays byte for byte the same.
- Checks before merge. Workbooks: no new formula errors, no formula replaced by a typed number, balance checks still zero. Documents: no unfilled placeholders, no reference to a section that does not exist.
- An evidence pack for every merge, and a stamp inside each downloaded file saying which version it is.
