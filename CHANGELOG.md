# Changelog

What changed in each release, for people who run or use Countersign. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## Unreleased

Work towards 1.0, the first release meant to be installed and relied on. The plan is in [PLAN.md](PLAN.md).

### Added

- Sign-in. A new install asks for its first administrator, and after that people sign in with an email address and a password. Passwords can be changed and reset, people join by invitation, and a session that ends mid-work asks for the password again over the page without losing what was typed.
- Roles in each workspace: owners, editors, reviewers and viewers. Viewers read. Reviewers also comment and review. Editors also draft, open change requests and merge. Owners also manage members, rules and settings, and a workspace can keep merging to its owners. Every request is checked against the role, and a workspace you are not in answers as if it did not exist.
- Anyone signed in can create a workspace and becomes its owner. An administrator can keep that to administrators.
- An audit log of who did what and when: sign-ins and failed sign-ins, accounts, roles, passwords, tokens, invitations, members, settings, merges, locked versions, and what an operator did from the command line. Entries cannot be changed or deleted. An administrator can filter the log and export it as CSV.
- An administrator's API for accounts, instance settings and every workspace, including taking ownership of a workspace, which the audit log records.
- API tokens for scripts, with read or write scope. A token cannot change who has access or what the rules are.
- Limits on failed sign-ins and other attempts, and a check that refuses writes sent from another site. What the server defends against, and what it leaves to whoever runs it, is in [docs/security.md](docs/security.md).
- A demo mode that serves the sample data without sign-in, started with `npm run demo`. A database is a demo or a real one for life, so the demo can never serve real data. `npm start` now runs a real instance.
- Operator commands: `countersign serve`, `migrate`, and `user list`, `create`, `reset-password` and `set-role`.
- Limits on what an uploaded file may contain: parts, unpacked size, XML elements and nesting, sheets, rows, columns, cells, merged ranges, text and paragraphs. One reader checks the file and hands the parsers only what it verified, and a file over a limit is refused with a message naming the limit. The limits and what each costs are in [docs/limitations.md](docs/limitations.md).
- The stamp inside a downloaded copy is signed with a key the instance keeps, so a returned copy says whether its stamp is genuine.
- The server listens on this machine only (127.0.0.1) unless `COUNTERSIGN_HOST` says otherwise.
- Settings from `COUNTERSIGN_` environment variables, documented in [docs/configuration.md](docs/configuration.md). A bad value stops the server with a message naming the variable.
- A request id on every response and in every error, and one JSON log line per request.
- Database migrations. A database from 0.1.0 is upgraded in place.
- Keyboard movement in the sheet grid: arrow keys, Home and End, Page Up and Down.

### Changed

- The sheet grid draws only the rows in view, so large sheets scroll smoothly, and pages load their code on demand.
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
