# Changelog

What changed in each release, for people who run or use Countersign. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## Unreleased

Work towards 1.0, the first release meant to be installed and relied on. The plan is in [PLAN.md](PLAN.md).

### Added

- Limits on what an uploaded file may contain, checked before anything is unpacked: number of parts, unpacked size, compression ratio, sheets, cells and paragraphs. A file over a limit is refused with a message naming the limit.
- Settings from `COUNTERSIGN_` environment variables, documented in [docs/configuration.md](docs/configuration.md). A bad value stops the server with a message naming the variable.
- A request id on every response and in every error, and one JSON log line per request.
- Database migrations. A database from 0.1.0 is upgraded in place.
- Keyboard movement in the sheet grid: arrow keys, Home and End, Page Up and Down.

### Changed

- The sheet grid draws only the rows in view, so large sheets scroll smoothly, and pages load their code on demand.
- Every error from the API has one shape: `error`, `code`, `requestId`, and `fields` for a validation failure.

- The application moved from `poc/` to the repository root: `src/`, `tests/`, `scripts/`, `examples/`, `deploy/` and `docs/`. Type checking and tests can run per area, and lint enforces what each area may import.
- Seeding the sample data gives the same bytes on every run and no longer rewrites the sample files.
- The licence is GPL-3.0-only, the licence of HyperFormula, which the recalculation step depends on.

### Fixed

- The evidence page's breadcrumb linked to the first workspace whatever workspace the file was in.
- Selecting a cell that was already in view scrolled the grid to centre it.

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
