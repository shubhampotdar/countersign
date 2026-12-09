# Changelog

What changed in each release, for people who run or use Countersign. The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## Unreleased

Work towards 1.0, the first release meant to be installed and relied on. The plan is in [PLAN.md](PLAN.md).

### Changed

- The application moved from `poc/` to the repository root: `src/`, `tests/`, `scripts/`, `examples/`, `deploy/` and `docs/`. Type checking and tests can run per area, and lint enforces what each area may import.
- Seeding the sample data gives the same bytes on every run and no longer rewrites the sample files.
- The licence is GPL-3.0-only, the licence of HyperFormula, which the recalculation step depends on.

## 0.1.0 (9 December 2026)

The proof of concept: the whole workflow on sample data, with no sign-in.

- Drafts, change requests, review, approval and merge for Excel workbooks and Word documents.
- A workbook diff that understands cells, formulas, inserted and deleted rows and columns, and sheets, and traces a changed input to the outputs it moves.
- A document diff by paragraph and word, with tables, formatting and moved text.
- Three-way merge with conflicts resolved in the browser, and a merged file written by patching the original so everything untouched stays byte for byte the same.
- Checks before merge. Workbooks: no new formula errors, no formula replaced by a typed number, balance checks still zero. Documents: no unfilled placeholders, no reference to a section that does not exist.
- An evidence pack for every merge, and a stamp inside each downloaded file saying which version it is.
