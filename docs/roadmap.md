# Roadmap

What version 1.0 leaves out, why, and what would have to be true before each is built. Nothing here is promised or dated. What the software cannot do today is in [limitations](limitations.md); this page is about what comes next.

Nothing in the code is a placeholder for these. When one is built, it is built whole.

## Signing in

**Single sign-on (OIDC, then SAML).** 1.0 has email and password accounts created by invitation. A team that already has an identity provider should not have to manage a second set of passwords, so this is the first thing after 1.0. OIDC comes first because it covers Google, Microsoft and Okta with one implementation.

**Two-factor sign-in.** Time-based codes and passkeys for password accounts. Single sign-on makes this the identity provider's job for most teams, which is why it comes second.

## Running it

**More than one server process.** 1.0 is one process with worker threads, which is enough for a team and simple to operate. Running several needs the rate limits, the caches and the webhook queue's delivery lock to be shared, and a database that more than one process can write to.

**PostgreSQL and object storage.** 1.0 keeps its database in SQLite and its files on disk, both under one data folder, so a backup is one command. PostgreSQL and S3-compatible storage matter when the server must not hold state. They would arrive together with running several processes, behind the two interfaces that already separate the database's tables and the file store from the rest of the server.

**Trusted timestamps on evidence.** An evidence pack is signed with the instance's own key, which proves it has not been altered since it was written, to anyone who trusts the instance. A timestamp from a third-party authority (RFC 3161) would prove when it was written to someone who does not.

## Workspaces

**Who changed a workspace's rules.** When a workspace's rules change, the banner on the workspace says what changed; the audit log records who changed them and when. Keeping that on the workspace itself (`settingsChangedBy`, `settingsChangedAt`) would let the banner say who, too, without reading the audit log.

## Working in the files

**Office add-ins and desktop sync.** 1.0 works on files that are uploaded and downloaded, with a stamp inside each download so a returned copy finds its place. An add-in would let someone open a draft, see its review comments and send a change for review without leaving Excel or Word. It is the largest piece of work on this page. It is also not a certain win: the research in [why this does not exist yet](research/04-why-this-does-not-exist-yet.md) found that the firms with the strongest need for review are the ones least likely to allow an add-in to be installed.

**Live co-editing.** Countersign is deliberately not a place where two people type in the same cell at once: that is what Microsoft 365 is for. Changes are made in a draft and reviewed. This would only change if drafts moved into an add-in.

## Comparing more

**What still rebuilds.** Rows and columns inserted or deleted, and sheets renamed, reordered, removed or added, are written by patching Main's file, every part of the sheet moving with its lines or taking its new name or place. So are columns inserted or deleted inside an Excel table, which gains the inserting side's own column, and inside the records a pivot table reads, whose cache refreshes when Excel opens the file. When both sides add a column of the same name to one table, the draft's is named as Excel names a second one ("Note2"). These merges are not: a column edit through a pivot table's output (which Excel itself refuses), a column inserted inside a table and calculated from cells by their addresses, a sheet added with drawings, notes or tables of its own, and one removed while a chart or a formula elsewhere still reads it. Such a merge is written by the rebuild writer, which names each thing it cannot carry, and is refused when what is left would be a file Excel repairs, with the advice to make the change in Excel on top of Main. A column calculated from cells by their addresses is the next of them: its formula would move with the other side's columns as Excel moves a calculated column's formula.

**Charts and pivot tables.** 1.0 keeps them when it writes a merged file and does not compare them. Comparing a chart usefully means comparing what it shows (its series, ranges and titles), not its XML.

**Comments and links as items.** A comparison names a reworded comment or a link pointed elsewhere as _also different_, with the paragraph or sheet it is on ([limitations](limitations.md#what-a-comparison-leaves-out)). Listing each as an item of its own (this comment, by this author, said this and now says that; this link went there and now goes here) is the next step, as notes and tables are listed now.

**PowerPoint.** Slides are a third kind of file with their own notion of what changed: a slide moved, a text box edited, a picture replaced. The engine's alignment and three-way merge would carry over; the reader, the writer and the screen would be new.

**Rows and columns moved within a sheet.** A block of rows, or a column, cut from one place and pasted in another is reported as deleted and inserted, and a merge where the other side edited it asks (naming the content found inserted elsewhere). Detecting the move would make such a diff much shorter and would let a merge carry the other side's edits, and its formulas over the moved lines, to their new place.

**Excel's own calculation.** Recalculation uses HyperFormula, which does not implement every Excel function and can differ from Excel in edge cases. Every file Countersign writes is marked so that Excel recalculates it on opening, so the file itself shows Excel's numbers; the diff and the impact panel show HyperFormula's. Closing the gap means an optional check of a merged file against a real copy of Excel.

## Performance

**Calibrate and apply the change inside one calculation instance, so a cell edit does not pay for two builds.** Before an edit or a merge is recalculated, the unchanged workbook is built in HyperFormula and compared with the values Excel stored; that instance is then let go and the changed workbook built again. HyperFormula computes every formula as it builds, so on the costliest workbooks an edit pays 5 to 7 seconds and about 95 MB for the second build ([results](../benchmarks/engine/RESULTS.md)). Building once, comparing, then setting the typed cells in the same instance (which recalculates only what they feed) removes it. A cheaper step first: when no formula the change can reach has a stored value, there is nothing to compare, and nothing extra need be built.

**Larger workbooks.** A workbook may hold 500,000 cells. Reading one twice that size is fast enough; merging is the cost. The self-check of a merged file no longer lines its rows up again (it takes where each row landed from the merge's plan, and compares every cell there), which took it from 9.6 to 1.8 seconds at 500,000 cells in the bar; the merge itself still lines up the rows of base with each side. Measuring a merge of 750,000 cells again against the bar would say whether the limit can rise.

**Timing only in the bar.** Time is measured in the bar (`npm run bench:bar`), alone, where a case's number means something; a unit test that asserts elapsed time can fail when other test files share the machine. Every assertion that took a tenth of its limit or more was moved to a bar case in December 2026. About 40 smaller ones are left, each under 9% of its limit alone, in diff-budgets, docx-scale, formula-budget, far-cells, word-keyed-parts, pattern-readers and the refusal tests. They can move the same way: a bar case for the time, and the test keeps what is decided.
