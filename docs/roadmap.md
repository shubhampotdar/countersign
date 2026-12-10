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

## Working in the files

**Office add-ins and desktop sync.** 1.0 works on files that are uploaded and downloaded, with a stamp inside each download so a returned copy finds its place. An add-in would let someone open a draft, see its review comments and send a change for review without leaving Excel or Word. It is the largest piece of work on this page. It is also not a certain win: the research in [why this does not exist yet](research/04-why-this-does-not-exist-yet.md) found that the firms with the strongest need for review are the ones least likely to allow an add-in to be installed.

**Live co-editing.** Countersign is deliberately not a place where two people type in the same cell at once: that is what Microsoft 365 is for. Changes are made in a draft and reviewed. This would only change if drafts moved into an add-in.

## Comparing more

**Columns moved on the patch writer.** A merge that inserts or deletes rows is written by patching Main's file, and every part of the sheet moves with its rows. Columns are not: in 1.0 a merge that inserts or deletes columns is written by the rebuild writer, which can lose charts, tables, threaded comments and extended rules (the change request page says which before the merge). The patch writer's row shifting is built on one axis map per sheet, so columns are the same work again on the other axis, plus the column widths and every part's column corners.

**Charts and pivot tables.** 1.0 keeps them when it writes a merged file and does not compare them. Comparing a chart usefully means comparing what it shows (its series, ranges and titles), not its XML.

**PowerPoint.** Slides are a third kind of file with their own notion of what changed: a slide moved, a text box edited, a picture replaced. The engine's alignment and three-way merge would carry over; the reader, the writer and the screen would be new.

**Larger workbooks.** A workbook may hold 500,000 cells. Reading one twice that size is fast enough; merging is not. A merge, the file it writes and the check of that file line up the rows of the same three versions five times over, and at 750,000 cells that took up to 30 seconds. Sharing each version's sheet indexes between the merge and its self-check would let the limit rise.

**Rows moved within a sheet.** A block of rows cut from one place and pasted in another is reported as rows deleted and rows inserted. Detecting the move would make such a diff much shorter and would let a merge follow the rows to their new place.

**Excel's own calculation.** Recalculation uses HyperFormula, which does not implement every Excel function and can differ from Excel in edge cases. Every file Countersign writes is marked so that Excel recalculates it on opening, so the file itself shows Excel's numbers; the diff and the impact panel show HyperFormula's. Closing the gap means an optional check of a merged file against a real copy of Excel.
