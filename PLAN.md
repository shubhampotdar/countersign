# Countersign: consolidated plan

"GitHub for knowledge work": change requests, review, sign-off, merge and conflict resolution for Excel models and Word documents. Written 2026-11-26 from three research reports and a working proof of concept. "Countersign" is a placeholder name.

> **Read this with the fourth report.** This plan is a snapshot from 26 November 2026. A later piece of research, [why this does not exist yet](research/04-why-this-does-not-exist-yet.md), found products the first survey missed and revises the verdict in section 1: merge has been on sale for a decade and stayed small, so the open question is review, not merge. The proof of concept has also moved on since section 4 was written; [its README](poc/README.md) is current.

Sources: [market landscape](research/01-market-landscape.md), [use cases and USPs](research/02-use-cases-and-usps.md), [technical architecture](research/03-technical-architecture.md), [builder's short version](research/03a-poc-recommendations.md), and the [POC](poc/README.md). Claims about the outside world below come from those reports, which link their own sources; I did not re-verify them.

## 1. The verdict

Build it, with three changes to the original framing.

1. **The gap is real.** No product combines an isolated draft, a semantic diff, an approval bound to that diff, an ancestor-aware merge and checks on native `.xlsx` or `.docx` for non-coders. The oldest vendor (xltrail) says it cannot merge Excel content. The closest competitor (SheetDelta) is in closed beta and SharePoint-only.
2. **Do not sell it as "GitHub" or "version control".** That pitch has failed repeatedly (Layer discontinued, Datarails twice, xltrail small after about 13 years). What has sold is review and approval evidence. The product is the same; the pitch is "know exactly what changed since the version your committee approved, and who signed off".
3. **Merge is plumbing, not the headline.** Non-coders use a branch as a private workspace, a scenario, or a unit to send for review. Merge should stay invisible until two people changed the same cell, and then it must be flawless.

## 2. What the research did to your starting hunches

| Your hunch | What was found | Decision |
|---|---|---|
| Goldman removed Claude for non-engineers | Partly true. Bloomberg (2 Nov 2026) reported Goldman limited AI *coding tools* (Claude Code, GitHub's) to engineers and strats; bankers and traders lost them. Nothing says they lost Claude as a chat assistant. The research session read syndicated copies, not the original. | Use the corrected version. It is a better argument: the tools stayed with people whose output already passes through pull requests and were taken from people whose output does not. Give a banker's model a change request and that asymmetry weakens. |
| AI review inside the pull request, on a fork | Sound, and both platforms supply the pieces: instant zero-copy fork, read-only key, one VM per review with outbound network blocked from outside. | Keep as an add-on. Lead it with containment and the log of exactly what the model saw, not with the model. |
| (new) | Users cannot see what an AI agent changed in a workbook, and each AI vendor gates only its own agent. | Add a second AI angle: be the vendor-neutral review gate. Agents submit change requests instead of editing live files. |
| Pipelines of checks on every request | Rated the differentiator Microsoft is least likely to ship. Compute is about $0.0006 for a two-minute check at boat's list price. | Checks are unmetered and sold as vertical check packs (real-estate underwriting, LBO, SOX key spreadsheet, contract hygiene). |
| Finance, legal and publishing as markets | Real-estate underwriting ranks first as a wedge, PE and private credit second, legal third, large banks fourth (biggest prize, slowest sale). Newsrooms rank near the bottom: review is bundled into their CMS and budgets are shrinking. | Excel first, Word second. Treat editorial as a use of the Word product, not a market. |
| US bank regulation as a driver | The US model-risk letter SR 11-7 was replaced in April 2026 by SR 26-2, which is non-binding and excludes spreadsheet arithmetic. UK and EU supervisors (PRA, ECB) do ask for four-eyes checks and audit-trailed changes. | The forced buyer is a UK or EU control function or a SOX finance team, reached later and probably through channels. |

## 3. Who it is for and what it does first

**Wedge:** real-estate investment firms (acquisitions, lending, asset management) and their underwriting models. Reasons: a house template copied per deal, scenario copies, an investment committee approving a specific set of numbers, light IT, many live models. Mid-market PE and private credit follow with the same product. Large banks are the destination.

**Killer workflow:** sign-off for investment committee. Two people work on the model at once, each submits a change request showing what changed and what it did to IRR, equity multiple and coverage, checks run, the VP signs off from a browser, and the result is locked as "IC version". Afterwards anyone can ask "what changed since IC?".

**Differentiators, ranked by the research (differentiation times feasibility):**

1. Protected official copy with sign-off rules that key off impact ("an IRR move over 50 basis points needs the partner").
2. Sign-offs bound to content, so an approval goes stale when the approved cells change.
3. Gated AI reviewer (isolated VM, read-only fork, full log).
4. Evidence pack: one click produces the change-control record an auditor asks for.
5. Checks as a gate, sold as check packs.
6. Owners per sheet, range or clause.
7. "Who changed this?" for a cell or clause.
8. External change requests: a copy sent to a lender or counterparty comes back by email and becomes a change request against exactly what was sent.
9. Named locked versions and "what changed since".
10. Scenario branches and template updates.

**Pricing sketch (estimates, untested):** editors pay, reviewers are free. About $49 per editor per month for teams, $99 for firms, enterprise from $150 or a platform fee, with an alternative per-controlled-spreadsheet price for SOX and governance buyers. Seat revenue alone is small (the market report estimates $45M to $109M a year for US analysts); the budgets sit with products that sell control evidence, so test per-portfolio pricing with unlimited reviewers.

## 4. What exists today

A working local app in [poc/](poc/README.md), built in two rounds. Round 1:

- **Excel engine:** semantic diff that separates input changes, formula changes and recalculated-only cells, and follows inserted and deleted rows and columns so shifted references are not counted as changes. Three-way merge with conflicts for same-cell edits, delete-versus-edit, sheet renames and dangling references. Writes a real `.xlsx`.
- **Word engine:** paragraph alignment, word-level redline, side-by-side view, paragraph-level three-way merge, writes a real `.docx`.
- **Workflow:** protected Main, drafts, versions by upload or in-browser edit, change requests with reviewers, comments anchored to cells and paragraphs, approvals (authors cannot approve their own), checks that can block a merge, conflict resolution screen, audit timeline, version history, "last changed by" for any cell.
- **Demo data:** a real-estate acquisition model and an office lease with nine change requests, including clean merges and conflicts.

**Round 2, built from the research findings:**

- **Output impact:** every draft and change request opens with "What this does to the outputs" (IRR, equity multiple, NPV, NOI, coverage, before and after). A workspace rule requires a named senior approver when a key output moves more than a set number of basis points, enforced on the server.
- **A merge that proves itself:** after every merge the written file is read back and compared with both sides; any unexplained difference blocks the merge. Where possible the writer patches Main's original file and copies untouched content byte for byte, so the chart and conditional formatting in the demo model survive. It falls back to rebuilding the file for column insertions, sheet changes and some other cases, and says so.
- **Evidence pack:** one click gives a printable change-control record and a JSON file: stated reason, SHA-256 of every file involved, what changed, output impact, who approved which exact version, checks, each conflict and who decided it, and the self-check result.
- **Compare two files:** drop two workbooks or two documents on the home page and get the diff, with no workspace and nothing stored.
- **Locked versions:** name and lock a version ("IC version", "Sent to tenant") and ask "what changed since" in one click.
- **Returned copies:** files the app hands out carry a stamp of the version they came from, so a copy that went out by email and came back edited becomes a change request against exactly what was sent. An unstamped copy is matched by content and labelled as a guess.
- **Also built:** a non-blocking warning when both sides' changes feed the same outputs, and a tracked-changes `.docx` export of a document redline.

Checked by me, not just reported: 37 engine unit tests pass, the type check is clean, and the 47-check browser run passes, including re-opening every merged file and checking values, formulas and file hashes. One of my four browser runs timed out on a click in the test script's person switcher (the menu is a toggle); I made that helper retry and the next two runs passed.

**Not verified anywhere:** no output has been opened in real Excel or Word. Neither is installed on this machine, nor is LibreOffice. The seed files were generated by a library, not saved by Excel. This is the first test to run on a machine with Office. Recalculated numbers come from HyperFormula, not Excel.

## 5. How Space and boat fit

Read from the public sites and docs during the research.

| Product concept | Platform piece | The product must add |
|---|---|---|
| Project | A Space drive | Membership, sign-off rules |
| Working copy | Drive fork: instant, zero bytes copied | Naming, lifecycle |
| Version | A version on every save, per file | Grouping across files, author, note |
| Diff and merge | Nothing | The engine: this is the core IP |
| Check runner | A boat VM per check, per-second billing | Orchestration, check packs |
| AI review room | Fork, read-only key, VM with network denied | Context selection, output format, log |

What this buys that a competitor on ordinary storage and CI cannot easily match: a free branch of an entire deal folder, no commit ritual (people keep pressing Save), checks that see the whole project without copying it, hard isolation per check for a fraction of a cent, and exact replay of what a check or an AI saw.

**Gaps to raise with both teams**

- Space: no Windows drive yet (finance runs Excel on Windows), no change feed, no author on versions, no multi-file commit, no path-scoped keys, no public statement on encryption or compliance. `.xlsx` files are zip archives, so chunk deduplication will save little; versioning every autosave of a large model needs a storage-cost test.
- boat: Linux only, so real Excel cannot recalculate there; machines in the EU only; SOC 2 in progress; no audit-log feature found.
- At list price Space Teams storage ($30 per member per month) would consume most of a $49 seat. Internal pricing has to be settled before the price list.

## 6. Technical plan

Principles from the architecture report:

1. **Identity, not address.** Align versions to decide which rows and columns are the same, give them ids, express formulas against ids, merge cell by cell, print addresses last.
2. **Never regenerate a file.** Patch the original package and copy untouched parts byte for byte.
3. **Every merge proves itself** by re-diffing the result against both sides.
4. **No headless engine is Excel.** Use IronCalc (MIT/Apache) in production, calibrated per workbook against the values Excel left in the file, and read authoritative numbers back from the user's own Excel through an add-in. The POC uses HyperFormula, which is GPLv3 and must be replaced or licensed before anything ships.
5. **Git's data model, not git:** immutable content-addressed snapshots and a commit graph in Postgres plus an object store.
6. **Excel and Word stay the editors.**

Build the spreadsheet parser, diff, merge and patch writer. Adopt `@borgar/fx` for formulas, IronCalc for recalculation and Docxodus (MIT) for Word redlines. Buy identity (SSO) and managed Postgres. Do not build a sync client, a spreadsheet, or a Word comparison engine from scratch.

| Phase | Scope | Exit test |
|---|---|---|
| 0. POC (done) | Local app, both formats, full workflow, output impact, evidence pack, self-checked merges | Scripted demo on sample files |
| 1. Excel MVP, 10 to 14 weeks | Hosted service on Space, lossless write-back with self-check, output-impact table, commit stamping, audit log | Ten real customer models round-trip through diff, merge and Excel with no repair dialog |
| 2. Word and add-ins, 8 to 12 weeks | Redline export, prose merge, Excel and Word task-pane add-ins, checks v1, calibrated recalculation | A contract through three rounds; a model signed off with checks green |
| 3. Pipelines and governance, 10 to 14 weeks | Custom checks on boat VMs, owners, structural merge replayed through Excel, SharePoint connector, AI reviewer as an optional check | A firm's own check pack runs on every change request |
| 4. Enterprise | SSO, customer-managed keys, residency, retention, private deployment | A regulated customer's security review passes |

## 7. Validate before building further

Cheapest first:

1. Open the POC's merged files in real Excel and Word. One afternoon on a machine with Office.
2. Fifteen to twenty interviews: deal-team modellers, fund finance leads, model auditors. The key unknown is how often people truly edit in parallel as opposed to taking turns; that decides whether merge or sign-off leads.
3. A file census at five design partners: share of models on shared drives, macro-enabled, on manual calculation, over 100 MB. This is the segment Microsoft's cloud features do not reach, and nobody has measured it.
4. Diff twenty real (sanitised) models; measure noise, false overlaps and run time.
5. A concierge pilot: produce the diff and a signed change record by hand for live models and see who asks again and who would pay.

Ninety-day go or no-go from the use-case report: at least three paying teams, at least 60% of model changes at pilot teams going through change requests, review time halved, no file-damage incident.

## 8. Risks

| Risk | Mitigation |
|---|---|
| A merge damages a workbook; one incident ends trust | Patch instead of regenerate, self-check every merge, refuse to merge what cannot be proven, keep every prior version restorable |
| Not owning the editor (Abstract raised about $55M and was still sunset when designers moved to Figma) | Build where Microsoft's one-live-file design does not reach: approvals bound to a change set, merge of diverged copies, checks, desktop files, review across AI vendors |
| Microsoft closes the "what changed" gap with Copilot | A readable diff alone is not the product; lead with sign-off, isolation and checks |
| People will not adopt process | Saving never requires the workflow; reviewers need no install; start with compare-two-files |
| No proven budget line | Attach to a job with an owner (IC sign-off, SOX control), not to version control |
| Row identity is inferred, so a wrong alignment yields a believable but false diff | Show alignment decisions, let reviewers correct them, self-check |
| Platform readiness for regulated buyers | Start mid-market; private deployment before banks |
| SheetDelta leaves beta | Watch it, along with any Microsoft move to bind approvals to a version and AI modelling vendors adding team review |

## 9. Open points

Decided so far, easy to reverse:

- **Vocabulary.** The POC says Main, draft, change request, approve, merge. The use-case report prefers Master, working copy, sign-off, "accept into Master" and "overlapping changes", because "merge" means merge cells in Excel and "conflict" means conflict of interest to lawyers. The market report prefers "draft". Kept as is for now; all terms live in one file. Settle it in the interviews.
- **Word engine.** The POC has its own. For production the reports recommend Docxodus or a partnership with Version Story, since trust on real contracts took that company five years.

Yours to settle:

- The commercial terms with Space and boat, and whether their roadmaps can take the gaps in section 5.
- The Windows path: the first release should reach users through the web app and an Excel add-in, not the mounted drive.
- Where the two reports disagree on a fact: the use-case report says Excel's Show Changes covers 60 days, the market report says 365. Unresolved.

## Hosting (26 November 2026)

- Hosted demo: https://countersign-poc.vercel.app (Vercel project `countersign-demo`). Built here in Vercel's prebuilt format and deployed with `cd poc && node vercel/build.mjs && vercel deploy --prebuilt --prod`. The API runs as one Vercel function on a copy of freshly seeded demo data in /tmp, so visitors' changes last only while the function stays warm, then the demo resets. Uploads over 4.5 MB fail there (Vercel's request limit).
- Source: the GitHub repository `shubhampotdar/countersign`.
