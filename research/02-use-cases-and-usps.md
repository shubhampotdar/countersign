# 02 · Use cases, differentiators and go-to-market for "GitHub for knowledge work"

Research session 2 of 4 · written 2026-11-26 · companions: the market-landscape report (session 1), `research/03-technical-architecture.md` and `research/03a-poc-recommendations.md` (session 3).

**How to read this.** A sentence that carries a link is a sourced fact. Everything else is one of two things: industry background I did not re-verify in this session (mostly the "how work moves today" descriptions), or my own reasoning (mappings, scores, prices, recommendations). Each vertical ends with a "Sourced" line so the split stays visible. Nobody was interviewed for this report, so the workflow descriptions are hypotheses to test with customers.

Git words (branch, pull request, merge) are used here for the reader's convenience. The words end users should see are in Part 5.

---

## Summary

- **Recommended wedge:** real-estate investment firms (acquisitions, lending, asset management) and their underwriting models. Mid-market private equity and private credit deal teams are the fast follow with the same product. Large banks are the destination, not the wedge: highest pain and budget, but the platforms underneath are not yet bank-ready (Part 4).
- **Killer workflow:** "sign-off for investment committee". Two people work on the model at once, each submits a change request that shows what changed and what it did to returns, checks run, the reviewer signs off from a browser, and the result is locked as "IC version". Afterwards anyone can ask "what changed since IC?".
- **Three strongest USPs:** (1) a protected official copy whose sign-offs are bound to content, so an approval goes stale the moment the approved cells or clauses change; (2) checks that gate every change request, sold as vertical check packs; (3) a gated AI reviewer that runs in an isolated VM on a read-only fork, can only leave comments or a check result, and logs exactly what the model saw.
- **Goldman claim:** partly true, and different in an important detail. Bloomberg reported on 2 November 2026 that guidance updated in October limits *AI coding tools* (Anthropic's Claude Code and Microsoft's GitHub tools) to engineers and "strats"; traders and bankers lost them. No report says Goldman removed Claude in general from non-engineers: its in-house assistant combines OpenAI, Anthropic and Alphabet models. Separately, Hong Kong staff lost Claude access in April 2026.
- **Platform fit:** Space gives zero-copy forks, a version on every write and read-only keys; boat gives a full VM per check for a fraction of a cent with outbound network blocked from outside the VM. Together they make a disposable "review room" per change request. Neither provides diff or merge; that is the product's own work.
- **Biggest risks:** file fidelity on merge, behaviour change for people who dislike process, Microsoft, and enterprise readiness of the two platforms (Windows client, compliance attestations, US regions, no real Excel recalculation on Linux).

## Assumptions

1. The product is a web app plus Excel and Word add-ins on top of the two platforms. End users never see git vocabulary.
2. Cell-level diff and three-way merge of `.xlsx`, and paragraph/word-level for `.docx`, are feasible to the level described in `research/03a-poc-recommendations.md`. I did not re-examine that.
3. First customers are firms of roughly 10 to 500 people that can buy without a year-long security review.
4. Both platforms are available on favourable terms and their roadmaps can be influenced.
5. All prices are my estimates anchored on public list prices. No willingness-to-pay interviews exist yet.
6. Competitors are named only where a use case needs them; session 1 covers the landscape.

---

## Part 1 · Use cases by vertical

### 1.0 The shape all of them share

Every workflow below has the same skeleton: a maker edits, a checker reviews, an approver signs, a version goes out. They fail in the same four ways.

1. **Copies instead of branches.** Parallel work means copying the file. Putting the copies back together is manual retyping or copy-paste.
2. **Review of the whole thing, not the change.** The reviewer cannot see only the delta and its consequences, so they either re-check everything or trust.
3. **Sign-off detached from content.** Approval lives in an email or as initials on a file that keeps changing afterwards.
4. **Checks run when someone remembers.** Model audits, defined-term checks and style checks exist as desktop tools, run on demand by whoever thinks of it.

A change-request workflow fixes all four at once, which is why the same product can serve very different industries. What differs by vertical is the file type, the checks, the buyer and the adoption barrier.

### 1.1 Investment-banking and private-equity financial models

**People.** Analyst (builds), associate (reviews, builds parts), VP (directs, checks), MD or partner (signs off the numbers). On the fund side add the investment committee, portfolio-company finance, lenders and due-diligence advisers.

**Today.** One master workbook on a shared drive or in email, named `Model_v37_AK_vF.xlsx`. One person "holds the pen"; others send comments by email or mark up printouts. Parallel work is done by convention ("you take the debt tab, I'll paste it in later"). Outputs are pasted or linked into a PowerPoint deck or IC memo. Live co-authoring is often avoided on large models because of size, macros, external links and binary formats.

**Where it hurts.** Nobody can answer "what changed between v36 and v37, and why" without a cell-by-cell comparison. The pen-holder is a bottleneck at 2 a.m. Pasting a colleague's tab back in breaks links. A plug number typed over a formula survives into the client version. Deck numbers drift from the model. There is no record of who approved the number that went into the fairness opinion or IC memo.

**Mapping.** Workbook or deal folder = repository. Each workstream = a branch. A change request ("update debt schedule for new term sheet") shows inputs changed, formulas changed, structure changed, and the effect on key outputs. Associate or VP approves; merge into the master; overlapping edits resolved cell by cell. Tags for "IC version" and "sent to client".

**Checks.** Balance sheet balances; cash flow ties to balance sheet; sources equal uses; hardcoded numbers inside formula ranges; inconsistent formulas along a row; `#REF!` and other errors; external links; circularity flags; hidden sheets and rows; stale sensitivity tables; deck-to-model tie-out; restricted-name and personal-data scan before anything leaves the firm.

**Buyer and price.** At funds and boutiques: the head of the deal team, COO or CFO, with light IT involvement. At large banks: banking technology plus risk, a 12 to 18 month sale. Estimate: $50 to $100 per editor per month at funds; more with private deployment at banks.

**Sourced.** Field audits found errors in 94% of 88 operational spreadsheets, with roughly 5% of cells wrong ([Panko](https://arxiv.org/pdf/0802.3457)). A share-count error in Goldman's spreadsheet overstated Tibco's equity value by about $100 million in the 2014 Vista deal ([Diginomica](https://diginomica.com/spreadsheet-error-costs-tibco-invesotrs)). Lazard's SolarCity analysis in 2016 carried a $400 million double-counting error ([Wikipedia list of spreadsheet mistakes](https://en.wikipedia.org/wiki/List_of_spreadsheet_mistakes)). JPMorgan's "London Whale" value-at-risk model ran through manually copied spreadsheets with a formula error ([Baseline Scenario](https://baselinescenario.com/2013/02/09/the-importance-of-excel)). On-demand audit add-ins already exist: Macabacus advertises a model check with 50+ tests ([Macabacus](https://macabacus.com/blog/financial-modeling-excel)) and itself writes about the "FINAL_final" spiral ([Macabacus](https://macabacus.com/blog/pitch-book-version-control)).

### 1.2 Real-estate pro formas and underwriting

**People.** Acquisitions analyst and associate, VP of acquisitions, asset manager, development manager, debt and capital-markets lead, investment committee. Outside the firm: lender underwriters and credit officers, joint-venture partners, brokers.

**Today.** Each deal starts as a copy of the firm's house template. Lease-by-lease cash flows often come from ARGUS and are exported into Excel. Assumptions (rents, exit cap rate, interest rate, leverage) change daily through bid rounds. Scenarios are separate files (`Base`, `Downside`, `BAFO`). The IC memo is Word or PowerPoint with pasted figures. After closing, the model becomes the asset-management business plan and is re-forecast every quarter for years.

**Where it hurts.** Template drift: a bug fixed in the template never reaches the forty live deal models copied from it. Nobody can say who moved the exit cap from 5.25% to 5.00% and when. Scenario copies multiply and diverge structurally. The lender, the partner and the committee each hold a different version. History is lost at the hand-off from acquisitions to asset management.

**Mapping.** This vertical maps most naturally of all. Template = upstream repository; each deal = a fork that can pull template fixes. Scenarios = long-lived branches that share structure. An "assumption change request" shows input changes next to IRR, equity multiple and debt-service coverage deltas. IC approval = merge plus tag. Quarterly re-forecasts = one change request per quarter.

**Checks.** Rent roll ties to the model; debt-service coverage, loan-to-value and debt-yield thresholds; sources equal uses; waterfall distributions sum to cash available; exit cap versus going-in cap sanity; assumption bounds that trigger senior approval; template conformance (locked template formulas untouched); hardcodes.

**Buyer and price.** Head of acquisitions, CIO or COO at real-estate private-equity firms, REITs, developers and debt funds. Small IT gate, Excel is the primary tool, and they already pay per seat for data and cash-flow software. Estimate: $50 to $100 per editor per month, reviewers free.

**Sourced.** Altus Group (ARGUS's owner, so a vendor view) describes in-house acquisition models that "decay over time" and flags copy-paste across disconnected spreadsheets and version control as model-integrity risks ([Altus](https://www.altusgroup.com/insights/cre-acquisition-modeling-the-spreadsheet-problem-you-can-fix/), [Altus](https://www.altusgroup.com/featured-insights/uncontrolled-spreadsheets-damaging-cre-portfolio-performance/)). A widely used free underwriting template warns that it "likely still contains errors" ([A.CRE](https://www.adventuresincre.com/all-in-one-underwriting-model-for-real-estate-development-and-acquisition/)). Lender-side tooling vendors pitch audit trails and role-based access as the gap in Excel underwriting ([Blooma](https://www.blooma.ai/blog/common-excel-errors-in-loan-underwriting)).

### 1.3 FP&A budgeting and forecasting

**People.** FP&A analysts and manager, department heads who own budgets, business-unit finance partners, controller, CFO, board.

**Today.** Budget templates go out to dozens of budget owners, come back by email, and are consolidated by copy-paste. Versions are named after meetings (`Budget v3 post-CFO`). Re-forecasts repeat monthly or quarterly. Planning software is often present, and Excel is still where the work happens.

**Where it hurts.** Consolidating many contributors is a merge problem done by hand. Contributors break template structure (inserted rows, overwritten formulas). Nobody can show what changed since the CFO review, or who approved each cost centre.

**Mapping.** Each budget owner works on a branch or an owned range and submits a change request; FP&A reviews and merges. "What changed since the board version" is a diff between tags. Scenarios are branches.

**Checks.** Template structure intact; totals tie to ledger actuals; headcount times compensation ties; no hardcodes in formula rows; variances above a threshold need a comment; department sheets tie to the consolidation.

**Buyer and price.** VP of FP&A or CFO. Estimate: $30 to $60 per editor per month, with many light contributors who must be free. The category is crowded with Excel-native planning platforms whose pitch is already "keep Excel, add control", so this is a harder wedge despite the pain.

**Sourced.** 84% of CFOs at PE-backed companies build budgets in Excel ([CFO.com](https://www.cfo.com/news/84-of-pe-backed-cfos-build-budgets-in-excel-despite-automation-push/833743/)). In a vendor survey of 273 finance leaders (August 2026), 96.3% of those who bought planning software still use a spreadsheet alongside it ([Aleph](https://www.getaleph.com/answers/fpa-statistics-forecasting-spreadsheets-ai-adoption)). Gartner had predicted most finance teams would leave spreadsheets as primary planning tool by 2026 ([The CFO](https://the-cfo.io/2025/10/01/gartner-says-spreadsheets-are-dying-finance-teams-must-catch-up/)); the survey data says otherwise.

### 1.4 Audit and accounting workpapers

**People.** In audit firms: staff and senior (preparer), manager (reviewer), partner (signer), quality reviewer. In companies: staff accountant (prepares reconciliations and close workpapers), controller (reviews), internal audit, the SOX compliance team, and the external auditor who tests them.

**Today.** Audit firms use engagement software with preparer and reviewer sign-offs; Excel workpapers live inside the binder and roll forward each year. In companies, key spreadsheets used in financial reporting need change control, access control and versioning for SOX, usually evidenced with manual change logs and screenshots.

**Where it hurts.** Sign-off attaches to the file, not to the change: a workpaper is signed and then edited. Evidence of change control over a key spreadsheet is assembled by hand each quarter. Auditors ask "show me who changed this formula and who approved it" and get an email thread.

**Mapping.** Preparer and reviewer is exactly maker-checker. A protected main is the "reviewed" state; any change after sign-off needs a new approval. Archiving the file is a locked tag.

**Checks.** Totals tie to the trial balance; cross-references resolve; every changed range has a sign-off; formulas changed since last sign-off are listed; prior-year figures unchanged on roll-forward.

**Buyer and price.** In audit firms: national methodology groups, with entrenched in-house tooling, a poor wedge. In companies: controller, SOX programme office or internal audit, with compliance budget and a clear deliverable (evidence of change control). Estimate: per controlled spreadsheet, $30 to $60 a month, or $20k to $50k a year for a mid-cap's population.

**Sourced.** The PCAOB shortened the window to assemble final audit documentation from 45 to 14 days and requires documentation to identify who performed the work, who reviewed it and when ([PCAOB AS 1215](https://pcaobus.org/oversight/standards/auditing-standards/details/AS1215), [CPA Practice Advisor](https://www.cpapracticeadvisor.com/?p=105293)); sources disagree on the effective date, so check the release. Practitioner and vendor literature lists version control, change control and access control as the standard SOX controls for spreadsheets ([AuditBoard](https://www.auditboard.com/blog/sox-and-spreadsheets-a-bad-marriage), [Mitratech](https://mitratech.com/resource-hub/blog/sox-spreadsheet-risk-management/)).

### 1.5 Legal contract drafting and negotiation

**People.** Associate (drafts), senior associate, partner, specialist reviewers (tax, IP, employment, antitrust), the client's general counsel and deal team, opposing counsel. In-house: contract managers, legal operations, the business owner.

**Today.** Word plus a document management system with numbered versions and check-out. Each "turn" goes to the other side as a clean copy and a redline produced by a comparison tool. Specialists mark up separate copies in parallel and an associate consolidates their riders by hand. Comments sit in the margin or in email.

**Where it hurts.** Consolidating parallel specialist markups is manual merging. The other side sometimes changes text without tracking it; a comparison catches it only if someone runs one against the right version. Cumulative and incremental redlines get confused. Defined terms and cross-references break after edits. Who agreed to accept the change in clause 9.2 is buried in email.

**Mapping.** Each turn = a tag. Each specialist = a branch. The counterparty's returned draft = an incoming change request, automatically compared against exactly what was sent, which catches untracked edits by construction. "Blame" for a clause shows which turn introduced it and who approved it. The execution version is a protected tag.

**Checks.** Defined terms used but not defined, or defined but unused; cross-references; numbering; leftover brackets and placeholders; party names and dates consistent; deviation from the firm's standard clauses or playbook; comments and metadata scrubbed before sending; consistency across the suite of deal documents.

**Buyer and price.** Law firms: the innovation or knowledge partner plus IT, with the document management system as a hard dependency. In-house: legal operations. Estimate: $50 to $100 per lawyer per month. Comparison alone is cheap (a public estimate for the leading comparison tool is about $195 per licence per year, unconfirmed by the vendor: [Spellbook](https://spellbook.com/learn/litera-compare-pricing)), while AI seats are expensive (third-party estimates for Harvey start around $1,200 per lawyer per month: [eesel](https://www.eesel.ai/blog/harvey-ai-pricing)).

**Sourced.** A vendor case study describes redlining and comparison taking about 30 minutes per document at a mid-sized firm ([Litera](https://litera.com/customers/case-study/manual-frustration-efficiency-how-one-mid-sized-law-firm-cut-document-review-time-83)). Harvey's own analysis is that AI cuts review time sharply while negotiation time "holds roughly where it was" ([Harvey](https://www.harvey.ai/blog/contract-redlining)), which is the part a turn-and-merge workflow addresses.

### 1.6 Magazine and newsroom copy flow

**People.** Writer, assigning editor, top editor, fact-checker (magazines), copy editor, lawyer doing the legal read, web producer, standards editor, freelancers.

**Today.** Drafting in Google Docs or Word with suggestions, then into a content management system with status steps; print magazines use layout-linked editing tools. Legal comments arrive by email. Copy desks have been cut back.

**Where it hurts.** Editor, fact-checker and lawyer work on different copies. A sentence is changed after the legal read and nobody re-reads it, which is a real defamation risk. Print and web versions diverge. There is no clean record of who approved a contentious line.

**Mapping.** Stages become required reviews (edit, fact-check, legal, copy). "Ready to publish" is a protected state that needs all of them. A change after legal approval re-opens legal review for the changed paragraphs only. Corrections after publication are change requests.

**Checks.** House style; names and titles consistent; quotes unchanged since fact-check sign-off; numbers and dates; links; length to fit; credits and rights present; embargo dates.

**Buyer and price.** Managing editor or standards editor. Budgets are thin and Google Docs is free. Estimate: $10 to $20 per user per month. A better-paying cousin is regulated publishing: bank research reports, investor communications and corporate disclosures, which pass through compliance review.

**Sourced.** The New York Times eliminated its standalone copy desk in 2017 while others kept theirs ([UW Center for Journalism Ethics](https://ethics.sjmc.wisc.edu/?p=15028)). Investigative workflow guides describe the sequence of fact-check, legal review, then copy desk ([GIJN](https://gijn.org/resource/introduction-investigative-journalism-fact-checking/)). CMS vendors already expose draft states such as "Legal Review Pending" ([WP Engine](https://wpengine.com/blog/breaking-news-editorial-workflow-guide/)).

### 1.7 Consulting deliverables

**People.** Analysts and consultants (own pages), engagement manager (owns the storyline and the master deck), partner, client team.

**Today.** The artefact is a PowerPoint deck with an Excel model behind it. Page owners work on their slides; the engagement manager consolidates every night; the partner marks up a PDF or printout. Files are named `SteerCo_v14_PARTNER COMMENTS.pptx`.

**Where it hurts.** The nightly consolidation is a manual merge. Numbers on slides fall out of sync with the model. Partner comments are re-keyed. Nobody is sure which version the client has.

**Mapping.** Page ownership = owners per section. Each consultant's pages = a branch. Consolidation = merge. The version sent to the client = a tag.

**Checks.** Slide numbers tie to the model; every chart has a source; template conformance; consistent terminology and units.

**Buyer and price.** Firm IT or knowledge management. Large firms build their own tooling; small ones pay little. It also needs a third file format (PowerPoint), where slide-level merging is easier than cells but visual diffs are harder. Estimate: $20 to $40 per user per month. A later expansion, attractive mainly through the cross-file tie-out between deck and model.

**Sourced.** None specific; this section is background and reasoning.

### 1.8 Regulated submissions: pharma, and insurance and actuarial models

**People.** Pharma: regulatory affairs, medical writers, biostatisticians, clinical and manufacturing experts, quality assurance. Insurance: pricing, reserving and capital actuaries, model validation, chief actuary, chief risk officer.

**Today.** Pharma submission documents are written in Word from strict templates, reviewed in rounds by many functions, and published into the regulatory dossier from validated document systems. Actuarial work runs on Excel alongside specialist engines, in quarterly cycles, under a model-change policy that classifies each change and routes it for approval.

**Where it hurts.** Pharma: consolidating comments from thirty reviewers, and keeping numbers consistent across documents that describe the same study. Insurance: model-change logs and spreadsheet inventories kept by hand; proving to validators and regulators what changed in the reserving model this quarter and who approved it.

**Mapping.** An insurer's model-change policy is already a pull-request policy written in prose: classify the change, get the right approvals, log it, report it. The product makes the policy executable. In pharma, each review round is a set of change requests against a protected master, with e-signatures on approval.

**Checks.** Actuarial: reconciliation to the prior quarter, assumption tables match the approved basis, hardcodes, data-triangle integrity. Pharma: the same figure matches across documents, template and style conformance, abbreviations defined, references resolve, patient-level data redacted.

**Buyer and price.** Chief actuary, head of model governance or CRO; head of regulatory operations or quality. Real budgets and matching vocabulary, but pharma needs a formally validated system and both have long sales cycles. Estimate: enterprise contracts, $100k and up a year.

**Sourced.** US rules for electronic records require secure, computer-generated, time-stamped audit trails ([R&D World on Part 11 and Annex 11](https://www.rdworldonline.com/comparison-of-fda-and-eu-regulations-for-audit-trails/)). The UK regulator's model-risk principles, in force since 17 May 2024, bring end-user computing and spreadsheet calculations into scope for banks ([Deloitte on SS1/23](https://www.deloitte.com/uk/en/blogs/ecrs/countdown-to-compliance-with-ss1-23-model-risk-management.html)). Actuarial consultancies publish governance frameworks specifically for spreadsheet models ([Milliman](https://ie.milliman.com/-/media/milliman/importedfiles/uploadedfiles/insight/2017/euc-framework-briefing.ashx)); the US actuarial modelling standard is principle-based on model lifecycle and accountability ([SOA](https://www.soa.org/communities/emerging-topics/newsletter-articles/2026/october/2026-10-et-hunt/)).

### 1.9 Policy and SOP documents

**People.** Policy owner, subject-matter experts, compliance, legal, an approving committee, and every employee who must read and attest.

**Today.** Word on SharePoint with check-out and an approval flow, or a dedicated policy-management tool. Annual review cycles. A redline goes to the committee. Versions carry an effective date.

**Where it hurts.** Two teams propose changes to the same policy at once. The committee sees a redline without the rationale. Cross-references between policies break. A new regulation arrives and nobody knows which procedures it touches.

**Mapping.** Close to perfect conceptually: a change request with rationale, required approvers per section owner, a release tag with an effective date, and an automatic "what changed" summary for attestation.

**Checks.** Cross-references; defined terms; required sections present; review date not overdue; regulatory citations valid; contradictions between policies.

**Buyer and price.** Compliance or quality. Existing category with modest prices. Each document changes once or twice a year, so engagement is low. Estimate: $10 to $25 per user per month. Easy to explain, weak urgency: an expansion module, not a wedge.

**Sourced.** None specific; background and reasoning.

### 1.10 Other verticals noticed (reasoning, not verified)

- **Project-finance and infrastructure models.** Lenders commonly require an independent model audit before financial close, so buyers already pay for model review.
- **Sell-side research publishing.** Analyst, editor, supervisory analyst and compliance approve each report, often with an Excel model attached: a regulated copy flow inside a bank.
- **Fund reporting and valuation.** Quarterly valuation models with auditor scrutiny and a valuation committee.

### 1.11 Ranked table: wedge attractiveness

Scores are my judgment, 1 to 5, higher is better (pain 5 = severe; ease 5 = easy to adopt). Ties are broken by ease of adoption, then willingness to pay, because this ranks wedges, not end-state market size. Large banks are split from funds because adoption differs so much.

| Rank | Vertical | Pain | Frequency | Willingness to pay | Ease of adoption | Total /20 | Why this rank |
|---|---|---|---|---|---|---|---|
| 1 | Real-estate pro formas and underwriting | 4 | 5 | 4 | 4 | 17 | Template-to-deal forks, scenario copies and IC sign-off map exactly; many live models; small IT gate; models live for years |
| 2 | PE and private-credit deal models (funds, boutiques) | 4 | 4 | 5 | 3 | 16 | High spend per head and real deadline pain; stricter confidentiality slows cloud approval |
| 3 | Legal contract drafting and negotiation | 5 | 5 | 4 | 2 | 16 | Merging parallel markups is daily pain; entrenched document systems and a counterparty who is not on the platform |
| 4 | Large investment banks | 5 | 5 | 5 | 1 | 16 | Biggest prize and the AI-governance story; needs Windows, private deployment and attestations first |
| 5 | Audit and accounting workpapers (company SOX spreadsheets) | 4 | 3 | 4 | 3 | 14 | Sold as a control with compliance budget; audit firms themselves are closed |
| 6 | FP&A budgeting and forecasting | 4 | 4 | 3 | 3 | 14 | Clear merge problem; crowded with Excel-native planning platforms |
| 7 | Insurance and actuarial models | 4 | 3 | 5 | 2 | 14 | Model-change policy is a pull-request policy; slow enterprise sale |
| 8 | Pharma regulated submissions | 4 | 3 | 5 | 1 | 13 | System validation and one dominant incumbent platform |
| 9 | Policy and SOP documents | 3 | 2 | 3 | 4 | 12 | Fits well, changes rarely |
| 10 | Magazine and newsroom copy flow | 3 | 5 | 1 | 3 | 12 | Great demo and cultural fit, little money |
| 11 | Consulting deliverables | 3 | 5 | 2 | 2 | 12 | Needs PowerPoint; large firms build in-house |

---

## Part 2 · USPs beyond diff and merge

Diff and merge are the core and are not ranked here. The question is what, on top of them, a buyer cannot get from version history, co-authoring or a comparison tool.

### 2.1 All ideas scored

D = differentiation (how hard to get elsewhere today), F = feasibility for a small team within about six months, both 1 to 5. My judgment.

| Idea | D | F | D×F | Verdict |
|---|---|---|---|---|
| Protected official copy with required reviewers, rules triggered by impact (maker-checker) | 4 | 5 | 20 | Top 10 |
| Sign-offs bound to content, with stale-approval detection and signed approvals | 5 | 4 | 20 | Top 10 |
| Gated AI reviewer (isolated VM, read-only fork, full log) | 5 | 4 | 20 | Top 10 |
| Audit trail exported as an evidence pack for SOX and model-risk reviewers | 4 | 5 | 20 | Top 10 |
| Checks pipeline as a gate on every change request, with vertical check packs | 4 | 4 | 16 | Top 10 |
| Owners per sheet, range or section | 4 | 4 | 16 | Top 10 |
| "Who changed this?" for a cell or clause | 4 | 4 | 16 | Top 10 |
| External change requests and a send-out gate | 4 | 4 | 16 | Top 10 |
| Named locked versions ("Board version Q3") with "what changed since" | 3 | 5 | 15 | Top 10 |
| Scenario branches and template sync (long-lived forks that still receive fixes) | 5 | 3 | 15 | Top 10 |
| Cross-file dependency checks (deck or memo ties to the model) | 5 | 3 | 15 | Runner-up |
| Impact-aware change summary (output deltas next to the edits) | 4 | 4 | 16 | Part of the core diff; treated as table stakes for the wedge |
| Excel and Word add-ins | 2 | 3 | 6 | Not a differentiator, but a prerequisite for adoption |
| Zero-install review link (approve from a browser or phone) | 2 | 5 | 10 | Prerequisite |
| Analysis-of-change bridge (attribute an IRR move to each changed input) | 5 | 2 | 10 | Later; needs recalculation |
| Reproducible recomputation in a clean VM | 4 | 2 | 8 | Later; needs an Excel-faithful engine |

### 2.2 Top 10, ranked

**1. Protected official copy with impact-based sign-off rules (20).** Nobody can change the official copy except through an approved change request. Rules decide who must approve, and they can key off impact as well as location: "any change to exit cap needs a VP", "an IRR move of more than 50 basis points needs the partner". GitHub routes reviews by file path; routing by what the change did to the outputs is new and is what a finance buyer means by a four-eyes control. Feasible because it is policy logic on top of the diff.

**2. Sign-offs bound to content, with stale-approval detection (20).** An approval records a hash of exactly what was approved (ranges, clauses, key outputs) and who approved it. If any of that content changes later, the sign-off is marked stale for the affected part only and the right reviewer is asked again. This fixes failure 3 in section 1.0 directly: "the MD approved the number, then the model changed" and "the lawyer read it, then a sentence was edited". Signed approvals (a cryptographic signature over the hash) come almost for free once approvals are content-bound.

**3. Gated AI reviewer (20).** Part 3 covers it. Differentiated because the selling point is the containment and the log, not the model. Feasible because the two platforms supply the fork, the read-only key, the isolated VM and the network block as existing features.

**4. Evidence pack (20).** One click produces the change-control record an auditor or model validator asks for: what changed, why, who made it, who approved it, which checks ran, with what result, on which version. It turns the product from a productivity tool into a control, which changes who pays (compliance budget) and how sticky it is.

**5. Checks as a gate, sold as check packs (16).** Audit add-ins run when someone clicks; here the checks run on every change request and can block it. Packs per vertical (real-estate underwriting, LBO, SOX key spreadsheet, contract hygiene, house style) carry the domain knowledge and become the thing customers extend with their own rules.

**6. Owners per sheet, range or section (16).** The debt schedule has an owner; the tax clause has an owner; the template's locked formulas belong to whoever maintains the template. Changes inside an owned area are routed to that owner automatically and cannot be merged without them. Storage cannot enforce this (permissions there are per drive), so it is enforced at merge time.

**7. "Who changed this?" for a cell or clause (16).** Click a cell or clause and see the chain: who last changed it, in which change request, approved by whom, with what stated reason, and every earlier value. The hard part is keeping a cell's identity through row and column insertions, which the diff design in `03a` already has to solve.

**8. External change requests and a send-out gate (16).** Send a file to a lender, client or opposing counsel from the product; when their edited copy comes back by email, drop it in and it becomes a change request against exactly what was sent. No account needed on their side. Before anything goes out, a gate runs: hidden sheets and rows, comments and metadata, external links, personal and restricted-name scan, and the sent version is tagged with its recipient. This answers the objection that the other party is never on your platform.

**9. Named locked versions and "what changed since" (15).** "IC version", "Board version Q3", "Execution version", "Sent to lender 12 Nov". Immutable, listed in one place, and comparable to the current state in one click. Low differentiation on its own, high everyday value, trivial on storage that keeps every version.

**10. Scenario branches and template sync (15).** Scenarios as long-lived branches that share structure, so a structural fix lands in base, downside and upside together while inputs stay different. The same mechanism lets a deal model pull fixes from the house template and shows how far each deal has drifted from it. Highly differentiated for real estate and private equity; harder technically because it leans on reliable structural merge.

### 2.3 Why the others are lower

- **Cross-file checks** are powerful (the number in the memo equals cell `Returns!F12` at the IC version) but need either an add-in that binds figures to cells or fuzzy matching. Build after the wedge works; the platform makes it cheap to run (Part 4).
- **Add-ins and the review link** are what make adoption possible. They belong in the first release, and they are not what a competitor lacks.
- **Analysis-of-change bridge** and **reproducible recomputation** need to recalculate workbooks faithfully. The VMs are Linux-only, so there is no real Excel there (Part 4); output deltas in the first release should come from the values Excel already stores in the file.

---

## Part 3 · The AI-governance angle

### 3.1 Fact-check: "Goldman Sachs removed Claude access for non-engineers"

**Verdict: partly true, and the detail that differs matters.**

What the reporting says:

- Bloomberg reported on 2 November 2026, citing internal guidance "updated in October" that it had seen, that Goldman is limiting advanced AI tools designed for coding, naming Anthropic's Claude Code and Microsoft's GitHub, "to engineers only". Bankers had been able to use them for months; the ban "frustrated some traders". It does not apply to "strats". ([Bloomberg](https://www.bloomberg.com/news/articles/2026-11-02/goldman-restricts-traders-and-bankers-from-using-some-ai-tools), read via the [syndicated copy](https://sg.finance.yahoo.com/news/goldman-restricts-traders-bankers-using-063339234.html); also [The Decoder](https://the-decoder.com/goldman-sachs-pulls-ai-coding-tools-from-traders-and-bankers/), [Finextra](https://www.finextra.com/newsarticle/48690/goldman-bans-traders-and-bankers-from-using-ai-coding-tools).)
- Spokesperson Nick Carcaterra said the firm makes "certain AI tools available to our people to determine the best use cases" and then puts them "in the hands of those who are best suited to leverage them for the long term". The stated basis is a review of productivity and risk. No incident was disclosed.
- Traders had used the tools for monitoring client trading flows, modelling market changes and positions, and producing written and graphic content. In July the CIO had praised "vibe coding" by non-technical staff.
- The same article notes Goldman has an in-house assistant that combines models from OpenAI, Anthropic and Alphabet. It does not say that assistant was withdrawn from anyone.
- Separately, Goldman staff in Hong Kong lost access to Claude in April 2026, a location-specific restriction; Anthropic said Claude was never officially supported there ([Bloomberg](https://bloomberg.com/news/articles/2026-04-29/goldman-staff-in-hong-kong-lose-access-to-anthropic-s-claude), [Reuters via Yahoo](https://finance.yahoo.com/sectors/technology/articles/goldman-sachs-bars-hong-kong-bankers-from-using-anthropic-ai-source-says-005320282.html)).

What this does and does not establish:

- **Established:** non-engineers at Goldman (traders, bankers) lost Claude Code and GitHub's AI coding tools in October 2026.
- **Not established:** that non-engineers lost Claude as a chat assistant. On the reporting, they still reach Claude-family models through the in-house assistant, though I could not confirm that from a primary source.
- **Not established:** the number of people affected, or any specific risk event. Blog explanations (unreviewed scripts touching client data, and so on) are speculation.
- **Caveat on my own verification:** I read syndicated and secondary copies, not the paywalled Bloomberg original.

**Why the corrected version is a better argument (my inference, not Goldman's statement).** The tools were kept by the people whose output already passes through review, approval and logging (engineers and strats work inside a software lifecycle with pull requests) and withdrawn from the people whose output does not. The gap is the control framework around the work, not the model. Give a banker's model the equivalent of a pull request and the reason for the asymmetry weakens.

### 3.2 What large banks and law firms have actually done

| Date | Who | What | Source |
|---|---|---|---|
| Feb 2023 | JPMorgan, then Citi, Goldman, Deutsche Bank, Wells Fargo, Bank of America | Restricted staff use of ChatGPT | [CBS](https://www.cbsnews.com/amp/news/chatgpt-jpmorgan-chase-bars-workers-from-using-ai-tool), [Bloomberg](https://www.bloomberg.com/news/articles/2023-02-24/citigroup-goldman-sachs-join-chatgpt-crackdown-fn-reports), [American Banker](https://www.americanbanker.com/articles/wall-streets-chatgpt-nightmare-is-over-before-it-starts-as-banks-crack-down) |
| May 2023 | Apple, Samsung and others | Internal bans on public chatbots | [Fortune](https://fortune.com/2023/05/19/chatgpt-banned-workplace-apple-goldman-risk-privacy/) |
| Aug 2023 | Several Am Law 200 firms | Prohibited ChatGPT for client work, sought secure alternatives | [Law.com](https://law.com/2023/08/03/big-law-nixing-chatgpt-for-legal-work-seeks-secure-ai-solution) |
| 2024 | JPMorgan | In-house "LLM Suite" portal to more than 60,000 employees | [NBC News](https://www.nbcnews.com/business/business-news/jpmorgan-chase-giving-employees-ai-assistant-powered-chatgpt-maker-ope-rcna166045) |
| Jan to Jun 2025 | Goldman | GS AI Assistant from about 10,000 users to firmwide (23 June 2025) | [NBC News](https://www.nbcnews.com/business/business-news/goldman-sachs-launches-ai-assistant-employees-artificial-intelligence-rcna188643), [Fox Business](https://www.foxbusiness.com/technology/goldman-sachs-announces-firmwide-launch-ai-assistant) |
| Jun 2025 | High Court of England and Wales | Warned lawyers that citing AI-invented cases risks contempt; firm leaders must take "practical and effective measures" | [IBA](https://www.ibanet.org/Technology-UK-judge-warns-lawyers-about-risks-of-AI-use-in-court) |
| Dec 2025 | FINRA | 2026 oversight report adds a generative-AI section and covers AI agents; law-firm summaries say firms are expected to keep humans in the loop and log prompts and outputs | [FINRA](https://www.finra.org/media-center/newsreleases/2025/finra-publishes-2026-regulatory-oversight-report-empower-member-firm), [Debevoise](https://www.debevoise.com/insights/publications/2025/12/finras-2026-regulatory-oversight-report-continued) |
| Feb 2026 | Goldman with Anthropic | Building Claude-based agents for trade accounting and client onboarding | [American Banker](https://www.americanbanker.com/news/goldman-equips-ai-agents-do-trade-accounting-onboarding), [PYMNTS](https://www.pymnts.com/artificial-intelligence-2/2026/goldman-sachs-lets-ai-agents-do-accounting-and-compliance-work/) |
| Feb 2026 | US federal court (S.D.N.Y.) | *United States v. Heppner*: documents a defendant produced with consumer Claude were not privileged | [Orrick](https://orrick.com/en/Insights/2026/03/Court-Rules-AI-Conversations-Are-Not-Privileged-What-United-States-v-Heppner-Means-for-You), [Goodwin](https://www.goodwinlaw.com/en/insights/publications/2026/03/alerts-practices-ai-chatbots-privilege-and-pitfalls) |
| Apr 2026 | Fed, OCC, FDIC | Revised model-risk guidance replaces SR 11-7; generative and agentic AI are explicitly "not within the scope" | [OCC Bulletin 2026-13](https://www.occ.gov/news-issuances/bulletins/2026/bulletin-2026-13.html), [Fed SR 26-2](https://www.federalreserve.gov/supervisionreg/srletters/sr2602.htm), [Orrick](https://www.orrick.com/en/Insights/2026/04/Agencies-Overhaul-Model-Risk-Management-Guidance-for-Banks-Heres-What-Changed) |
| Apr 2026 | Goldman | Hong Kong staff lose Claude access | see 3.1 |
| Apr 2026 | One US law firm | Prohibits generative AI for research and writing, against the trend | [Law Journal Newsletters](https://www.lawjournalnewsletters.com/2026/04/01/why-one-law-firm-is-bucking-the-tide-and-prohibiting-gen-ai-for-research-and-writing/) |
| Jun 2026 | Large US law firms | All 40 surveyed firms with 500+ attorneys used legal-specific AI tools in 2025; most have an AI policy | [Bloomberg Law](https://news.bloomberglaw.com/legal-ops-and-tech/law-firms-adopt-ai-tools-at-unheard-of-pace-as-enthusiasm-grows) |
| Jul 2026 | Courts worldwide | A tracking database counts 668 filings with AI-invented content in 2026 to date, up from 524 in all of 2025 and 37 in 2024 | [Maryland State Bar](https://msba.org/site/content/News-and-Publications/News/General-News/Confronting_the_Hard%20Numbers_Behind_Lawyers_AI_and_Phantom_Precedents.aspx) |
| Oct 2026 | JPMorgan | Bars outside AI agents from customer accounts ("you don't want rogue agents"); a different kind of restriction, about third-party agents | [Fortune](https://fortune.com/2026/10/15/jamie-dimon-ai-agents-meta-muse-jpmorgan/), [CNBC](https://cnbc.com/2026/11/24/signal-airlines-banks-ai-limit.html) |
| Oct to Nov 2026 | Goldman | Claude Code and GitHub coding tools limited to engineers and strats | see 3.1 |
| Nov 2026 | US banks (second-hand) | An aggregator summary of a Reuters report says banks are adding kill switches, restricting credentials and isolating testing for internal agents; I did not find the original | [News Minimalist](https://www.newsminimalist.com/articles/us-banks-add-ai-agent-kill-switches-to-curb-rogue-behavior-518fcdf4) |

Client attitudes toward law-firm AI are split: some in-house teams do not want outside counsel using it at all, others demand it to cut cost ([Bloomberg Law](https://news.bgov.com/artificial-intelligence/most-in-house-litigation-teams-using-advanced-ai-despite-risks), [Bloomberg Law](https://news.bgov.com/ip-law/clients-push-big-law-firms-to-use-generative-ai-for-cost-savings)).

**The pattern (my reading).** The story since 2023 is not "ban AI". It runs: ban the public tool, build a gated internal one, roll chat out broadly, then tighten anything that can act (agents, coding tools) to people and systems inside a control framework. The live concerns are four: where the data goes, what the AI can touch or change, whether a human reviews the output, and whether there is a log. The 2026 model-risk guidance leaving generative AI out of scope means firms are designing these controls themselves, with no template to copy.

### 3.3 How a gated design answers those concerns

The AI reviewer is one more check in the pipeline of a change request. It never has the ability to do more than a check can do.

| What the risk team needs to hear | Mechanism | Platform feature it rests on |
|---|---|---|
| The AI cannot change the official copy, or the author's working copy | It is given a read-scoped key to a fork made for this review | Forks are instant and copy no bytes; a read-scoped key yields credentials that "cannot write, and the storage provider refuses the write" ([Space docs](https://docs.spacefs.com/start/access-keys/)) |
| The AI cannot send the data anywhere else | The VM's outbound network is denied, or allow-listed to one model endpoint | boat enforces `deny` or an allow-list outside the sandbox, so root inside cannot remove it ([boat docs](https://docs.boat.dev/security)) |
| The AI never holds real credentials | Model calls go through a credentials proxy | boat's AI credentials proxy keeps real keys out of sandboxes ([boat docs](https://docs.boat.dev/security)) |
| One review cannot see another deal | One fresh VM per review, own kernel, destroyed afterwards | Each sandbox is its own virtual machine sharing no disk or processes ([boat docs](https://docs.boat.dev/security)) |
| We can show exactly what the model saw | A manifest is stored with the change request: version id and hash of every file and range supplied, the full prompt, model name and version, parameters, raw output, timestamps | Every write is a version, readable later by version id or as of a timestamp; content is addressed by SHA-256 ([Space docs](https://docs.spacefs.com/guides/history-and-rollback/), [architecture](https://docs.spacefs.com/how-it-works/architecture/)) |
| The AI cannot approve anything | Its only output channel is a structured result (comments anchored to cells or clauses, plus pass, warn or fail) that the orchestrator validates and posts. Sign-off rules accept humans only | Product logic |
| The AI sees no more than it needs | It is given the changed ranges and their dependents, optionally with names masked, not the whole deal folder | Product logic |
| The firm chooses the model | Bring-your-own endpoint: the firm's approved gateway or a model inside its own network; AI review can be switched off per project | Product logic plus private deployment |

If the AI wants to propose a fix, it writes it to a *separate* working copy and that becomes another change request a human must review. It never writes to the author's work.

This design is also the right answer to prompt injection. A contract returned by a counterparty or a model received from a seller is untrusted input and may contain text aimed at the reviewer. With no write access, no network and a fixed output format, the worst outcome is a wrong comment, which is why the AI result stays advisory and can never be the only approval.

### 3.4 What the gated design does not solve

- **Data still reaches a model.** Isolation limits what the AI can do, not who processes the data. Firms with residency or confidentiality limits need the model inside their boundary.
- **Provider or region bans.** A restriction like Hong Kong's is about the provider, and only model choice addresses it.
- **Role-based policy.** Goldman's stated basis was productivity and risk judgment by role. A bank may keep such a rule whatever the architecture; the design gives a compliance sponsor an argument, not an entitlement.
- **Privilege.** After *Heppner*, law firms will ask whether AI review under counsel's direction on an enterprise deployment is protected. Commentators say that is untested.
- **Where the VM runs.** boat's machines are in Germany, Finland and France and its SOC 2 is "in progress" ([boat docs](https://docs.boat.dev/compliance)). A US bank will require the runner inside its own network.

---

## Part 4 · The platform fit

### 4.1 What the two sites actually offer

**Space (spacefs.com; Space Computer, Inc., San Francisco).** Sourced from the [site](https://spacefs.com/), [enterprise page](https://spacefs.com/enterprise/) and [docs](https://docs.spacefs.com/).

- "The infinite AI-native filesystem": a cloud filesystem that appears as a normal drive on macOS and Linux, streaming byte ranges on demand so files need not be downloaded. Windows is "coming soon" on the site; the docs mention a Windows mount path for programs, so verify the real state.
- The docs describe three faces: "a folder for people, S3 for programs, a forkable sandbox for agents". There is an S3-compatible endpoint with SDKs for TypeScript, Python, Rust and Go.
- "Every successful mutation creates exactly one version"; history is append-only and per file. A file can be read by version id or as of a timestamp, and restored without copying bytes.
- A whole drive can be forked instantly with "no object bytes copied, whatever the size". The fork is writable and independent. Fork chains can be 8 deep.
- Content is split into content-addressed chunks named by SHA-256, so identical bytes are stored once across versions, files and forks.
- Access keys have `read`, `write` or `admin` scope and can be limited to listed drives. Keys can mint child keys; revoking a parent revokes the children. Guarded writes (`if_version`) fail if the file changed underneath, which is an atomic compare-and-swap.
- Enterprise page: SSO/SAML, on-premises and private-cloud deployment, access "granted per person, machine, or agent, and revoked centrally", custom auditing.
- Pricing: Individual $15 a month with 1 TB; Teams $30 per member a month with 1 TB pooled per member; Enterprise custom.
- Not found in what I read: diff, merge, a per-write author field in version listings, webhooks or events, per-path permissions, any encryption or compliance statement, a version retention policy or legal hold.

**boat (boat.dev; "Backed by Y Combinator").** Sourced from the [site](https://boat.dev/) and [docs](https://docs.boat.dev/).

- "Most powerful & affordable cloud VMs for agents": each sandbox is a full Ubuntu 24.04 virtual machine with its own kernel, disk and IP, root access, Docker, a desktop and a browser.
- Billed per second while running: $0.018 an hour for 2 vCPU / 4 GB, $0.036 for 4 / 8, $0.072 for 8 / 16. Plans start at a $20 monthly minimum; the top published plan allows 2,000 sandboxes at once.
- Disks are snapshotted every minute; a sandbox can be forked from a snapshot, and snapshots serve as templates. Resume and fork take "a few seconds".
- Outbound network can be set to `deny` or an allow-list, enforced outside the sandbox; inbound can be limited to boat itself. There is an environment setting for running third parties' code, an AI credentials proxy, a zero-data-retention option, scoped API keys, webhooks and a GitHub Actions recipe.
- Limits that matter here: Linux only (no Windows guest; Windows apps via Wine), no GPU, machines only in Germany, Finland and France, SOC 2 "in progress", no audit-log feature found.

### 4.2 How each one underpins the product

| Product concept | Platform primitive | What the product must add |
|---|---|---|
| Repository | A Space drive | Project metadata, membership, sign-off rules |
| Branch | Drive fork: instant, zero-copy, writable | Naming, lifecycle, "refresh from official copy" |
| Commit | Automatic version on every save, per file | Group per-file versions into one named checkpoint across files; record author and note (the version list has no identity field) |
| Tag or release | Read as of a timestamp; a fork nobody writes to | Named locked versions, immutability and retention policy |
| Diff | Nothing | Semantic comparison of cells and clauses: core IP |
| Merge | Guarded write that fails on a stale version | Three-way merge and overlap resolution: core IP; use the guard to make "accept" atomic |
| Owners and permissions | Keys scoped per drive | Per-sheet, range and section ownership enforced at accept time |
| Check runner | A boat VM per check, a few seconds to start, per-second billing | Orchestration, check packs, result model |
| AI reviewer sandbox | Fork, mint a read key for it, run in a VM with network denied (the docs' own agent pattern is "fork, then mint a key for the fork, then mount it") | Context selection, output schema, manifest log |
| Customer-written checks | "Safe for third parties" VM setting | A small SDK for writing checks |

Unit cost (my arithmetic from list prices): a two-minute check on the smallest VM costs about $0.0006. A thousand change requests with ten checks each is roughly $6 of compute. Checks can be unmetered in every plan.

### 4.3 What a competitor on ordinary storage and CI could not easily match

1. **A branch costs nothing, even for a whole deal folder.** Forking a drive that holds the model, the data room and the decks copies zero bytes and returns immediately. On SharePoint or Drive a branch is a copy; in git, binary Office files bloat the repository.
2. **No commit ritual.** Because every save to what looks like a normal drive is already a version, users keep pressing Save in Excel. The product assembles change requests from the version stream. Products built on git need a sync agent or teach people to commit.
3. **Checks see the whole project without copying it.** A streamed mount inside the VM fetches only the bytes a check touches, so a cross-file check over a multi-gigabyte deal folder starts in seconds and leaves no stray copies on a runner.
4. **Hard isolation per check, for fractions of a cent.** A kernel per VM and a network block that code inside cannot lift make it safe to run customer-written checks and AI reviewers. On shared CI runners or serverless functions that takes real extra engineering.
5. **Exact replay.** Immutable versions, as-of reads and VM snapshots mean "re-run the checks exactly as they ran when the IC version was signed" and "show what the AI saw" are lookups, not reconstructions.
6. **Fan-out.** Fork a warmed VM a hundred times to run a hundred scenarios or sensitivities in parallel, then throw them away.

An honest limit on this claim: a well-funded competitor can assemble something similar from object-store versioning and microVMs. The platforms buy time to market and unit cost. The durable advantage has to come from the diff and merge quality, the check packs and the control story.

### 4.4 Gaps to plan around

- **Windows.** Finance runs Excel on Windows and the desktop drive there is "coming soon". The first release should reach users through an Excel add-in and the web app, talking to Space through its S3 API, and not depend on the mounted drive.
- **No real Excel in the VMs.** Linux-only VMs cannot run Excel faithfully. Most checks are static analysis and do not need it; output deltas can use the values Excel stores in the file. Anything that needs recalculation needs a compatible engine and a fidelity test (see `03-technical-architecture.md`).
- **Enterprise attestations.** I found no encryption or compliance statement on Space's public pages, and boat's SOC 2 is in progress with EU-only regions. Banks, insurers and large law firms will stop here until there is private deployment or attestations.
- **Storage efficiency for Office files.** `.xlsx` and `.docx` are zip archives, so a small edit changes most of the compressed bytes and chunk-level deduplication will save little. Versioning every autosave of a 50 MB model could grow quickly. Worth a test, and possibly storing an unzipped form.
- **No events, no per-path permissions, no merge.** The product polls or wraps writes, enforces ownership itself, and owns merge entirely.

---

## Part 5 · Vocabulary for non-coders

Principles: use words these people already say; avoid any word that already means something else in Excel or in law; let verticals rename the container.

| Git term | Recommended | Why | Vertical aliases and words to avoid |
|---|---|---|---|
| Repository | **Project** | Neutral and already used around Office files | Show it as *Deal*, *Matter*, *Story* or *Engagement* per vertical. Avoid "repo", "vault" |
| Main branch | **Master** (the master copy) | "Is this the master?" is what people already ask | Offer *Official copy* as a setting for organisations that avoid the word. Avoid "main", "trunk" |
| Branch | **Working copy** | Says what it is, and "draft" already means the document itself to lawyers | *Scenario* for long-lived model variants. Avoid "branch", "fork" |
| Commit | **Checkpoint** | A deliberate named save with a note; ordinary saves are kept automatically and need no word | Avoid "commit", and avoid "version" here because `v7_final` has ruined it |
| Pull request | **Change request** | Plain, and regulated firms already use the term for controlled changes | Button: *Request review*. Legal alias: *Markup*. Avoid "pull request", "PR" |
| Review approval | **Sign-off** | Native to finance, audit and publishing | Buttons: *Sign off*, *Ask for changes* |
| Merge | **Accept into Master** | Word users already "accept" changes; in Excel "merge" means merging cells | Past tense *Accepted*. Avoid "merge" in the Excel add-in |
| Conflict | **Overlapping changes** | Describes the situation without blame; "conflict" means conflict of interest to lawyers | Choices: *Keep mine*, *Keep theirs*, *Keep both* (text only) |
| CI check | **Check** | Every financial model already has a checks tab | A set is a *Check pack*; status reads *All checks passed*. Avoid "CI", "pipeline", "build" |
| Diff | **Redline** for documents, **Change summary** for models | Both are existing words in their worlds | Avoid "diff" |
| Tag or release | **Locked version** | Says it cannot change; named by the user | "IC version", "Board version Q3", "Execution version" |
| Blame | **Who changed this?** | A question, not an accusation | Never "blame" |
| CODEOWNERS | **Owners** | Self-explanatory | |
| Rebase or pull from main | **Refresh from Master** | Hides the mechanics | |
| Fork from template | **Start from template**; **Get template updates** | Matches how deal models already begin | |
| Revert | **Undo this change request** | | |

One rule for the interface: a user should never have to create a checkpoint, working copy or change request to save their work. Saving always works; the workflow words appear only when work is shared for review.

---

## Part 6 · Recommendation

### 6.1 Wedge vertical: real-estate investment firms' underwriting models

Acquisitions, lending and asset-management teams at real-estate private-equity firms, debt funds, REITs and developers.

Why this one:

- **The mapping is unusually exact.** A house template copied per deal, scenario files, an investment committee that approves a specific set of numbers, and a model that lives on for years in asset management are forks, branches, a protected release and a long history.
- **High frequency.** Teams underwrite many deals to close a few, so there are always live models and a pilot shows value within weeks.
- **Short path to yes.** Small firms, light IT, Excel as the primary tool, and an existing habit of paying per seat for specialist software.
- **Reusable checks.** Models within a firm share a template, so a real-estate check pack built with three design partners transfers to the next thirty customers.
- **It leads somewhere.** The same product, unchanged, serves private-equity and private-credit deal teams; the control story (sign-off rules, evidence pack) built here is what corporate SOX buyers, insurers and eventually banks pay for.

Why not banks first: the pain, the budget and the AI story are all strongest there, but the product would need a Windows client, private deployment, attestations and a 12 to 18 month sale before the first user. Why not legal first: Word merging is a second hard format problem and the counterparty is never on the platform; it should be the second vertical, entered through external change requests.

This is a judgment call. Real estate and PE funds score within a point of each other; the tie-breakers are ease of adoption and the template-fork story.

### 6.2 Killer workflow: sign-off for investment committee

The last 48 hours before committee, which is when the pain peaks:

1. The analyst and the associate each open a working copy of the deal model (one on the operating case, one on the debt terms). Both keep using Excel.
2. Each submits a change request. The reviewer sees a change summary: inputs changed, formulas changed, structure changed, and what it did to IRR, equity multiple and debt-service coverage.
3. Checks run automatically: sources equal uses, coverage and leverage thresholds, hardcodes in formula rows, errors, template conformance.
4. The VP signs off from a browser or phone. Overlapping changes, if any, are resolved cell by cell. The result is accepted into Master.
5. Master is locked as "IC version". From then on, anyone can ask "what changed since IC?", and the partner's sign-off goes stale if an approved number moves.

One-line pitch: *know exactly what changed in the model since the version your committee approved, and who signed off on it.*

It needs one editor to install anything; reviewers only need a link. A firm that is not ready for working copies can start by dropping in two emailed files to get the change summary, which is the on-ramp.

### 6.3 Pricing and packaging sketch

All figures are estimates to test. Anchors: GitHub Enterprise lists at $21 per user per month ([GitHub](https://github.com/pricing)); an Excel modelling add-in lists at roughly $200 to $395 per user per year ([Macabacus](https://macabacus.com/pricing), [Vendr](https://www.vendr.com/marketplace/macabacus)); AI seats in legal are estimated above $1,000 per lawyer per month (section 1.5). A review-and-control product sits between an add-in and an AI seat.

| Plan | For | Price (estimate) | Includes |
|---|---|---|---|
| Team | Deal teams of 3 to 30 | $49 per editor per month, billed yearly; reviewers free | Working copies, change requests, change summary with output impact, standard check pack, sign-off rules, locked versions, review links |
| Business | Firms of 30 to 300 | $99 per editor per month; internal and external reviewers free | Adds custom checks and vertical packs, owners per sheet or range, scenarios and template updates, evidence pack, external change requests, send-out gate, SSO |
| Enterprise | Banks, insurers, large law firms | From about $150 per editor per month, or a platform fee | Adds private deployment (storage on the customer's own S3-compatible store, runners inside their network), bring-your-own-model AI review, retention and legal hold, log export |
| Control (alternative metric) | SOX and model-governance buyers | $30 to $60 per controlled spreadsheet per month | Protected Master, sign-off rules, evidence pack, for a named inventory of key files |

- **Editors pay, reviewers are free.** Partners, committee members, lenders and clients must be able to review without a purchase decision; that is how the product spreads.
- **Checks are unmetered.** Compute cost per check is negligible (section 4.2). Meter only heavy jobs later (scenario fan-out, analysis of change).
- **AI review** is free with the customer's own model key and metered per review on a hosted model.
- **Cost floor.** At list price, Space Teams storage is $30 per member per month, which is most of the Team plan's revenue. Internal pricing for storage needs settling before the price list does.

### 6.4 Ninety days after the POC

**Days 1 to 30: find design partners and harden the core.**
- Interview 20 to 25 people: 10 in real-estate acquisitions and asset management, 5 in PE or credit, 5 in bank or insurer model governance, 3 law-firm knowledge lawyers for the later Word track.
- Collect 30 real (sanitised) models as a test corpus. Measure parse rate, false overlaps and lossless round-trip on them.
- Ship the two on-ramps: compare two uploaded files, and a review link that needs no install.
- Sign 3 to 5 design partners on paid pilots, even at a token price, to test willingness to pay.
- Decide the Windows path (Excel add-in plus web, no dependency on the mounted drive).
- Exit test: at least 95% of partner models open, compare and round-trip without damage.

**Days 31 to 60: run the killer workflow on live deals.**
- Working copies, change requests, change summary with output impact, ten standard checks, sign-off, locked versions, evidence export, at three partners.
- Build the real-estate check pack with them.
- Instrument: time to review, share of model changes that go through a change request, weekly active editors.
- Start the trust basics: SSO, a written security and encryption statement, a data-processing agreement, a penetration test, SOC 2 kick-off.
- Exit test: two teams take a real deal to committee through the product.

**Days 61 to 90: convert, and open the next two doors.**
- Convert pilots to paid at list price.
- Release accept-with-overlap-resolution for the supported feature set; template updates in alpha.
- Prototype the gated AI reviewer with one partner on their own model key, and produce the "what the model saw" log.
- Write the control narrative (maker-checker, SOX, model risk) and have one bank model-risk or audit-advisory person try to break it.
- Spike Word redline and merge for the legal track.
- Go or no-go: at least 3 paying teams; at least 60% of model changes at pilot teams go through change requests; review time halved; no file-damage incident.

### 6.5 Top risks

| Risk | Why it matters | Mitigation or test |
|---|---|---|
| A merge damages a workbook | One corrupted model ends trust in the product | Support a declared feature set; patch files instead of regenerating them (`03a`); block accept unless the result re-opens cleanly; keep every prior version restorable |
| Structural edits cause false overlaps | Inserted rows and columns are everyday events | Row and column alignment from `03a`; measure on the corpus before promising merge |
| People will not adopt process | A change request is extra work at 2 a.m. | Saving never requires the workflow; change notes are drafted automatically; reviewers need no install; start with compare-two-files |
| Microsoft | Co-authoring, version history and Copilot improve every quarter; Excel's change view already shows recent edits for up to 60 days ([Microsoft](https://insider.microsoft365.com/en-us/blog/collaborate-with-confidence-with-show-changes-in-excel-web)) | Position on approval, isolation and checks, which live co-editing does not give; stay add-in-friendly |
| Platform readiness for regulated buyers | Windows client pending, no public compliance statements, EU-only VMs | Start mid-market; private deployment before banks; get the gaps onto both roadmaps |
| No faithful recalculation | Limits scenario runs, analysis of change, reproducibility | Use stored values first; evaluate engines; be explicit about what is recalculated |
| The AI-governance thesis does not unlock budgets | Restrictions may be role-based regardless of architecture; the AI-risk committee is not the deal team's buyer | Five conversations with bank AI-risk and compliance staff before building beyond a prototype |
| Category confusion | "Version control for Excel" reads as version history | Lead with sign-off and control, not history |
| Small seat counts in the wedge | Real-estate deal teams are small | Free reviewers for spread; expand to PE and credit, then sell the control plan per spreadsheet |
| Two hard formats | Word merging could split the team's focus | Do not start legal until the Excel wedge meets its 90-day tests |
| Dependence on two young platforms | Their outages, limits and roadmaps become the product's | Keep storage and runner behind interfaces; agree service levels |

### 6.6 Open questions

1. Does the in-house assistant at Goldman remain available to non-engineers, and has any other large bank made a similar role-based cut? (Not established by the reporting I could read.)
2. Would a bank's AI-governance committee accept "AI as a gated check" as a distinct, lower-risk category? Who owns that decision?
3. What do real-estate and PE teams actually pay per seat today for modelling and data tools, and who signs?
4. How often do two people really need to edit one model at once in the wedge segment, versus needing review and traceability? This decides whether merge or sign-off leads the pitch.
5. How do model sizes and autosave frequency translate into storage cost on a version-every-write store, given zip compression?
6. Can the first release avoid the mounted drive entirely on Windows, and what does the Excel add-in need from IT to be deployed?
7. Is Space's version history retained indefinitely, and can a version be made immutable for regulatory retention?
8. For legal, will firms accept a system beside their document management system, or must the product live inside it?

---

## Sources

AI governance and Goldman
- https://www.bloomberg.com/news/articles/2026-11-02/goldman-restricts-traders-and-bankers-from-using-some-ai-tools (paywalled; read via syndication below)
- https://sg.finance.yahoo.com/news/goldman-restricts-traders-bankers-using-063339234.html
- https://the-decoder.com/goldman-sachs-pulls-ai-coding-tools-from-traders-and-bankers/
- https://www.crowdfundinsider.com/2026/11/321098-goldman-sachs-limits-claude-code-and-github-access-to-engineers-frustrating-traders/
- https://www.finextra.com/newsarticle/48690/goldman-bans-traders-and-bankers-from-using-ai-coding-tools
- https://bloomberg.com/news/articles/2026-04-29/goldman-staff-in-hong-kong-lose-access-to-anthropic-s-claude
- https://finance.yahoo.com/sectors/technology/articles/goldman-sachs-bars-hong-kong-bankers-from-using-anthropic-ai-source-says-005320282.html
- https://www.americanbanker.com/news/goldman-equips-ai-agents-do-trade-accounting-onboarding
- https://www.pymnts.com/artificial-intelligence-2/2026/goldman-sachs-lets-ai-agents-do-accounting-and-compliance-work/
- https://www.foxbusiness.com/technology/goldman-sachs-announces-firmwide-launch-ai-assistant
- https://www.nbcnews.com/business/business-news/goldman-sachs-launches-ai-assistant-employees-artificial-intelligence-rcna188643
- https://www.nbcnews.com/business/business-news/jpmorgan-chase-giving-employees-ai-assistant-powered-chatgpt-maker-ope-rcna166045
- https://www.cbsnews.com/amp/news/chatgpt-jpmorgan-chase-bars-workers-from-using-ai-tool
- https://www.bloomberg.com/news/articles/2023-02-24/citigroup-goldman-sachs-join-chatgpt-crackdown-fn-reports
- https://www.americanbanker.com/articles/wall-streets-chatgpt-nightmare-is-over-before-it-starts-as-banks-crack-down
- https://fortune.com/2023/05/19/chatgpt-banned-workplace-apple-goldman-risk-privacy/
- https://fortune.com/2026/10/15/jamie-dimon-ai-agents-meta-muse-jpmorgan/
- https://cnbc.com/2026/11/24/signal-airlines-banks-ai-limit.html
- https://www.newsminimalist.com/articles/us-banks-add-ai-agent-kill-switches-to-curb-rogue-behavior-518fcdf4 (second-hand)
- https://www.finra.org/media-center/newsreleases/2025/finra-publishes-2026-regulatory-oversight-report-empower-member-firm
- https://www.debevoise.com/insights/publications/2025/12/finras-2026-regulatory-oversight-report-continued
- https://www.occ.gov/news-issuances/bulletins/2026/bulletin-2026-13.html
- https://www.federalreserve.gov/supervisionreg/srletters/sr2602.htm
- https://www.orrick.com/en/Insights/2026/04/Agencies-Overhaul-Model-Risk-Management-Guidance-for-Banks-Heres-What-Changed

Law firms and courts
- https://law.com/2023/08/03/big-law-nixing-chatgpt-for-legal-work-seeks-secure-ai-solution
- https://www.ibanet.org/Technology-UK-judge-warns-lawyers-about-risks-of-AI-use-in-court
- https://orrick.com/en/Insights/2026/03/Court-Rules-AI-Conversations-Are-Not-Privileged-What-United-States-v-Heppner-Means-for-You
- https://www.goodwinlaw.com/en/insights/publications/2026/03/alerts-practices-ai-chatbots-privilege-and-pitfalls
- https://news.bloomberglaw.com/us-law-week/heppner-shows-attorney-client-privileges-fragility-in-ai-era
- https://www.lawjournalnewsletters.com/2026/04/01/why-one-law-firm-is-bucking-the-tide-and-prohibiting-gen-ai-for-research-and-writing/
- https://news.bloomberglaw.com/legal-ops-and-tech/law-firms-adopt-ai-tools-at-unheard-of-pace-as-enthusiasm-grows
- https://msba.org/site/content/News-and-Publications/News/General-News/Confronting_the_Hard%20Numbers_Behind_Lawyers_AI_and_Phantom_Precedents.aspx
- https://news.bgov.com/artificial-intelligence/most-in-house-litigation-teams-using-advanced-ai-despite-risks
- https://news.bgov.com/ip-law/clients-push-big-law-firms-to-use-generative-ai-for-cost-savings
- https://litera.com/customers/case-study/manual-frustration-efficiency-how-one-mid-sized-law-firm-cut-document-review-time-83
- https://www.harvey.ai/blog/contract-redlining
- https://spellbook.com/learn/litera-compare-pricing
- https://www.eesel.ai/blog/harvey-ai-pricing

Spreadsheets, finance and controls
- https://arxiv.org/pdf/0802.3457
- https://diginomica.com/spreadsheet-error-costs-tibco-invesotrs
- https://en.wikipedia.org/wiki/List_of_spreadsheet_mistakes
- https://baselinescenario.com/2013/02/09/the-importance-of-excel
- https://macabacus.com/blog/financial-modeling-excel
- https://macabacus.com/blog/pitch-book-version-control
- https://macabacus.com/pricing and https://www.vendr.com/marketplace/macabacus
- https://www.altusgroup.com/insights/cre-acquisition-modeling-the-spreadsheet-problem-you-can-fix/
- https://www.altusgroup.com/featured-insights/uncontrolled-spreadsheets-damaging-cre-portfolio-performance/
- https://www.adventuresincre.com/all-in-one-underwriting-model-for-real-estate-development-and-acquisition/
- https://www.blooma.ai/blog/common-excel-errors-in-loan-underwriting
- https://www.cfo.com/news/84-of-pe-backed-cfos-build-budgets-in-excel-despite-automation-push/833743/
- https://www.getaleph.com/answers/fpa-statistics-forecasting-spreadsheets-ai-adoption
- https://the-cfo.io/2025/10/01/gartner-says-spreadsheets-are-dying-finance-teams-must-catch-up/
- https://pcaobus.org/oversight/standards/auditing-standards/details/AS1215
- https://www.cpapracticeadvisor.com/?p=105293
- https://www.auditboard.com/blog/sox-and-spreadsheets-a-bad-marriage
- https://mitratech.com/resource-hub/blog/sox-spreadsheet-risk-management/
- https://www.deloitte.com/uk/en/blogs/ecrs/countdown-to-compliance-with-ss1-23-model-risk-management.html
- https://ie.milliman.com/-/media/milliman/importedfiles/uploadedfiles/insight/2017/euc-framework-briefing.ashx
- https://www.soa.org/communities/emerging-topics/newsletter-articles/2026/october/2026-10-et-hunt/
- https://www.rdworldonline.com/comparison-of-fda-and-eu-regulations-for-audit-trails/
- https://insider.microsoft365.com/en-us/blog/collaborate-with-confidence-with-show-changes-in-excel-web
- https://github.com/pricing

Publishing
- https://ethics.sjmc.wisc.edu/?p=15028
- https://gijn.org/resource/introduction-investigative-journalism-fact-checking/
- https://wpengine.com/blog/breaking-news-editorial-workflow-guide/

Platforms (read 2026-11-26)
- https://spacefs.com/ , https://spacefs.com/enterprise/ , https://docs.spacefs.com/ (forks, history and rollback, architecture, limits, access keys, agents, mount from a program)
- https://boat.dev/ , https://docs.boat.dev/ (security, compliance, limits, machines, FAQ)
