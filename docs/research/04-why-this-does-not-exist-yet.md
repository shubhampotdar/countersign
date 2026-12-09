# Why a pull-request workflow for Excel and Word does not exist yet

**Scope and method.** Dated 2026-11-26. An adversarial second look at one question: why is there no successful product giving native Excel and Word files a real pull-request workflow (draft, semantic diff, approval bound to that diff, merge with conflict resolution, checks), or does one exist? Seven research passes covered existence (spreadsheets, documents), Microsoft's history, founder and academic testimony, practitioners, a supply-versus-demand test with hidden platforms, and patents, job posts and non-English vendors. I re-checked the verdict's key claims myself. The main body runs to about 3,400 words, over the 2,500 target, because the supply-versus-demand test was added late; the first section is the summary. Legend as in `01-market-landscape.md`: untagged cited claims were **verified from the page**; **(snippet)** = search summary only; **UNVERIFIED** = no live source. **Limits:** Reddit and archive.org were refused by every route. Wall Street Oasis, Fishbowl, Microsoft's add-in marketplace, the Google Workspace Marketplace and Workiva's help centre refused automated fetching, but the built-in browser could read them. Seven forum threads were read there in full. Search quota ran out before every target was covered (Appendix D). Nothing was tested hands-on.

## The direct answer

**Partly. The halves exist, sold separately, for longer than the earlier report showed; nobody has joined them, and neither half has made anyone much money.**

1. **SheetDelta** (German, closed beta): per-save cell diff, two-person sign-off hashed to both versions, a rule that blocks sign-off. *Lacks:* a proven merge, named customers, anything beyond SharePoint. Two newer add-ins, **Provenance** and **Rockhopper**, make the same diff-approve-check claim, also without merge.
2. **Symphony by Boardwalktech** (Excel add-in, $250 per team per month): private edits until Submit, automatic cell-level merge, same-cell conflicts go to a person. *Lacks:* approval, checks, a reviewable diff; data lives in Boardwalk's database, not the .xlsx.
3. **Veeva Vault QualityDocs** (pharma document control): .docx drafts, version-bound approvals, rules that gate each step. *Lacks:* merge; its compare ignores tables.

**Main reason:** people organise work so they never merge (one pen-holder, one live file, divided ownership), so the felt need is review, which is already served cheaply enough that nobody has paid for the full machine.

## Verdict

**Judgement, medium confidence:** this is not "obvious but nobody did it". It has been tried many times. The market declined merge, which has been on sale for a decade. Lawyers bought review as redlining. Review of models was never fairly tested before 2025, and several startups are testing it now. It becomes a real product only if AI agents now create the parallel edits that humans used to avoid.

## Ranked reasons it has not existed

### 1. Merge is rarely needed, because people serialise their work. The felt need is review. (Confidence: high)

*What would confirm it:* builders saying conflicts are rare; practitioners' standard practice being turn-taking. *What would refute it:* evidence of frequent same-file parallel edits that teams must reconcile.

*Found:*
- Symphony, which sells merge, says conflicts are rare "because most teams naturally divide ownership" ([Symphony](https://symphony.boardwalktech.com/transactions), May 2026).
- xltrail's co-founder told EuSpRIG in 2018 that Git sees a workbook as a black box. His practical advice was to avoid merges with a single branch and file locks, not to solve them ([Stiel, EuSpRIG 2018](https://www.slideshare.net/slideshow/make-git-understand-excel-workbooks-eusprig-2018/104520271)). Git XL merges VBA only.
- Ink & Switch's writer interviews found that people pass files in a strict order to avoid merging. Their conclusion: automatic merge is necessary but not sufficient, so prevent conflicts with small, short-lived drafts ([Upwelling](https://www.inkandswitch.com/upwelling/), 2023).
- Unity built its artist tool for users "with files that can't be merged": they lock files instead of branching ([Unity Gluon](https://docs.unity.com/unity-version-control/gluon/gluon)).
- In banking the workflow is serial review. An October 2026 Wall Street Oasis thread describes decks passed analyst to associate to VP to MD. The top reply (13 votes) explains that seniors discover what they want by reacting to drafts ([WSO](https://www.wallstreetoasis.com/forum/investment-banking/why-do-we-turn-comments)). The ICAEW modelling code advises a single workbook to avoid version risk (snippet).
- Lawyers take turns by design. Each side runs its own redline against the last version it trusts, as a diligence step ([Fishbowl, about March 2026](https://www.fishbowlapp.com/post/need-a-temperature-check-who-here-uses-track-changes-in-word-vs-just-running-a-redline-using-a-software-program-i-had-never)).
- Microsoft hid its only Excel merge feature in favour of co-authoring, which it calls "a much easier and better way" ([Microsoft Support](https://support.microsoft.com/en-us/office/what-happened-to-shared-workbooks-150fc205-990a-4763-82f1-6c259303fe05)).

*Against:* merge requests do appear, and they go unanswered. A 2022 Microsoft Tech Community question about merging emailed copies got no replies ([thread](https://techcommunity.microsoft.com/discussions/excelgeneral/merging-different-versions-of-excel-files/3613474)). Milliman says concurrent changes to Excel in Git are "almost impossible to manage" ([Milliman](https://www.milliman.com/en/insight/Financial-modeling-going-faster-together)). Layer's founder said at the sale that the pain was "as relevant as ever" ([Sheetgo](https://www.sheetgo.com/?p=43236)). These signals are real but thin, and nobody measured how often parallel edits happen.

### 2. Review is already served cheaply enough, so nobody pays for "control" as a product. (Confidence: high on the fact, medium on the cause)

*Found:*
- **Datarails.** Its first product found changes and errors in Excel. In co-founder Eyal Cohen's words, "no one bought it" ([Globes](https://en.globes.co.il/en/article-1001393344), December 2021). This is the clearest founder post-mortem found.
- **Editorially and Poetica** closed for lack of paying users, not for technical reasons ([Editorially, quoted](https://shawnblanc.net/2014/02/editorially-is-shutting-down-on-may-30/); [WP Tavern](https://wptavern.com/poetica-acquired-by-conde-nast-open-source-wordpress-plugin-will-be-discontinued)).
- **Bankers' own diff tools.** The most-helpful answer (14 votes) on how to review a changed model is to paste old and new outputs on two PowerPoint slides and flip between them. The next reply suggests pasting old values beside new ones ([WSO, 2022](https://www.wallstreetoasis.com/forum/investment-banking/how-to-review-excel-models-for-errors)). The pain is real, but it is met with a free habit.
- **Lawyers already pay for the diff.** Litera reports that 72% of firms use Litera Compare ([Litera on ILTA 2024](https://www.litera.com/blog/litera-iltas-2024-tech-survey-world-class-comparisons)). A practising lawyer notes that many now rely on Word's built-in compare ([kemitchell](https://writing.kemitchell.com/2021/10/28/Word-Redline)).
- **Low engagement.** A Chandoo post that reads like a founder testing the idea drew one like ([Chandoo](https://chandoo.org/forum/threads/collaboration-on-excel.47478)).
- **The wish list.** In a 2019 WSO "tools you wish existed" thread, the top-voted reply came from a developer whose finance friends rejected moving models into a web app; nobody asked for version control ([WSO](https://www.wallstreetoasis.com/forum/investment-banking/what-kind-of-tools-apps-do-you-wish-existed-in-the-industry)).

No practitioner source anywhere said they would pay for merge or review of models.

### 3. The person who wants control is not the person who edits, and control is sold top-down. (Confidence: medium-high)

*Found:*
- Where model change control is paid for, it is sold to risk and compliance teams as linear maker-checker on one production file. Apparity's "In-Change" opens a working copy, logs changes against the last approved version and promotes on approval (snippet; [Apparity help](https://apparity.zendesk.com/hc/en-us/articles/360034136772-Version-History-In-Change-View)). Coherent Control is an approval add-in whose minor changes auto-approve ([Coherent](https://www.coherent.global/platform/control)).
- Microsoft built the heavyweight version, the Audit and Control Management Server (version control, change control, segregation of duties), then let it expire in October 2023 with no successor ([Microsoft lifecycle](https://learn.microsoft.com/en-us/lifecycle/products/microsoft-office-audit-and-control-management-server-2013)).
- Datarails found bank compliance sales "too big for us" ([Globes](https://en.globes.co.il/en/article-1001393344)).
- Planning vendors ship a real draft, submit, approve, apply flow (Oracle Essbase scenarios require every approver before changes overwrite the base ([Oracle](https://docs.oracle.com/en/database/other-databases/essbase/21/ugess/scenario-workflow.html))), but only after the data has left the workbook.

The editor gets history; the controller gets a gate. Nobody sells both to the same person.

### 4. Git framing, and builders building for people like themselves. (Confidence: medium-high that the framing hurt; low that "non-coders cannot build tools" is the cause)

*Found:*
- About 90% of xltrail's prospects were financial-services VBA developers, the small group who know both Excel and Git ([HN, 2018](https://news.ycombinator.com/item?id=17673937)).
- Version Story's co-founder wrote that git's learning curve is "a complete non-starter" for non-technical professionals, and that "replacing git's technical language with a visual one was our critical unlock" ([Version Story](https://theredline.versionstory.com/p/on-building-git-for-lawyers), November 2024; I confirmed the quote on the page).
- GitLaw now sells itself as an AI contract agent ([GitLaw](https://git.law/)).
- Lix's creator conceded in January 2026 that pitching "universal" version control invited comparisons with Office and SharePoint, and moved toward AI agents ([HN](https://news.ycombinator.com/item?id=46713387)).
- Microsoft itself ships diff, merge and pull requests for Power BI, for an audience it names as BI developers, ISVs and developer partners. Fabric's Git integration lists no Excel or Word files ([Power BI developer mode](https://learn.microsoft.com/en-gb/power-platform/release-plan/2023wave1/power-bi/power-bi-desktop-developer-mode), [Fabric](https://learn.microsoft.com/en-us/fabric/cicd/git-integration/intro-to-git-integration)).

So the platform owner knows how to build this, and has chosen to give it only to developers.

### 5. The formats make the diff expensive, and trust is slow to earn. (Confidence: medium; this explains slowness, not absence)

*Found:*
- Version Story's co-founder lists hundreds of edge cases, no standard algorithm for comparing tables, and 30+ minutes and 20+ GB of memory for 1,000-page documents.
- Ink & Switch found it hard to separate cells a person edited from cells that merely recalculated ([Patchwork](https://www.inkandswitch.com/patchwork/notebook/2024-version-control/)).
- Lix's creator says on-the-fly diffing "doesn't work" for xlsx at scale.
- Even Veeva's compare ignores tables, images and formatting, and shows nothing above 5,000 changes ([Veeva](https://platform.veevavault.help/en/gr/1804/)).

*Against:* one developer shipped a cell-level three-way merge in 2026 ([xlgit](https://pypi.org/project/xlgit/)), and this project's own POC did the same on a toy model. Difficulty raises the cost of entry and the time to earn trust. It is not why the product does not exist.

### 6. The platform and IT gatekeepers. (Confidence: medium)

- Banks allow add-ins "almost never", except from vetted vendors with a formal relationship ([WSO, 2020](https://www.wallstreetoasis.com/forum/investment-banking/do-banks-and-funds-allow-you-to-install-excel-add-ins)).
- Microsoft's 2025 to 2026 investment all goes into one live file plus history and AI explanation: Show Changes extended to a year in May 2025, and the Copilot change-history skill in August 2026 ([Excel blog](https://techcommunity.microsoft.com/blog/excelblog/copilot-in-excel-bringing-clarity-to-collaborative-workbooks/4552007)). No roadmap item for branching, version compare or approvals bound to a version was found.

This is a real headwind, but it is the same one Datarails and Macabacus overcame.

On "Microsoft absorbs it": no Microsoft statement about branching or review was found. The reading rests on what Microsoft did: it hid merge, retired its control server, gave Git only to Power BI developers, and built approvals that are not tied to a version. That is stronger than roadmap silence, but it is still inference. It cuts both ways: Microsoft is unlikely to ship end-user merge, and likely to keep absorbing "what changed".

**Dropped or demoted.** *Co-authoring made branching unnecessary* is folded into reason 1: it is the newest way of serialising work, not the cause, and in 2020 WSO users said most banks still ran decade-old Office ([WSO](https://www.wallstreetoasis.com/forum/investment-banking/investment-bank-switching-to-g-suite)). *One diff engine per format* is part of reason 5. *Regulation*: nothing new beyond the earlier report.

## Supply failure or missing demand? (tested)

The earlier report's weakest inference was its reason 2. The alternative reading is that emailed "v7_final" copies are hand-made branches: demand exists, and products failed to meet it. Three tests:

1. **Where non-coders were offered branch-and-merge, did they buy it?** Mostly not.
   - **Boardwalktech** has sold cell-level "branch into your own personal environment, then merge" for Excel for over a decade, and calls Velocity "the GitHub for Excel" ([Boardwalktech](https://www.boardwalktech.com/blog-boardwalk-velocity-the-github-for-excel)).
     - Revenue stayed between $4.3M and $6.5M from FY21 to FY24, then fell to $3.6M in the year to March 2026, with $140K of cash against $2.5M of debt ([FY26 results](https://investingnews.com/boardwalktech-reports-fourth-quarter-and-annual-fiscal-2026-financial-results/), [FY23](https://www.newswire.ca/news-releases/boardwalktech-reports-fourth-quarter-and-annual-fiscal-2023-financial-results-829896048.html)).
     - It missed its own FY24 guidance of $8.5M to $10M (snippet).
     - *Caveat:* Boardwalktech sold planning platforms to consumer-goods and supply-chain firms, not review to modellers, and never discloses customer counts.
   - **Synkronizer** has sold an Excel merge tool for €99, perpetual, for years, with no published user numbers ([Synkronizer](https://www.synkronizer.com/excel-compare-pricing)).
   - **Microsoft** shipped Merge Workbooks free to every Excel user for about twenty years, then hid it. It was crippled, though: copies had to come from a shared workbook.
   - *Reading:* merge was supplied, and it stayed small.
2. **Are the hand-made copies really branches?** Mostly no.
   - The "v7_final" chain is a linear history of turns, kept as files because the work crosses email, counterparties and offline laptops.
   - The evidence: turning comments up the hierarchy (WSO), lawyers' turns, naming conventions ([Canary Wharfian](https://forum.canarywharfian.co.uk/threads/microsoft-excel-the-engine-of-financial-models-and-ai-impact.626)), and a Tech Community poster asking only for revision numbering ([thread](https://techcommunity.microsoft.com/discussions/excelgeneral/revision-or-version-control-/3608337)). A 2017 study found spreadsheet versions surviving as near-duplicate files, with version control "rarely" used ([SpreadCluster](https://arxiv.org/abs/1704.08476)).
   - Where copies do diverge, the pen-holder pastes in contributors' separate sections (WSO "riders", snippet). That is a merge with no conflicts.
   - So the copies create a need for lineage and for reviewing what each contributor changed, not for conflict resolution.
3. **Is the review half now supplied, and is it selling?** Supply has jumped; sales are unknown.
   - Microsoft's add-in marketplace now lists at least six Excel add-ins offering version history and compare: Rockhopper, Provenance, ModelTrail, SheetTrack, SheetDelta and Qalyptus ([search](https://marketplace.microsoft.com/en-us/search/products?search=version+control&product=office%3Bexcel)).
   - Only Rockhopper shows any ratings (two), and one case study is the only public evidence of a paying customer.
   - Provenance claims diff, reviewer sign-off and checks that "hold the version" ([listing](https://marketplace.microsoft.com/en-us/product/wa200011433)). It sells itself as "verification", not version control.
   - G2 has no category for this, and neither xltrail nor Version Story has a G2 profile.
   - The Google Workspace Marketplace returned nothing relevant.

**Verdict on the alternative.**
- **For merge:** a demand failure (medium confidence).
- **For review: genuinely open.** Before 2025 the supply was developer-grade (xltrail), sold to compliance teams (Apparity, ClusterSeven) or locked in its own format (Workiva), so "nobody bought review" was never a fair test for modellers.
- **The test is running now** at Rockhopper, Provenance and SheetDelta. If they sell, the gap was supply; if they stall, it was demand. Their customer announcements over the next 12 months are the cheapest evidence the founder can watch.

**Hidden in-house tools, patents and non-English vendors** were searched too, with no counter-example; details are in Appendix E.

On the earlier "no budget line" reason: its three cases each have another explanation.
- Datarails' first product failed with end users before the bank sales-cycle problem arose.
- Layer's cause of death is unknown.
- xltrail had a Git interface.

Adding Boardwalktech, which is Excel-native, has no Git and sells to enterprises, strengthens the case against paying for merge, not against paying for review. Budgets demonstrably exist for adjacent things: legal comparison (Litera), control evidence (Workiva, about $1.04B), and model audit. The accurate claim is "no budget line for version control bought by its users", not "no budget".

## What has changed that could make it work now

1. **AI agents have created the parallel editor that humans avoided. This is the only strong "why now".**
   - The vendors advise working on a copy. Anthropic tells users to "start with a trusted copy of the workbook" before broad edits ([Claude in Excel](https://claude.com/docs/office-agents/excel)). Microsoft says Copilot "edits your workbook directly", with plan mode as the only pre-review ([Microsoft FAQ](https://support.microsoft.com/en-gb/office/frequently-asked-questions-about-agent-mode-in-excel-1cfd906d-40b4-46be-8e2d-65b893e28a02)).
   - A copy is a branch with no way back.
   - A November 2026 WSO thread from PE associates and VPs is the clearest practitioner evidence in this research ([WSO](https://www.wallstreetoasis.com/forum/private-equity/vibe-working-in-finance-with-ai-what-about-you)):
     - AI builds the analysis in minutes;
     - the agent makes judgement calls it does not flag;
     - one VP says checking an AI-built bottoms-up model "takes longer" than building it;
     - reviews must be "active".
   - This is the review problem, made worse, arriving at exactly the target users. It is a complaint, not a stated willingness to pay.
2. **Building is cheaper**, through open calculation engines (IronCalc: Apache-licensed, v0.7.1 in January 2026, NLnet-funded (snippet)), xlgit, Docxodus, and this project's POC. The same is true for everyone: at least five small vendors now pitch "GitHub for Excel/finance" (SheetDelta, Rockhopper, Symphony, xltrail, Boardwalk Velocity).
3. **Microsoft is validating "what changed" as a need while answering it after the fact.** That raises expectations of a readable diff, and makes diff alone a feature, not a product.
4. **Regulation:** no change. The US model-risk letter weakened in April 2026, and the UK and EU expectations predate this.

## The case against building this, as its best advocate would write it

"For thirty years people who know version control have looked at Excel and Word and seen something missing. Every attempt has hit the same wall: users don't merge, they take turns. Microsoft shipped merge in 1997 and hid it. It bought a spreadsheet change-control company in 2011 and let the product die. Datarails built change detection and nobody bought it. Layer raised $6.7M and was sold for parts. Boardwalktech has sold cell-level merge since 2014 and is a micro-cap. xltrail is still niche after a decade. Version Story survived only by dropping the Git framing and selling redlines to lawyers.

The review half is a commodity. Lawyers own Litera, bankers flip PowerPoint slides, and Microsoft gives every Copilot user a 365-day change log with an AI summary. The control half belongs to compliance buyers, with year-long sales cycles and incumbents (Apparity, ClusterSeven, Coherent) already installed.

AI agents don't change this. Each agent vendor will bundle approve-and-undo for its own edits, as Copilot, Claude and Tracelight already do. Microsoft can bind a SharePoint approval to a version in one release. You would be building a third-party layer on a format, editor and storage stack owned by one company, for users who don't want process, sold to a buyer who already has a tool. That is Abstract on Sketch, with Microsoft playing Figma, except Microsoft is already in the room."

## What would change my mind

- **Towards building:**
  - Ten or more of fifteen modeller interviews describing weekly same-model parallel edits, by humans or agents, that are reconciled by hand.
  - A firm paying more than $10k a year for review of agent edits.
  - SheetDelta or Rockhopper naming paying customers.
- **Against building:**
  - Microsoft announcing approvals bound to a specific version, or version compare, for Excel.
  - Interviews showing agent edits are reviewed adequately with Copilot's change history.

## What this means for positioning (only where it differs from the earlier report)

1. **Drop merge from the pitch entirely, not just "keep it invisible".** The evidence says humans avoid merging. The one parallel editor worth merging is an AI agent working on a copy. So the core object is "the agent's (or analyst's) proposed change, reviewed and approved before it lands". Human-human merge is a later feature.
2. **The idea is obvious to builders, so expect crowding.** Rockhopper (version compare, approvals attached to a version, AI checks, Techstars-backed, one named FP&A customer), Provenance (diff, sign-off and blocking checks for deal teams), ModelTrail and Symphony were all missed by the earlier report, and all are live. The differentiator cannot be "diff plus approval". It has to be three things together: approval bound to the exact change set, checks that block it, and neutrality across agents.
3. **For documents, regulated document control already sells version-bound approval.** Veeva, Ironclad's approval resets, SharePoint content approval and GitBook merge rules all exist. A Word product should not lead with "approval". Lead with lineage across emailed turns and agent redlines.

## Corrections to the earlier report

1. **Missed:** Boardwalktech has sold cell-level private-edit-then-merge for Excel since about 2014 ([2014 release](https://ir.boardwalktech.com/news-events/press-releases/detail/26/boardwalk-communicator-is-first-to-solve-the-collaboration)), and Symphony since 2026 at a self-serve $250 per team per month. "Nobody offers merge to non-coders" is false. "Nobody combines merge with approval" stands. Boardwalktech's revenue ($3.6M in FY26, down 25%) is the best available test of demand for merge.
   - **Also missed:** Provenance, ModelTrail and SheetTrack (2025–26 Microsoft marketplace add-ins).
   - **Also missed:** Workiva's spreadsheet features. "Blacklines" compare two revisions and skip formatting; task approval is not tied to a revision ([Workiva](https://support.workiva.com/hc/en-us/articles/360049223651-Create-and-view-spreadsheet-blacklines)). Workiva holds patents on "private drafting" of formula tables (granted 2025), with no shipped feature found (snippet).
2. **Rockhopper** was "unverified, change tracking with review flags". Its own site shows two-version compare with materiality flags, approvals attached to a version, AI checks, Excel and Sheets support, and a named customer ([Rockhopper](https://rockhopper.co/features/spreadsheet-version-control)).
3. **Apparity** was "post-change sign-off". Its In-Change flow is a pre-change gate on a working copy, though linear and replace-only (snippet).
4. **SheetDelta:** its add-in is now live on AppSource, and its site says a rule breach blocks sign-off, which is a check gating approval ([SheetDelta](https://sheetdelta.com)).
5. **"An approval scoped to a set of changes before merge exists in no product reviewed"** is too strong for documents. GitBook blocks merging until the required approvals are in ([merge rules](https://gitbook.com/docs/collaborate/merge-rules)). Veeva keeps the approved version live while a draft is edited ([Veeva](https://platform.veevavault.help/en/gr/1560/)). Neither works on native .docx with merge.
6. **"No founder post-mortem found":** there is first-hand testimony from Datarails (Cohen), Version Story (Bryan's essays), xltrail (Stiel's EuSpRIG talks), Lix and Ink & Switch. None exists for Abstract, Layer, Penflip, Draft or Kactus.
7. **Status:**
   - VersionXL is likely dormant: site 403, vendor blog post 404 (UNVERIFIED).
   - **Simul Docs has shut down.** Its app now shows a shutdown notice: "Simul has shutdown" ([app](https://app.simuldocs.com), read 2026-11-26). It is one more dead "Git for Word".
   - GitLaw's knowledge base still documents fork, pull request, approval and merge in its own editor (updated July 2026) ([GitLaw](https://git.law/knowledge-base/how-to-contribute-to-an-existing-doc-repository-on-gitlaw)).
   - Microsoft's MDS Excel add-in, with change sets and approval, was removed in SQL Server 2025: another retired attempt ([Microsoft Learn](https://learn.microsoft.com/en-us/sql/master-data-services/microsoft-excel-add-in/change-sets-and-approval-mds-add-in-for-excel)).
8. **"A model changes about 400 times per deal"** is now verified, but it is one real-estate analyst's aside about refreshing a deck, not a measurement ([WSO, 2020](https://www.wallstreetoasis.com/forum/off-topic/my-model-efficiencies-6-months-in)).

---

## Appendix A: close matches against the five-part checklist

Y = has it per its own documentation; P = partial; N = not found, or the vendor says no; ? = could not tell. "Paying customers" means named customers, revenue or a live checkout. Tags apply to the row's claims.

| Product | Draft | Semantic diff | Approval bound to diff | Merge with conflicts | Checks | Native file / non-coder | Paying-customer evidence | Status Nov 2026 | Sources | Tag |
|---|---|---|---|---|---|---|---|---|---|---|
| **Spreadsheets** | | | | | | | | | | |
| SheetDelta | P (gate off by default) | Y (per save) | P/Y (two-person, hashes both versions; voiding unstated) | P (claimed "Combine"; own page contradicts) | Y (rule blocks sign-off) | .xlsx via SharePoint / yes | None named; intended $29–$49 per user per month; no checkout | Closed beta; free add-in on AppSource | [site](https://sheetdelta.com), [pricing](https://sheetdelta.com/pricing), [combine](https://sheetdelta.com/combine-assurance) | verified (claims, untested) |
| Symphony (Boardwalktech) | Y (private until Submit) | P (change log with old and new values, point-in-time compare) | N | Y (different cells auto-merge; same cell → person picks) | N | Excel add-in, data in vendor DB / yes | $250 per team per month self-serve; logos are company-wide; not mentioned in parent's FY26 results; parent revenue $3.6M FY26 | Live, pages May–Sep 2026 | [home](https://symphony.boardwalktech.com/), [transactions](https://symphony.boardwalktech.com/transactions) | verified |
| Boardwalk Velocity | P ("branch" = Refresh) | P (cell-level tracking) | N | P ("Submit" = merge; conflicts undescribed) | N | Excel front-end on DB / business users | Listed company; named enterprise portals | Live | [blog](https://www.boardwalktech.com/blog-boardwalk-velocity-the-github-for-excel) | verified (mechanics UNVERIFIED) |
| Rockhopper | N | Y (two-version compare, materiality flags) | P/Y (approvals attach to version; voiding unstated) | N | P (AI review; gating unstated) | Excel and Sheets / yes | One named customer (Howard Hughes FP&A); quote-only; ~$120K raised (snippet) | Live | [site](https://rockhopper.co/), [features](https://rockhopper.co/features/spreadsheet-version-control), [AI review](https://rockhopper.co/features/ai-review) | verified; funding snippet |
| Provenance (ProvenanceXL) | P (named versions; "never overwrite a teammate") | Y (cell, structural and downstream impact) | P/Y (routes changes to reviewers for sign-off; binding unstated) | N | Y (deterministic checker "holds the version" until resolved) | Excel and PowerPoint add-in / deal teams | Enterprise licence only; pilot offer; SOC 2 "in progress"; no named customers | Live listing | [Marketplace](https://marketplace.microsoft.com/en-us/product/wa200011433), [site](https://www.provenancexl.com/) | verified (vendor claims) |
| ModelTrail | N | Y (every save becomes a diff, with downstream impact) | N | N | N | Excel add-in / modellers | Free; paid tiers raise limits only | Live listing | [Marketplace](https://marketplace.microsoft.com/en-us/product/WA200012457) | verified (vendor claims) |
| Workiva spreadsheets | N | P (blackline between two revisions; skips formatting) | P (task approve or return; not bound to a revision) | N | ? | Own cloud format / reporting teams | ~$1.04B 2026 revenue guidance | Live | [blacklines](https://support.workiva.com/hc/en-us/articles/360049223651-Create-and-view-spreadsheet-blacklines), [tasks](https://support.workiva.com/hc/en-us/articles/7052455110036-Approve-or-return-a-task) | verified |
| Apparity In-Change | Y (working copy) | Y (change log vs last approved) | P (review then promote) | N (replace) | ? | .xlsx / risk teams | Bank customers (earlier report) | Live | [help](https://apparity.zendesk.com/hc/en-us/articles/360034136772-Version-History-In-Change-View) | snippet |
| Coherent Control | N | P (formula-level history) | P (maker-checker; minor changes auto-approve) | N | ? | Add-in / yes | 150+ customers company-wide | Live | [Coherent](https://www.coherent.global/platform/control) | verified |
| xltrail | P (Git branches) | Y | N (left to Git host) | N (says it cannot) | N | .xlsx / Git users | $35 per user per month | Live | [integrations](https://www.xltrail.com/integrations) | verified (earlier report) |
| xlgit | Y (Git) | Y | N | Y (three-way cell merge, conflicts sheet) | N | .xlsx / developers | None; open source | 0.1.1 beta, Sep 2026 | [PyPI](https://pypi.org/project/xlgit/) | verified |
| xlsx-review | N | Y (formula diff) | N | N | Y (CI exit code) | .xlsx / developers | None; 0 stars | Early | [GitHub](https://github.com/Keremozdemirra/xlsx-review) | verified |
| Tracelight | N | P (its agent's edits) | P (approve or undo its own agent) | N | P | Add-in / yes | $3.6M seed | Live | [docs](https://www.tracelight.ai/docs/model-review) | verified (earlier); 2026 platform snippet |
| Copilot in Excel | N (vendor advice: none; Anthropic advises a copy) | P (change-history skill) | P (plan mode, Copilot edits only) | N | N | .xlsx / yes | Bundled | GA Aug 2026 | [Excel blog](https://techcommunity.microsoft.com/blog/excelblog/copilot-in-excel-bringing-clarity-to-collaborative-workbooks/4552007), [FAQ](https://support.microsoft.com/en-gb/office/frequently-asked-questions-about-agent-mode-in-excel-1cfd906d-40b4-46be-8e2d-65b893e28a02) | verified |
| Layer (dead) | P (shared ranges) | P | Y (owner accepts inputs) | P (consolidation) | N | Excel and Sheets / yes | $6.7M raised | Discontinued Aug 2023 | [Sheetgo](https://www.sheetgo.com/?p=43236) | verified |
| Lucanet xP&A "Propose changes" | Y (private proposal) | Y (list of cell changes) | Y (approve or reject per cell, row or model; only approved applied) | P (submission order; later wins on overlap) | N (access check only) | Own planning models / planners | Lucanet customer base | Live, doc updated Nov 2026 | [Lucanet](https://support.lucanet.com/en/documentation/xp-a---extended-planning-and-analysis/working-with-models/propose-changes-to-model) | verified |
| Suture | Y | Y (structural, .docx/.xlsx/.pptx) | N | Y | N | Native files / developers (CLI) | $9–$29 per user per month hosted; 3 stars | 2026 | [GitHub](https://github.com/WyattAu/suture) | verified |
| Oracle Essbase scenarios | Y (sandbox) | N | Y (all approvers before Apply) | P (overwrite) | N | Cube data via Excel / planners | Oracle base | Live | [Oracle](https://docs.oracle.com/en/database/other-databases/essbase/21/ugess/scenario-workflow.html) | verified |
| Workday Adaptive scenarios | Y | N | N | P (merges values and formulas; no conflict handling) | N | Own model / planners | Workday base | Live | [Workday](https://doc.workday.com/adaptive-planning/en-us/workday-adaptive-planning-documentation/scenarios/merge-personal-scenarios-into-base-versions.html) | verified |
| Microsoft MDS Excel add-in | Y (change sets) | ? | P (submit for approval) | N | P | Master data / data stewards | n/a | Removed in SQL Server 2025 | [Microsoft Learn](https://learn.microsoft.com/en-us/sql/master-data-services/microsoft-excel-add-in/change-sets-and-approval-mds-add-in-for-excel) | verified |
| Grist | Y (work on a copy) | P (compare to original) | N | N (replace original) | N | Own format / yes | Commercial plans | Live | [Grist](https://support.getgrist.com/copying-docs/) | verified |
| Airtable sandbox | Y (structure only) | P | N | N (apply overwrites) | N | Own format / builders | Paid tiers | GA | [Airtable](https://support.airtable.com/docs/app-sandbox-in-airtable) | verified |
| Smartsheet approvals | N | N | P (row approval; edits already live) | N | N | Own format / yes | Paid | Live | [Smartsheet](https://help.smartsheet.com/articles/2479276-request-approval-from-stakeholders) | snippet |
| VersionXL | claimed | claimed | ? | claimed | ? | Add-in | None found | Likely dormant | [VersionXL](https://versionxl.com/) | UNVERIFIED |
| **Documents** | | | | | | | | | | |
| Veeva Vault QualityDocs | Y (draft = new minor version; original unchanged) | P (text only; no tables or formatting; >5,000 changes not shown) | P/Y (e-signature per version; mid-workflow voiding UNVERIFIED) | N | Y (entry criteria block state changes) | .docx via Microsoft 365 / QA and regulatory staff | Large vendor; customers not checked | Live | [drafts](https://platform.veevavault.help/en/gr/1560/), [compare](https://platform.veevavault.help/en/gr/1804/) | verified |
| GitBook change requests | Y | Y | P (merge rules require approvals; reset unstated) | Y (conflicts flagged; pick a version or edit) | P (AI review "coming soon") | Own format / docs teams | Commercial SaaS | Live | [change requests](https://gitbook.com/docs/collaborate/change-requests), [merge rules](https://gitbook.com/docs/collaborate/merge-rules) | verified |
| Version Story | N | Y | N | Y (base + 2–10 revisions, conflicts flagged) | N | .docx / lawyers | Logos incl. Dentons, Addleshaw Goddard | Live; Claude connector | [merge API](https://www.versionstory.com/developers/rest/merge), [site](https://www.versionstory.com) | verified |
| Klause | Y (per-reviewer workspaces) | P | N | P ("Git-style merging"; conflict UI not described on home page) | N | Import/export of Word / legal | None; £599–£799 per month list | Live | [Klause](https://klause.io) | verified |
| GitLaw | Y (fork) | ? | P (maintainer approves PR) | P (conflicts undocumented) | N | Own editor / SMBs | Claims 5,000+ businesses | Re-pitched as AI agent | [KB](https://git.law/knowledge-base/how-to-contribute-to-an-existing-doc-repository-on-gitlaw), [home](https://git.law/) | verified (vendor claims) |
| Ironclad | P (workflow draft) | Y (redline) | Y (approvals reset on edit by default) | N | P (conditional approvals) | .docx via add-in / in-house legal | $200M+ ARR (earlier report) | Live | [approval resets](https://support.ironcladapp.com/hc/en-us/articles/40675997675031-Configure-Approval-Resets-in-Workflow-Designer) | verified |
| Google Drive approvals | N | P | Y (reset and lock by default; optional no-reset since June 2026) | N | N | Google formats; .docx not confirmed / yes | Workspace tiers | Live | [Google](https://support.google.com/drive/answer/9387535) | verified |
| SharePoint content approval / library approvals | P (minor drafts) | N | P/Y (edit → pending; library approvals cancelled by edits) | N | N | .docx, .xlsx / yes | Bundled | Live | [Microsoft Learn](https://learn.microsoft.com/en-us/sharepoint/governance/versioning-content-approval-and-check-out-planning), [MC912181](https://mc.merill.net/message/MC912181) | verified |
| Comala (Confluence) | P | P | Y if "Reset" set (off by default) | N | P | Confluence pages / yes | 5,888 installs | Live | [marketplace](https://marketplace.atlassian.com/apps/142/comala-document-management) | verified |
| Hubble (Japan) | N | Y | N | N | P (AI risk checks) | .docx / lawyers | Logo list | Live | [Hubble](https://hubble-docs.com/) | verified |
| Propylon drafting | P | ? | ? | N | Y (integrity checks) | Word add-in / legislative drafters | Named legislatures | Live | [Propylon](https://propylon.com/drafting/) | verified |
| Simul Docs | (was) auto-branch | (was) Y | N | (was) merge to tracked changes | N | .docx / small teams | None | **Shut down**: app shows "Simul has shutdown" | [app](https://app.simuldocs.com) | verified |
| Word Compare, Combine, Copilot, Legal Agent | N | Y (redline) | N | P (pairwise Combine, no conflict logic) | N | .docx / yes | Bundled | Legal Agent preview Apr 2026 | [Word Copilot](https://techcommunity.microsoft.com/blog/microsoft365copilotblog/copilot-in-word-new-capabilities-for-document-workflows/4508974), [Legal Agent](https://techcommunity.microsoft.com/blog/microsoft365copilotblog/word-legal-agent-in-frontier/4516218) | verified |
| Litera Compare / Review | N | Y | N | P (Review: many-to-one, snippet) | N | .docx / lawyers | 72% of firms (Litera on ILTA) | Dominant | [Litera Review](https://www.litera.com/products/litera-review) | verified / snippet |

## Appendix B: Microsoft's record on merge and review

| Year | What | Built / hidden / retired | Stated reason | Source | Tag |
|---|---|---|---|---|---|
| 1997 | Excel Share Workbook, Track Changes, Merge Workbooks | Built | Multi-user editing, merge copies | [MSDN archive](https://techshelps.github.io/MSDN/OFFICE97/orkhtml/012.htm) | verified |
| ≤2003 | Word Compare and Merge, Legal Blackline | Built | Legal comparison | [Office 2003 docs](https://learn.microsoft.com/en-us/previous-versions/office/developer/office-2003/aa212743(v=office.11)) | verified |
| 2011 | Bought Prodiance → Inquire, Spreadsheet Compare, ACM Server (2013) | Built | Spreadsheet control and risk | [RCP](https://rcpmag.com/Articles/2011/06/08/Microsoft-Buys-Gold-Certified-Partner-Prodiance.aspx) | verified |
| ~2017 | Shared Workbooks and Merge removed from ribbon | Hidden | Co-authoring "much easier and better" | [Support](https://support.microsoft.com/en-us/office/what-happened-to-shared-workbooks-150fc205-990a-4763-82f1-6c259303fe05) | verified (year UNVERIFIED) |
| 2021-04 | Show Changes (web), 60 days | Built | "Safety net" for sharing edit access | [Excel blog](https://techcommunity.microsoft.com/blog/excelblog/collaborate-with-confidence-introducing-show-changes-for-excel-on-the-web/2279187) | verified by research pass; my re-fetch hit a sign-in redirect |
| 2023-06 | Power BI developer mode and Fabric Git: diff, merge, pull requests | Built | For BI developers, ISVs and partners | [release plan](https://learn.microsoft.com/en-gb/power-platform/release-plan/2023wave1/power-bi/power-bi-desktop-developer-mode) | verified |
| 2023-10 | ACM Server extended support ends | Retired | None; no successor | [lifecycle](https://learn.microsoft.com/en-us/lifecycle/products/microsoft-office-audit-and-control-management-server-2013) | verified |
| 2025-03/04 | Approvals in document libraries; edits cancel approval | Built | Governance | [MC912181](https://mc.merill.net/message/MC912181) | verified |
| 2025-05 | Show Changes to one year | Extended | "Significant expansion" | [Excel blog](https://techcommunity.microsoft.com/blog/excelblog/whats-new-in-excel-may-2025/4410861) | verified |
| 2026-04 | Copilot in Word edits as tracked changes; Excel plan mode; Word Legal Agent | Built | Auditability; review before AI edits | [Word](https://techcommunity.microsoft.com/blog/microsoft365copilotblog/copilot-in-word-new-capabilities-for-document-workflows/4508974), [Excel](https://techcommunity.microsoft.com/blog/excelblog/whats-new-in-excel-april-2026/4502696) | verified |
| 2026-08 | Copilot change-history skill | Built | "What changed?" without comparing versions | [Excel blog](https://techcommunity.microsoft.com/blog/excelblog/copilot-in-excel-bringing-clarity-to-collaborative-workbooks/4552007) | verified |

No Microsoft statement was found saying the Excel or Word teams considered and rejected branching. The pattern is the evidence: Microsoft has paid for this need repeatedly, then pushed it into compliance niches or developer tooling, or answered it after the fact.

## Appendix C: practitioner evidence, kept in two buckets

**Pain (people complain):**
- **Serial review churn and "v1000_final_final"** ([WSO, Oct 2026](https://www.wallstreetoasis.com/forum/investment-banking/why-do-we-turn-comments)).
- **Hand-made diffs** ([WSO, 2022](https://www.wallstreetoasis.com/forum/investment-banking/how-to-review-excel-models-for-errors)).
- **Reviewing AI-built models** ([WSO, Nov 2026](https://www.wallstreetoasis.com/forum/private-equity/vibe-working-in-finance-with-ai-what-about-you)).
- **Lost co-authoring changes** ([Tech Community, 2026](https://techcommunity.microsoft.com/discussions/excelgeneral/sharepoint-save-nightmare/4556741), [2017](https://techcommunity.microsoft.com/discussions/microsoft-365/changes-lost-excel--o365--sharepoint-online/95566)).
- **Actuaries unsure which file is current**, proposing Git with pull requests ([SOA, Feb 2026](https://www.soa.org/communities/emerging-topics/newsletter-articles/2026/february/2026-02-et-cody/), [Actuaries Institute, 2019](https://www.actuaries.asn.au/research-analysis/analytics-snippet-version-control-because-the-recycle-bin-doesn-t-count)).
- **Lawyers sending the wrong redline:** Fishbowl, four threads (snippet).
- **Counterparties sending PDFs** ([Above the Law, Feb 2026](https://abovethelaw.com/2026/02/lawyers-should-circulate-word-versions-of-documents-to-be-negotiated/)).

**Would pay or change how they work:**
- None found for Excel review or merge.
- Lawyers already pay for comparison (Litera, 72% of firms).
- Actuarial leaders promote Git, which shows advocacy, not adoption.

**Would not:**
- One file and take turns (ICAEW (snippet); WSO "riders" (snippet); [Canary Wharfian](https://forum.canarywharfian.co.uk/threads/microsoft-excel-the-engine-of-financial-models-and-ai-impact.626)).
- SharePoint history is the accepted answer ([Tech Community](https://techcommunity.microsoft.com/discussions/excelgeneral/revision-or-version-control-/3608337)).
- Git is too hard (SOA; Actuaries Institute).
- IT blocks add-ins ([WSO](https://www.wallstreetoasis.com/forum/investment-banking/do-banks-and-funds-allow-you-to-install-excel-add-ins)).
- Track changes is easier ([Fishbowl](https://www.fishbowlapp.com/post/need-a-temperature-check-who-here-uses-track-changes-in-word-vs-just-running-a-redline-using-a-software-program-i-had-never)).

## Appendix D: assumptions and what could not be verified

**Assumptions.**
- "Successful" means a product with evident paying customers at more than utility scale.
- "Non-coder" excludes anything that needs Git or a command line.
- Planning cubes and own-format tools count as analogues, not matches.

**Not verified:**
- Symphony subscriber numbers, and whether it merges formulas or only values.
- Whether Rockhopper, SheetDelta, Veeva or GitBook void an approval when content changes mid-review.
- Apparity's In-Change details (help pages refused the fetch).
- Any Reddit content.
- Microsoft feedback-portal vote counts.
- Any interview with an Excel or Word product leader.
- Abstract's sunset dates and reasons (snippet only).
- How often modellers really edit in parallel, which no source measures. It remains the single most decision-relevant unknown.

**Not searched or not reachable:** spreadsheet suggestion-mode add-ons; WPS, Tencent Docs and DingTalk help centres; iManage and NetDocuments 2026 features; Felienne Hermans' work; the FAST, ICAEW and SMART standards' text on version control. Google Patents throttled after about ten queries, so the Workiva branching and Microsoft patent claims were not read in full. The KPMG and PwC tool pages, eusprig.org, bank job pages, Capterra and Abstract's own site were also out of reach. Boardwalktech customer counts are not disclosed.

## Appendix E: in-house tools, patents, non-English vendors and 2026 long tail

**Hidden in-house tools, patents and non-English vendors.** No counter-example turned up.
- **Banks and the Big Four:** an assignee search across nine large banks found no relevant patents. Big Four model-review tools (KPMG's in-house Model Review Tool, PwC Model Analyser, Operis OAK) are analysers, not workflows (snippet). Bank job posts describe spreadsheet inventories and control testing, not an internal draft-approve-merge tool.
- **Patents are held by vendors, not by banks:**
  - Apparity holds a 2019 US patent on capturing cell-level changes in native Excel and merging a chosen subset ([US10503822B1](https://patents.google.com/patent/US10503822B1/en)). It is active until about 2033, so anyone building this has a freedom-to-operate question for counsel.
  - Workiva holds "private drafting" and "document branching" patents for its own format ([US12585867B2](https://patents.google.com/patent/US12585867B2/en), granted March 2026).
  - Microsoft has a patent describing a private workbook copy with accept or reject and a merge back (description only, snippet-level reading).
  - None of these maps to a shipped feature found.
- **Non-English sweep** (German, French, Dutch, Spanish, Italian, Nordic, Japanese, Korean, Chinese): the closest find is **Lucanet xP&A "Propose changes to model"** (Germany, November 2026). It has private draft proposals, per-cell approve or reject, and applies only approved changes, but on Lucanet's own planning models and with last-write-wins on overlaps ([Lucanet](https://support.lucanet.com/en/documentation/xp-a---extended-planning-and-analysis/working-with-models/propose-changes-to-model)). That is the cleanest "pull request for model cells" found, and it sits with Essbase and Adaptive: real, once the data has left Excel.
- **Developer-grade 2026 tools:** Suture branches, diffs and merges native .docx and .xlsx without any review, and has 3 GitHub stars ([Suture](https://github.com/WyattAu/suture)). FormulaFence diffs .xlsx and fails a build ([GitHub](https://github.com/SybilGambleyyu/formulafence)). Both are for coders.
- **Google Docs** now compares uploaded .docx files directly (November 2026) ([Workspace Updates](https://workspaceupdates.googleblog.com/2026/11/review-edits-across-microsoft-word-docx-and-Google-Docs-files.html)). That is one more platform absorbing diff.


