/**
 * Seeds two more workspaces so the demo looks like a firm with several deals,
 * and so every kind of spreadsheet change can be clicked straight into:
 *
 *   Bayview Medical Portfolio  a 3,500-formula, 12-sheet acquisition model with
 *                              merged and open change requests covering inputs,
 *                              formulas (single and runs), typed-over formulas,
 *                              formatting, rows, columns and sheets, one
 *                              "everything at once" request and one that
 *                              conflicts with Main on a formula and on a
 *                              deleted-versus-edited row.
 *   Fund II Asset Management   a budget-versus-actuals workbook of another shape.
 *
 * Every version is built from code (scripts/lib/bayview.ts, fund.ts) from the
 * scenarios in scripts/lib/scenarios.ts.
 */
import type { Workflow } from '../src/server/workflow';
import { baseConfig, buildBayview, type BayviewConfig } from './lib/bayview';
import { baseFundConfig, buildFund, type FundConfig } from './lib/fund';
import { bayview as B, fund as F } from './lib/scenarios';

export const BAYVIEW_MODEL = 'Bayview Portfolio Model.xlsx';
export const FUND_BOOK = 'Fund II 2026 Budget vs Actuals.xlsx';

const cell = (sheet: string, addr: string) => {
  const m = /^([A-Z]+)(\d+)$/.exec(addr)!;
  return { sheet, addr, r: +m[2], c: m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) };
};

export async function seedPortfolio(wf: Workflow, at: (iso: string) => void) {
  // ================================================================== Bayview
  at('2026-10-26T09:00:00-07:00');
  const ws = wf.createWorkspace(
    'Bayview Medical Portfolio',
    'Three medical office buildings, 164,000 SF, in San Francisco and Roseville. Underwriting model approved at IC on 27 October; closing March 2027.',
    { requiredApprovals: 1, requireChecks: true },
  );
  const v1 = baseConfig();
  const file = await wf.addFile(ws.id, BAYVIEW_MODEL, await buildBayview(v1), 'priya', 'Underwriting model as presented to the investment committee');
  for (const [label, r] of [['Levered IRR', 20], ['Unlevered IRR', 21], ['Equity multiple', 22], ['Year-1 NOI', 11], ['Going-in cap rate', 12], ['Minimum debt service coverage', 17]] as const) {
    await wf.addKeyOutput(file.id, { label, sheet: 'Summary', r, c: 2 }, 'priya');
  }
  at('2026-10-27T17:30:00-07:00');
  wf.lockVersion(wf.file(file.id).main_version_id, 'IC memo (27 Oct)', 'elena');

  const version = (draftId: number, cfg: BayviewConfig, message: string, actor: string) =>
    buildBayview(cfg).then((buf) => wf.addDraftVersion(draftId, buf, message, actor, 'upload', BAYVIEW_MODEL));

  // the lender work starts from the IC version and is only shared weeks later (it will conflict)
  at('2026-10-28T10:00:00-07:00');
  const dLender = wf.startDraft(file.id, 'Pacific Western term sheet', 'marcus');

  // ------------------------------------------------ #1 merged: rows inserted and deleted, inputs
  at('2026-11-02T10:00:00-08:00');
  let d = wf.startDraft(file.id, 'March estoppels', 'priya');
  const m1 = B.estoppels(v1);
  at('2026-11-02T15:40:00-08:00');
  await version(d.id, m1, 'Estoppel certificates: three new leases, two move-outs, four rent corrections', 'priya');
  at('2026-11-02T15:45:00-08:00');
  let cr = await wf.openChangeRequest(d.id, 'Rent roll from estoppels: 3 new leases, 2 move-outs, 4 rent corrections',
    'Updates the rent roll to the signed estoppel certificates. New leases: Bayview Vascular Institute (BMP 215), Sutter Creek Dialysis (SCM 125), Marina Spine Center (MHC 135). Move-outs: Sea Cliff Audiology and Pine Street Lab Services (both gave notice). Four rents corrected to the estoppel figures.',
    ['elena'], 'priya');
  at('2026-11-03T09:10:00-08:00');
  let c = wf.addComment(cr.id, 'Pine Street Lab told Marcus they might renew. Are we sure they are leaving?', null, null, 'elena');
  at('2026-11-03T09:25:00-08:00');
  wf.addComment(cr.id, 'Their estoppel says the lease ends at closing and they delivered a move-out notice. Removing them.', null, c.id, 'priya');
  at('2026-11-03T09:40:00-08:00');
  await wf.review(cr.id, 'approved', 'Ties to the estoppels.', 'elena');
  await wf.merge(cr.id, {}, 'elena');

  // ------------------------------------------------ #2 merged: sheet removed, sheet renamed
  at('2026-11-05T11:00:00-08:00');
  d = wf.startDraft(file.id, 'Tidy for lenders', 'marcus');
  const m2 = B.tidy(m1);
  at('2026-11-05T11:20:00-08:00');
  await version(d.id, m2, 'Removed the broker comps sheet; Capex renamed to Capital Plan', 'marcus');
  cr = await wf.openChangeRequest(d.id, 'Lender package clean-up: remove Sale Comps, rename Capex to Capital Plan',
    'The lenders asked for the model without the broker’s comps (confidential) and with the capital sheet named the way the PCA report names it. No numbers change.',
    ['elena'], 'marcus');
  at('2026-11-05T13:00:00-08:00');
  await wf.review(cr.id, 'approved', 'No value changes, as described.', 'elena');
  await wf.merge(cr.id, {}, 'marcus');

  // ------------------------------------------------ #3 merged: rows inserted on Assumptions, a 120-cell formula run, loan sizing formula
  at('2026-11-09T09:30:00-08:00');
  d = wf.startDraft(file.id, 'Floating-rate debt', 'priya');
  const m3 = B.floating(m2);
  at('2026-11-09T14:10:00-08:00');
  await version(d.id, m3, 'Floating rate (SOFR + 2.25%, 4.50% cap), DSCR-constrained loan sizing', 'priya');
  cr = await wf.openChangeRequest(d.id, 'Debt: Bank of the West floating-rate quote, DSCR-constrained sizing',
    'Bank of the West quoted SOFR + 2.25% with a 4.50% SOFR cap. Adds the SOFR, spread and cap inputs, switches monthly interest to the floating formula, and sizes the loan at the lower of 60% LTV and a 1.30x DSCR. Underwriting rate for the amortizing payment moves to 6.00%.',
    ['elena'], 'priya');
  at('2026-11-10T08:50:00-08:00');
  c = wf.addComment(cr.id, 'Is the cap strike applied to SOFR only, before the spread?', cell('Debt', 'D6'), null, 'elena');
  at('2026-11-10T09:05:00-08:00');
  wf.addComment(cr.id, 'Yes: MIN(SOFR, strike) + spread, as in the term sheet.', null, c.id, 'priya');
  wf.resolveComment(c.id, true, 'elena');
  at('2026-11-10T09:15:00-08:00');
  await wf.review(cr.id, 'approved', '', 'elena');
  await wf.merge(cr.id, {}, 'elena');

  at('2026-11-11T09:00:00-08:00');
  wf.updateWorkspaceSettings(ws.id, { impactBps: 75, impactApprover: 'sarah' });
  wf.event('workspace.rules_changed', 'elena', { workspace: ws.id }, { text: 'A move of more than 75 bps in a percentage key output now needs approval from Sarah Whitfield (Managing Partner).' });

  // ================================================== open change requests, all from Main v4
  // #4 formula run across 120 months + two rows inserted on Annual CF
  at('2026-11-12T10:00:00-08:00');
  d = wf.startDraft(file.id, 'Broker growth schedule', 'priya');
  at('2026-11-12T11:30:00-08:00');
  await version(d.id, B.growthSchedule(m3), 'Rent growth from the broker’s year-by-year schedule', 'priya');
  cr = await wf.openChangeRequest(d.id, 'Rent growth: use the broker’s year-by-year schedule (formula changed across 120 months)',
    'Replaces the flat 3.0% rent growth with the broker’s schedule (4.0% in year 2 tapering to 2.75%). Adds two rows to the annual cash flow (the schedule and a rent index) and changes the gross potential rent formula in all 120 monthly columns to read the index.',
    ['elena'], 'priya');
  at('2026-11-12T15:20:00-08:00');
  c = wf.addComment(cr.id, '4.0% in year 2 is above what CBRE shows for Bay Area medical office. Can we see 3.5%?', cell('Annual CF', 'C5'), null, 'elena');
  at('2026-11-12T15:45:00-08:00');
  wf.addComment(cr.id, 'The broker’s number reflects the two below-market renewals in 2028. I can add a downside case.', null, c.id, 'priya');

  // #5 one formula changed
  at('2026-11-13T09:00:00-08:00');
  d = wf.startDraft(file.id, 'Exit value fix', 'marcus');
  at('2026-11-13T09:25:00-08:00');
  await version(d.id, B.exitFix(m3), 'Exit value on forward NOI', 'marcus');
  cr = await wf.openChangeRequest(d.id, 'Fix exit value: capitalise forward (year 11) NOI, not year 10',
    'The sale price capitalised trailing year-10 NOI. Market convention (and the IC memo text) is forward NOI, so one formula changes: gross sale price = year-10 NOI × (1 + rent growth) / exit cap.',
    ['elena'], 'marcus');
  at('2026-11-13T11:00:00-08:00');
  await wf.review(cr.id, 'approved', 'Good catch. Forward NOI is what the buyers will underwrite.', 'elena');

  // #6 typed numbers over formulas
  at('2026-11-16T10:00:00-08:00');
  d = wf.startDraft(file.id, 'Property manager opex budget', 'priya');
  at('2026-11-16T10:40:00-08:00');
  await version(d.id, B.hardcodeOpex(m3), 'Pasted the 2027 opex budget from Bayview Property Management; fee to 2.75%', 'priya');
  cr = await wf.openChangeRequest(d.id, 'Use the property manager’s 2027 opex budget (typed over the monthly formulas)',
    'Bayview Property Management sent their 2027 operating budget. I pasted the monthly totals over months 1–12 of operating expenses and lowered the management fee to the 2.75% in their proposal.',
    ['elena'], 'priya');
  at('2026-11-16T14:30:00-08:00');
  await wf.review(cr.id, 'changes_requested', 'Please don’t paste values over the opex formulas: put the budget on its own row and reference it, otherwise the expense growth and the per-SF assumptions stop flowing through.', 'elena');

  // #7 formatting only
  at('2026-11-17T09:30:00-08:00');
  d = wf.startDraft(file.id, 'IC deck formatting', 'marcus');
  at('2026-11-17T10:00:00-08:00');
  await version(d.id, B.formatting(m3), 'Formatting for the IC deck', 'marcus');
  cr = await wf.openChangeRequest(d.id, 'Formatting only: IRRs to two decimals, highlight headline returns',
    'Presentation changes for the IC deck: IRRs shown to two decimals, the headline returns highlighted on the summary, a navy year header on the annual cash flow and a shaded rent roll total. No values or formulas change.',
    ['elena'], 'marcus');
  at('2026-11-17T11:15:00-08:00');
  await wf.review(cr.id, 'approved', '', 'elena');

  // #8 column inserted and column deleted
  at('2026-11-18T09:00:00-08:00');
  d = wf.startDraft(file.id, 'Rent roll credit column', 'priya');
  at('2026-11-18T09:50:00-08:00');
  await version(d.id, B.creditColumn(m3), 'Credit rating column added; recovery type column removed', 'priya');
  cr = await wf.openChangeRequest(d.id, 'Rent roll: add a credit rating column, remove the recovery type column',
    'The lender’s credit memo wants a rating for each tenant, so the rent roll gets a “Credit rating” column after the tenant name. The recovery type column moves to the lease abstract file and is removed here. All formulas on the sheet shift with the columns; none of them change.',
    ['marcus'], 'priya');
  at('2026-11-18T13:10:00-08:00');
  c = wf.addComment(cr.id, 'Where do the ratings come from?', cell('Rent Roll', 'B5'), null, 'marcus');
  at('2026-11-18T13:30:00-08:00');
  wf.addComment(cr.id, 'Moody’s for the health-system tenants, otherwise the lender’s internal score. Source list is in the credit memo appendix.', null, c.id, 'priya');

  // #9 sheet added (and a summary row that reads from it)
  at('2026-11-19T09:00:00-08:00');
  d = wf.startDraft(file.id, 'Lease expiration schedule', 'marcus');
  at('2026-11-19T10:10:00-08:00');
  await version(d.id, B.expirations(m3), 'New lease expiration sheet; rollover on the summary', 'marcus');
  cr = await wf.openChangeRequest(d.id, 'Add a lease expiration schedule (new sheet) and show 2027–2029 rollover on the summary',
    'Adds a “Lease Expirations” sheet built from the rent roll (leases, SF and rent expiring each year, cumulative share) and a summary row with the share of rent rolling in the first three years, which IC asked about.',
    ['elena'], 'marcus');

  // #10 started from the IC version: conflicts with Main on a formula, a deleted row and an input
  at('2026-11-19T14:00:00-08:00');
  await version(dLender.id, B.lenderTermSheet(v1), 'Pacific Western terms: debt-yield sizing, 5.95%; Pine Street renewal; roof budget per PCA', 'marcus');
  at('2026-11-19T14:10:00-08:00');
  cr = await wf.openChangeRequest(dLender.id, 'Pacific Western term sheet: debt-yield sizing at 5.95%; Pine Street Lab renewal',
    'Started from the IC version. Pacific Western sizes the loan on a 9.0% debt yield (capped at 60% LTV) at a 5.95% fixed rate. Also picks up Pine Street Lab’s renewal at $38.50/SF, which I negotiated last week, and the higher roof budget from the property condition report.',
    ['elena'], 'marcus');
  at('2026-11-20T09:30:00-08:00');
  wf.addComment(cr.id, 'Main has moved a lot since 27 October: Bank of the West sizing went in, and Pine Street Lab was removed per their estoppel. Merging this needs decisions on both.', null, null, 'elena');
  await wf.review(cr.id, 'approved', 'Approved as a lender alternative; resolve the conflicts with Main when merging.', 'elena');

  // #11 every kind at once
  at('2026-11-23T10:00:00-08:00');
  d = wf.startDraft(file.id, 'IC refresh: every kind of change', 'priya');
  at('2026-11-23T12:30:00-08:00');
  await version(d.id, B.everything(m3), 'IC refresh: inputs, formulas, a typed number, formatting, rows, columns and sheets', 'priya');
  cr = await wf.openChangeRequest(d.id, 'Every kind of change in one request: IC refresh (inputs, formulas, rows, columns, sheets)',
    'One request that shows every kind of change side by side. Inputs: vacancy 5.5%, exit cap 6.00%, Golden Gate Dermatology rent. Formulas: going-in cap rate on total cost (one cell); management fee on collected rent (120 months). A typed number over a formula: year-1 interest from the lender’s schedule. Formatting: headline returns and the year header. Rows: two new tenants inserted, Lombard Behavioral Health deleted. Columns: parking spaces added to Properties, category removed from Capital Plan. Sheets: Tenant Credit added, Lender Quotes removed, Sensitivity renamed to Sensitivities.',
    ['elena', 'marcus'], 'priya');
  at('2026-11-23T15:00:00-08:00');
  wf.addComment(cr.id, 'Fee on collected rent matches the property management agreement (section 4.2).', cell('Monthly CF', 'B13'), null, 'elena');
  at('2026-11-23T15:20:00-08:00');
  wf.addComment(cr.id, 'The typed year-1 interest will fail the hard-code check. Fine for the IC draft, but it has to become a formula before closing.', cell('Annual CF', 'B18'), null, 'marcus');

  // ================================================================== Fund II
  at('2026-09-18T10:00:00-07:00');
  const fws = wf.createWorkspace(
    'Fund II Asset Management',
    'Eight office properties across California. The 2026 operating budget against monthly actuals, for the quarterly board pack.',
    { requiredApprovals: 1, requireChecks: true },
  );
  const f1 = baseFundConfig();
  const fund = await wf.addFile(fws.id, FUND_BOOK, await buildFund(f1), 'marcus', 'Budget with actuals through August');
  for (const [label, r] of [['YTD NOI', 12], ['YTD NOI vs budget', 13], ['Full-year NOI forecast', 15], ['Forecast vs budget', 16]] as const) {
    await wf.addKeyOutput(fund.id, { label, sheet: 'Summary', r, c: 2 }, 'marcus');
  }
  const fVersion = (draftId: number, cfg: FundConfig, message: string, actor: string) =>
    buildFund(cfg).then((buf) => wf.addDraftVersion(draftId, buf, message, actor, 'upload', FUND_BOOK));

  at('2026-10-14T09:00:00-07:00');
  d = wf.startDraft(fund.id, 'September actuals', 'priya');
  const f2 = F.september(f1);
  at('2026-10-14T11:00:00-07:00');
  await fVersion(d.id, f2, 'September actuals from the property managers', 'priya');
  cr = await wf.openChangeRequest(d.id, 'September actuals', 'September actuals from the eight property managers’ reports; YTD NOI by property updated to match.', ['elena'], 'priya');
  at('2026-10-15T10:00:00-07:00');
  await wf.review(cr.id, 'approved', '', 'elena');
  await wf.merge(cr.id, {}, 'priya');
  at('2026-10-20T16:00:00-07:00');
  wf.lockVersion(wf.file(fund.id).main_version_id, 'Q3 board pack', 'elena');

  at('2026-10-23T09:30:00-07:00');
  d = wf.startDraft(fund.id, 'Lakeside Plaza', 'marcus');
  at('2026-10-23T10:15:00-07:00');
  await fVersion(d.id, F.lakeside(f2), 'Lakeside Plaza added after closing', 'marcus');
  cr = await wf.openChangeRequest(d.id, 'Add Lakeside Plaza (acquired 15 October): new property row and acquisition sheet',
    'Lakeside Plaza closed on 15 October. Adds a row for it inside the by-property table (the fund totals pick it up) and a “Lakeside Plaza” sheet with the stub-period budget the row reads from.',
    ['elena'], 'marcus');

  at('2026-11-17T09:00:00-08:00');
  d = wf.startDraft(fund.id, 'October actuals and reforecast', 'priya');
  at('2026-11-17T11:45:00-08:00');
  await fVersion(d.id, F.octoberReforecast(f2), 'October actuals; forecast switched to run-rate', 'priya');
  cr = await wf.openChangeRequest(d.id, 'October actuals and run-rate reforecast (forecast formula changed on every property)',
    'Books October actuals and changes the full-year forecast for every property from “YTD actual + remaining budget” to an annualised run-rate, as the board asked.',
    ['elena'], 'priya');
  at('2026-11-17T15:00:00-08:00');
  c = wf.addComment(cr.id, 'Run-rate overstates Capitol Mall Tower: October includes the one-off parking true-up.', cell('By Property', 'I8'), null, 'elena');
  at('2026-11-17T15:20:00-08:00');
  wf.addComment(cr.id, 'Agreed. I will add a normalisation adjustment in the next version.', null, c.id, 'priya');

  at('2026-11-20T10:00:00-08:00');
  d = wf.startDraft(fund.id, 'Board pack layout', 'marcus');
  at('2026-11-20T10:20:00-08:00');
  await fVersion(d.id, F.boardLayout(f2), 'Q4 forecast column in, prior-year column out', 'marcus');
  cr = await wf.openChangeRequest(d.id, 'Board pack layout: add a Q4 forecast column, remove the prior-year column',
    'The board pack template changed: the by-property table shows the Q4 forecast instead of prior-year NOI.', ['elena'], 'marcus');
  at('2026-11-20T11:00:00-08:00');
  await wf.review(cr.id, 'approved', 'Matches the new template.', 'elena');

  return { bayview: { workspace: ws.id, file: file.id }, fund: { workspace: fws.id, file: fund.id } };
}
