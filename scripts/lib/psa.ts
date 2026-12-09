/**
 * A longer Word document for the Bayview workspace: a purchase and sale agreement of 76
 * paragraphs, kept as a paragraph list so each seeded version is an exact edit of the previous
 * one (words changed, paragraphs inserted, deleted and moved).
 */
import { buildWordDocument, type Para } from './word';

export const PSA_NAME = 'Purchase and Sale Agreement - Bayview Portfolio.docx';

/** The seller's first draft. */
export function psaV1(): Para[] {
  return [
    ['title', 'PURCHASE AND SALE AGREEMENT'],
    [
      'sub',
      'Bayview Medical Portfolio: Bayview Medical Pavilion, Sutter Creek Medical Office and Marina Health Center',
    ],
    [
      'p',
      'This Purchase and Sale Agreement (this “Agreement”) is made as of November 4, 2026 (the “Effective Date”) between Bayview MOB Holdings LLC, a Delaware limited liability company (“Seller”), and Harbor Way Partners Fund III, L.P., a Delaware limited partnership (“Buyer”).',
    ],
    ['h', '1. Definitions'],
    [
      'p',
      '“Property” means, collectively, the three medical office buildings described in Exhibit A, the land on which they stand, all improvements, fixtures and equipment owned by Seller and used in their operation, the Leases, and Seller’s interest in the Contracts and the Intangible Property.',
    ],
    [
      'p',
      '“Leases” means the leases, licenses and occupancy agreements listed in the rent roll attached as Exhibit B, together with all amendments and guaranties.',
    ],
    [
      'p',
      '“Contracts” means the service, maintenance, supply and management contracts listed in Exhibit C that Buyer elects to assume under Section 7.',
    ],
    [
      'p',
      '“Intangible Property” means the names of the buildings, warranties, permits, plans and specifications, and goodwill relating to the Property, to the extent assignable.',
    ],
    [
      'p',
      '“Title Company” means First Coast Title Insurance Company, acting through its San Francisco commercial office.',
    ],
    [
      'p',
      '“Business Day” means any day other than a Saturday, Sunday or a day on which national banks in San Francisco, California are authorized to close.',
    ],
    ['h', '2. Purchase and Sale'],
    [
      'p',
      'Seller agrees to sell and convey the Property to Buyer, and Buyer agrees to purchase the Property from Seller, on the terms and subject to the conditions of this Agreement.',
    ],
    [
      'p',
      'The three buildings are sold together as a single portfolio. Buyer may not elect to acquire fewer than all of them except as provided in Section 11.',
    ],
    ['h', '3. Purchase Price'],
    [
      'p',
      'The purchase price for the Property is Eighty-Four Million Five Hundred Thousand Dollars ($84,500,000) (the “Purchase Price”).',
    ],
    [
      'p',
      'Within three (3) Business Days after the Effective Date, Buyer shall deposit One Million Dollars ($1,000,000) with the Title Company (the “Deposit”). The Deposit becomes non-refundable at the end of the Inspection Period except as otherwise provided in this Agreement.',
    ],
    [
      'p',
      'The balance of the Purchase Price, adjusted for prorations and credits under this Agreement, shall be paid by wire transfer of immediately available funds at Closing.',
    ],
    [
      'p',
      'Seller and Buyer agree to allocate the Purchase Price among the three buildings as set out in Exhibit D and to file all tax returns consistently with that allocation.',
    ],
    ['h', '4. Due Diligence'],
    [
      'p',
      'Buyer shall have until 5:00 p.m. Pacific time on the date that is thirty (30) days after the Effective Date (the “Inspection Period”) to complete its review of the Property.',
    ],
    [
      'p',
      'Seller shall give Buyer and its consultants reasonable access to the Property during normal business hours on at least two (2) Business Days’ notice, subject to the rights of tenants. Buyer may not perform invasive testing without Seller’s prior written consent.',
    ],
    [
      'p',
      'Within five (5) days after the Effective Date, Seller shall deliver to Buyer copies of the Leases, the Contracts, operating statements for the last three years, the most recent property tax bills, and any environmental and property condition reports in Seller’s possession.',
    ],
    [
      'p',
      'Buyer shall obtain a title commitment and an ALTA survey. Buyer may object to any title or survey matter by written notice before the end of the Inspection Period; Seller may elect to cure or not to cure any objection within five (5) days after receiving it.',
    ],
    [
      'p',
      'Seller shall request estoppel certificates from all tenants and shall deliver to Buyer, before Closing, estoppel certificates from tenants occupying at least seventy-five percent (75%) of the leased square footage of each building.',
    ],
    [
      'p',
      'Seller shall use commercially reasonable efforts to obtain subordination, non-disturbance and attornment agreements in the form required by Buyer’s lender from the ten largest tenants by rent.',
    ],
    [
      'p',
      'If Buyer does not deliver a written notice approving the Property before the end of the Inspection Period, this Agreement terminates and the Deposit is returned to Buyer.',
    ],
    ['h', '5. Seller’s Representations'],
    [
      'p',
      'Seller is duly organized and in good standing under the laws of Delaware and has full power and authority to enter into and perform this Agreement.',
    ],
    [
      'p',
      'The rent roll attached as Exhibit B is true, correct and complete in all material respects as of its date, and Seller has delivered true and complete copies of all Leases.',
    ],
    [
      'p',
      'To Seller’s knowledge, no tenant is in monetary default under its Lease beyond any applicable cure period, and Seller has not received written notice of any tenant bankruptcy.',
    ],
    [
      'p',
      'Seller has not received written notice of any pending or threatened condemnation, litigation or violation of law affecting the Property that has not been cured.',
    ],
    [
      'p',
      'To Seller’s knowledge, Seller has not received any written notice of hazardous materials at the Property in violation of environmental laws.',
    ],
    [
      'p',
      'There are no service or management contracts affecting the Property other than the Contracts listed in Exhibit C, each of which is terminable on thirty (30) days’ notice.',
    ],
    [
      'p',
      'Survival. The representations and warranties of Seller in this Agreement survive Closing for a period of nine (9) months, and any claim for their breach must be made by written notice within that period.',
    ],
    [
      'p',
      'As used in this Agreement, “Seller’s knowledge” means the actual knowledge of Daniel Reyes, Seller’s asset manager for the Property, without any duty of inquiry.',
    ],
    ['h', '6. Buyer’s Representations'],
    [
      'p',
      'Buyer is duly organized and in good standing under the laws of Delaware and has full power and authority to enter into and perform this Agreement.',
    ],
    [
      'p',
      'Buyer is not a person with whom U.S. persons are restricted from doing business under the regulations of the Office of Foreign Assets Control.',
    ],
    [
      'p',
      'Except for Seller’s express representations, Buyer is acquiring the Property in its “as is” condition and is relying on its own investigation.',
    ],
    ['h', '7. Covenants Pending Closing'],
    [
      'p',
      'Until Closing, Seller shall operate, maintain and lease the Property in the ordinary course of business, consistent with its past practice.',
    ],
    [
      'p',
      'After the Inspection Period, Seller shall not enter into, amend, renew or terminate any Lease without Buyer’s prior written consent, which Buyer shall not unreasonably withhold and shall be deemed given if Buyer does not respond within five (5) Business Days.',
    ],
    [
      'p',
      'Buyer shall notify Seller before the end of the Inspection Period which Contracts it elects to assume. Seller shall terminate all other Contracts, and the existing management agreement, effective as of Closing.',
    ],
    [
      'p',
      'Seller shall not market the Property or solicit or accept any other offer for it while this Agreement is in effect.',
    ],
    ['h', '8. Conditions to Closing'],
    [
      'p',
      'Buyer’s obligation to close is conditioned on: (a) Seller’s representations being true in all material respects at Closing; (b) Seller having performed its obligations; (c) delivery of the required estoppel certificates; and (d) the Title Company being irrevocably committed to issue the title policy.',
    ],
    [
      'p',
      'Seller’s obligation to close is conditioned on Buyer’s representations being true in all material respects at Closing and on Buyer having performed its obligations.',
    ],
    [
      'p',
      'If a condition is not satisfied, the party for whose benefit it exists may waive it or terminate this Agreement, in which case the Deposit is returned to Buyer unless Buyer is in default.',
    ],
    ['h', '9. Closing'],
    [
      'p',
      'Closing shall take place through escrow with the Title Company on March 31, 2027, or on such earlier date as the parties agree in writing (the “Closing Date”).',
    ],
    [
      'p',
      'At Closing, Seller shall deliver a grant deed for each building, an assignment of leases, an assignment of contracts and intangible property, a FIRPTA certificate, notices to tenants, and an updated rent roll certified by Seller.',
    ],
    [
      'p',
      'At Closing, Buyer shall deliver the balance of the Purchase Price, counterparts of the assignments, and such evidence of authority as the Title Company reasonably requires.',
    ],
    [
      'p',
      'Seller shall pay the cost of the standard coverage owner’s title policy and one-half of the escrow fees. Buyer shall pay the cost of any extended coverage, endorsements and the survey, and one-half of the escrow fees. Transfer taxes are allocated according to local custom.',
    ],
    ['h', '10. Prorations'],
    [
      'p',
      'Rents, operating expense reimbursements, property taxes, utilities and amounts payable under assumed Contracts shall be prorated as of 11:59 p.m. on the day before the Closing Date.',
    ],
    [
      'p',
      'Delinquent rents received after Closing shall be applied first to rents due for the month in which Closing occurs, then to amounts due to Buyer, and then to amounts due to Seller.',
    ],
    [
      'p',
      'Seller shall credit Buyer at Closing for all security deposits held under the Leases, and for all unpaid tenant improvement allowances and leasing commissions for Leases signed before the Effective Date.',
    ],
    ['h', '11. Casualty and Condemnation'],
    [
      'p',
      'If, before Closing, any building suffers a casualty that would cost more than five percent (5%) of its allocated Purchase Price to repair, Buyer may terminate this Agreement as to that building and the Purchase Price is reduced by its allocated amount.',
    ],
    [
      'p',
      'If Buyer does not terminate, Seller shall assign to Buyer all insurance proceeds and credit Buyer with the amount of any deductible.',
    ],
    [
      'p',
      'Any condemnation of a material part of a building gives Buyer the same rights as a casualty under this Section.',
    ],
    ['h', '12. Default and Remedies'],
    [
      'p',
      'If Buyer defaults and fails to cure within five (5) Business Days after notice, Seller’s sole remedy is to terminate this Agreement and retain the Deposit as liquidated damages.',
    ],
    [
      'p',
      'If Seller defaults and fails to cure within five (5) Business Days after notice, Buyer may either terminate this Agreement and receive the return of the Deposit, or bring an action for specific performance within sixty (60) days after the scheduled Closing Date.',
    ],
    ['h', '13. Indemnification'],
    [
      'p',
      'Seller shall indemnify Buyer against losses arising from any breach of Seller’s representations that survive Closing, and Buyer shall indemnify Seller against losses arising from any breach of Buyer’s representations.',
    ],
    [
      'p',
      'Seller’s aggregate liability for breaches of its representations is capped at two percent (2%) of the Purchase Price, and Seller has no liability unless Buyer’s losses exceed Fifty Thousand Dollars ($50,000), in which case Seller is liable from the first dollar.',
    ],
    ['p', 'Nothing in this Section limits either party’s liability for fraud.'],
    ['h', '14. Brokers'],
    [
      'p',
      'Seller has engaged Pacific Capital Markets as its broker and shall pay its commission under a separate agreement. Each party represents that it has dealt with no other broker and shall indemnify the other against any claim by a broker claiming through it.',
    ],
    ['h', '15. Miscellaneous'],
    [
      'p',
      'Notices must be in writing and are effective on delivery by hand, by nationally recognized overnight courier, or by email with a copy by courier, to the addresses in Exhibit E.',
    ],
    [
      'p',
      'Buyer may assign this Agreement to an affiliate controlled by Harbor Way Partners on written notice to Seller at least five (5) Business Days before Closing, without releasing Buyer.',
    ],
    [
      'p',
      'Either party may structure the transaction as part of a like-kind exchange under the Internal Revenue Code, at no cost or liability to the other party.',
    ],
    [
      'p',
      'The parties shall keep the terms of this Agreement confidential, except for disclosures to their lenders, investors, advisors and as required by law.',
    ],
    [
      'p',
      'This Agreement is governed by the laws of the State of California. It may be signed in counterparts and by electronic signature, and is the entire agreement of the parties about its subject matter.',
    ],
  ];
}

function indexOfParagraph(paragraphs: Para[], opening: string): number {
  const index = paragraphs.findIndex(([, text]) => text.startsWith(opening));
  if (index < 0) throw new Error(`Paragraph not found: ${opening}`);
  return index;
}

function replaceInParagraph(paragraphs: Para[], opening: string, from: string, to: string): void {
  const index = indexOfParagraph(paragraphs, opening);
  const [kind, text] = paragraphs[index];
  if (!text.includes(from)) throw new Error(`Text not found in “${opening}”: ${from}`);
  paragraphs[index] = [kind, text.replace(from, to)];
}

function copy(paragraphs: Para[]): Para[] {
  return paragraphs.map(([kind, text]) => [kind, text]);
}

/** Buyer’s first comments: word-level edits only (merged in the seed). */
export function buyerComments(previous: Para[]): Para[] {
  const paragraphs = copy(previous);
  replaceInParagraph(
    paragraphs,
    'Buyer shall have until 5:00 p.m.',
    'thirty (30) days',
    'forty-five (45) days',
  );
  replaceInParagraph(
    paragraphs,
    'Within three (3) Business Days after the Effective Date',
    'One Million Dollars ($1,000,000)',
    'Seven Hundred Fifty Thousand Dollars ($750,000)',
  );
  replaceInParagraph(
    paragraphs,
    'Seller shall request estoppel certificates',
    'seventy-five percent (75%)',
    'eighty percent (80%)',
  );
  replaceInParagraph(paragraphs, 'Survival.', 'nine (9) months', 'twelve (12) months');
  replaceInParagraph(
    paragraphs,
    'If Seller defaults and fails to cure',
    'sixty (60) days',
    'ninety (90) days',
  );
  return paragraphs;
}

/**
 * Seller’s markup: two representations inserted, the indemnity cap paragraph
 * deleted (moved into a side letter), the survival paragraph moved from the
 * representations to the indemnification section (and shortened), plus
 * word-level edits.
 */
export function sellerMarkup(previous: Para[]): Para[] {
  const paragraphs = copy(previous);
  paragraphs.splice(
    indexOfParagraph(paragraphs, 'There are no service or management contracts') + 1,
    0,
    [
      'p',
      'To Seller’s knowledge, the buildings’ fire and life safety systems were inspected within the last twelve (12) months and no inspection report requires work that has not been completed.',
    ],
    [
      'p',
      'Seller has delivered to Buyer a true and complete schedule of all tenant improvement allowances, free rent and leasing commissions that remain unpaid under the Leases.',
    ],
  );
  paragraphs.splice(indexOfParagraph(paragraphs, 'Seller’s aggregate liability for breaches'), 1);

  const [[, survival]] = paragraphs.splice(indexOfParagraph(paragraphs, 'Survival.'), 1);
  const shortened = survival
    .replace('twelve (12) months', 'nine (9) months')
    .replace(
      'The representations and warranties of Seller in this Agreement',
      'Seller’s representations and warranties',
    );
  paragraphs.splice(indexOfParagraph(paragraphs, 'Nothing in this Section limits') + 1, 0, [
    'p',
    shortened,
  ]);

  replaceInParagraph(
    paragraphs,
    'Within five (5) days after the Effective Date, Seller shall deliver',
    'operating statements for the last three years',
    'operating statements for the last two years',
  );
  replaceInParagraph(
    paragraphs,
    'Seller shall not market the Property',
    'while this Agreement is in effect',
    'after the end of the Inspection Period while this Agreement is in effect',
  );
  replaceInParagraph(
    paragraphs,
    'Closing shall take place through escrow',
    'March 31, 2027',
    'April 15, 2027',
  );
  return paragraphs;
}

export function buildPsa(paragraphs: Para[]): Promise<Buffer> {
  return buildWordDocument(paragraphs, {
    creator: 'Bayview MOB Holdings LLC',
    title: 'Purchase and Sale Agreement — Bayview Medical Portfolio',
  });
}
