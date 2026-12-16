/** What signing out would lose, in words: "unsaved edits to 1 draft and 2 comments or notes…". */
import type { KeptWork } from '../kept';

const plural = (n: number, one: string, many: string): string => (n === 1 ? one : many);

/** Nothing kept that signing out would lose. */
export function noWork(work: KeptWork): boolean {
  return work.drafts + work.merges + work.texts === 0;
}

/** Each kind of work kept, said as a phrase, joined as a sentence would join them. */
export function keptWorkWords(work: KeptWork): string {
  const parts = [
    work.drafts
      ? `unsaved edits to ${work.drafts} ${plural(work.drafts, 'draft', 'drafts')}`
      : null,
    work.merges
      ? `merge decisions not yet merged on ${work.merges} ${plural(work.merges, 'change request', 'change requests')}`
      : null,
    work.texts
      ? `${work.texts} ${plural(work.texts, 'comment or note', 'comments or notes')} typed and not yet sent`
      : null,
  ].filter((part): part is string => part !== null);
  const said =
    parts.length < 2 ? parts.join('') : `${parts.slice(0, -1).join(', ')} and ${parts.at(-1)}`;
  return `${said}${whereElse(work)}`;
}

/** Where the work only other tabs hold is: " (1 of them in another tab of this browser)". */
function whereElse(work: KeptWork): string {
  const elsewhere = work.elsewhere ?? 0;
  if (elsewhere === 0) return '';
  const all = work.drafts + work.merges + work.texts;
  if (elsewhere === all) {
    return all === 1 ? ' (in another tab of this browser)' : ' (all in other tabs of this browser)';
  }
  return elsewhere === 1
    ? ' (1 of them in another tab of this browser)'
    : ` (${elsewhere} of them in other tabs of this browser)`;
}
