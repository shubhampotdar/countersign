/**
 * A list the record cut (`cut`) can be read to its end: under it, "Show the next 200" fetches the
 * next ENTRIES_SHOWN entries (`GET /change-requests/:id/evidence/list`) and the page shows them
 * with the rest, as the pack shows its own, so printing includes everything fetched and says how
 * much that is. Entries fetched are read against the pack's own shape before they are shown.
 *
 * A list read to its end is checked against the digest the signed pack gives for it (`cutDigests`,
 * shared/api/evidence-digest.ts): every page from the first, by each entry's hash. The entries
 * checked are the ones on the page: the pack's own first entries as it displays them, then those
 * fetched. Only the first page's hashes (and which of its entries are cut short) are fetched again,
 * since the pack does not carry them; a fresh copy of its entries would vouch for an entry the pack
 * shows altered.
 */
import { createContext, useContext, useMemo, useState, type ReactElement } from 'react';
import { ChevronDown, ShieldAlert } from 'lucide-react';
import { ENTRIES_SHOWN } from '../../../shared/api/bounds';
import { EvidencePack, getEvidenceList } from '../../../shared/api/evidence';
import {
  checkEvidenceList,
  type EvidenceListPage,
  type ListCheck,
} from '../../../shared/api/evidence-digest';
import { call } from '../../api/call';
import { toApiError } from '../../api/client';
import { BusyButton } from '../../components/BusyButton';

/** A path in the pack ("whatChanged.cells", "checks[0].findings") as its keys. */
function keysOf(path: string): (string | number)[] {
  return path
    .split('.')
    .flatMap((part) =>
      [...part.matchAll(/([^[\]]+)|\[(\d+)\]/g)].map(([, key, index]) =>
        index === undefined ? key : Number(index),
      ),
    );
}

/** The list at `path` in the pack (or a copy of it, to add entries to); null if there is none. */
export function listIn(raw: unknown, path: string): unknown[] | null {
  const found = keysOf(path).reduce<unknown>(
    (at, key) => (typeof at === 'object' && at !== null ? Reflect.get(at, key) : undefined),
    raw,
  );
  return Array.isArray(found) ? found : null;
}

/** The pack with the entries fetched for each list added to it; the pack itself if they do not read. */
function grown(pack: EvidencePack, more: Readonly<Record<string, unknown[]>>): EvidencePack {
  if (Object.keys(more).length === 0) return pack;
  const raw: unknown = structuredClone(pack);
  for (const [path, entries] of Object.entries(more)) listIn(raw, path)?.push(...entries);
  const read = EvidencePack.safeParse(raw);
  return read.success ? read.data : pack;
}

interface MoreOf {
  busy: boolean;
  failed: string | null;
}

/** A list's check against the signed record, once it is read to its end. */
export type Checked =
  { state: 'checking' } | { state: 'done'; check: ListCheck } | { state: 'failed'; words: string };

interface More {
  /** fetches the next entries of the list at `path`, from the `shown` it has */
  next: (path: string, shown: number) => void;
  of: (path: string) => MoreOf;
  /** the list's check; null until it is read to its end (or for a pack with no digest for it) */
  checked: (path: string) => Checked | null;
}

const NOTHING_MORE: More = {
  next: () => undefined,
  of: () => ({ busy: false, failed: null }),
  checked: () => null,
};
const MoreContext = createContext<More>(NOTHING_MORE);

/** The pack as shown, with what was fetched of its cut lists, and the way to fetch more. */
export function useMoreEntries(
  requestId: string,
  pack: EvidencePack | null,
): { shown: EvidencePack | null; more: More } {
  const [fetched, setFetched] = useState<Readonly<Record<string, unknown[]>>>({});
  const [asks, setAsks] = useState<Readonly<Record<string, MoreOf>>>({});
  const [pages, setPages] = useState<Readonly<Record<string, readonly EvidenceListPage[]>>>({});
  const [checks, setChecks] = useState<Readonly<Record<string, Checked>>>({});
  /** checks the list at `path`, all its pages fetched past the first, against the signed digest */
  const check = (path: string, fetchedPages: readonly EvidenceListPage[]): void => {
    const digest = pack?.cutDigests?.[path];
    const count = pack?.cut?.[path];
    if (digest === undefined || count === undefined) return;
    setChecks((was) => ({ ...was, [path]: { state: 'checking' } }));
    // as displayed; a pack without the list shows none of it, which cannot match
    const displayed = pack ? (listIn(pack, path) ?? []) : [];
    call(getEvidenceList, { params: { id: requestId }, query: { section: path, from: '0' } })
      .then((first) =>
        checkEvidenceList([{ ...first, entries: displayed }, ...fetchedPages], digest, count),
      )
      .then(
        (found) => setChecks((was) => ({ ...was, [path]: { state: 'done', check: found } })),
        (e: unknown) =>
          setChecks((was) => ({
            ...was,
            [path]: { state: 'failed', words: toApiError(e).message },
          })),
      );
  };
  const shown = useMemo(() => (pack ? grown(pack, fetched) : null), [pack, fetched]);
  const more: More = {
    next: (path, from) => {
      setAsks((was) => ({ ...was, [path]: { busy: true, failed: null } }));
      call(getEvidenceList, {
        params: { id: requestId },
        query: { section: path, from: String(from) },
      })
        .then((page) => {
          setFetched((was) => ({ ...was, [path]: [...(was[path] ?? []), ...page.entries] }));
          setAsks(({ [path]: _done, ...rest }) => rest);
          const read = [...(pages[path] ?? []), page];
          setPages((was) => ({ ...was, [path]: read }));
          if (page.from + page.entries.length >= page.count) check(path, read);
        })
        .catch((e: unknown) => {
          setAsks((was) => ({ ...was, [path]: { busy: false, failed: toApiError(e).message } }));
        });
    },
    of: (path) => asks[path] ?? { busy: false, failed: null },
    checked: (path) => checks[path] ?? null,
  };
  return { shown, more };
}

export function MoreEntriesProvider({
  more,
  children,
}: {
  more: More;
  children: ReactElement;
}): ReactElement {
  return <MoreContext.Provider value={more}>{children}</MoreContext.Provider>;
}

/** Under a list read to its end: what checking it against the signed record found. */
export function CheckedLine({
  path,
  all,
  name,
}: {
  path: string;
  all: number;
  /** what the list holds, as the record names it ("conflicts decided") */
  name: string;
}): ReactElement | null {
  const checked = useContext(MoreContext).checked(path);
  const testId = `evidence-checked-${path}`;
  if (checked === null) return null;
  if (checked.state !== 'done') {
    return (
      <output className="ev-p ev-checked small muted" data-testid={testId}>
        {checked.state === 'checking'
          ? 'Checking these against the signed record…'
          : `Not checked against the signed record: ${checked.words}`}
      </output>
    );
  }
  const { ok, unchecked } = checked.check;
  if (!ok) {
    return (
      <div className="ev-p field-error" role="alert" data-testid={testId}>
        <ShieldAlert size={13} aria-hidden /> These {name} do not match the signed record of this
        pack: what is listed past its first entries may not be what was recorded. Download the pack
        again, or ask your administrator.
      </div>
    );
  }
  // "all … match" only when every entry was checked: one cut short here cannot be, whatever the
  // answer says of it, so how many could not is said plainly instead
  if (unchecked === 0) {
    return (
      <output className="ev-p ev-checked small muted" data-testid={testId}>
        Checked: all {all.toLocaleString('en')} {name} match the signed record of this pack.
      </output>
    );
  }
  const one = unchecked === 1;
  return (
    <output className="ev-p ev-checked small muted" data-testid={testId}>
      Checked {(all - unchecked).toLocaleString('en')} of {all.toLocaleString('en')} {name}: they
      match the signed record of this pack. {unchecked.toLocaleString('en')} could not be checked:{' '}
      {one ? 'it is' : 'they are'} cut short (“…”) here, so {one ? 'its' : 'their'} whole text is
      not here to check.
    </output>
  );
}

/** Under a cut list: the next entries, fetched on asking, until the list is shown to its end. */
export function MoreButton({
  path,
  shown,
  all,
}: {
  path: string;
  shown: number;
  all: number;
}): ReactElement | null {
  const more = useContext(MoreContext);
  if (shown >= all || more === NOTHING_MORE) return null;
  const { busy, failed } = more.of(path);
  const next = Math.min(ENTRIES_SHOWN, all - shown);
  return (
    <span className="no-print">
      <BusyButton
        type="button"
        className="btn sm"
        busy={busy}
        failed={failed !== null}
        busyLabel="Fetching…"
        onClick={() => more.next(path, shown)}
        data-testid={`evidence-more-${path}`}
      >
        <ChevronDown size={13} /> Show the next {next.toLocaleString('en')}
      </BusyButton>
      {failed ? (
        <span className="field-error" role="alert">
          {failed}
        </span>
      ) : null}
    </span>
  );
}
