/**
 * A second check of a merged workbook that does not use the merge's pairing
 * of rows (diff plan E6). The self-check holds the written file to what the
 * merge planned, through the same alignment the merge made: an edit the
 * alignment laid on the wrong record is planned there, written there, and
 * passes. Here each record is found by its own key instead, in each of the
 * four versions independently, with no alignment: a sheet's header row is
 * read in each version, columns are matched by their header's text, and a
 * key column is one whose constants are unique on every version. For every
 * key the merged record must be what the three versions give for that key,
 * cell by cell: a side's change where only one side changed it, either
 * side's (or the starting point's, as a decision may keep it) where both
 * did. A record one side deleted is gone unless the other side changed it,
 * a record a side added is there as the side added it.
 *
 * Only constants are compared (a formula's text moves with its rows, and
 * its value is recalculated); rows without a key, sheets with no key column,
 * sheets not under one name in all four versions, and sheets where a
 * decision chose a reading of rows (which may lay an edit on another record
 * on purpose) are not checked here. A record whose key a side changed is
 * followed when the rest of the record stayed the same; when a side changed
 * keys and records together, those records are not checked.
 */
import { typedText } from '../common/conflicts';
import { must } from '../common/must';
import { lettersToCol } from './a1';
import type { MergeConflict } from '../types';
import { cellList, type CellModel, type SheetModel, type WorkbookModel } from './types';
import { formatValue } from './values';

/** Kinds of conflict whose decision reads one side's rows another way: the sheet is not checked by key. */
const ROW_READINGS = new Set<MergeConflict['kind']>([
  'row-reading',
  'row-replace',
  'row-replace-edit',
]);

/** How many rows down a header row is looked for. */
const HEADER_ROWS = 20;

/** The fewest records a key column holds on the starting point for the sheet to be checked. */
const FEWEST_RECORDS = 3;

/** The most findings said for one sheet. */
const MOST_SAID = 12;

/** A constant's identity: kind and value. A formula cell is not compared ('='). */
function tokenOf(cell: CellModel | undefined): string | undefined {
  if (!cell) return undefined;
  if (cell.formula) return '=';
  const v = cell.value;
  if (v === null || v === '') return undefined;
  return typeof v === 'object' ? `o${JSON.stringify(v)}` : `${typeof v}${String(v)}`;
}

/** What a sheet holds as records: its header row's names and, by key, each record's constants by name. */
interface Records {
  /** each name of the header row (trimmed, lower-cased), to its column */
  names: Map<string, number>;
  headerRow: number;
}

/** One version's records under a key column: key token → constants by header name. */
type Keyed = Map<string, Map<string, string | undefined>>;

/** A sheet's cells by row. */
function rowsOf(sheet: SheetModel): Map<number, CellModel[]> {
  const rows = new Map<number, CellModel[]>();
  for (const cell of cellList(sheet)) {
    const row = rows.get(cell.r);
    if (row) row.push(cell);
    else rows.set(cell.r, [cell]);
  }
  return rows;
}

/** The candidate header rows of a sheet: rows near the top with two or more distinct text constants. */
function headerCandidates(rows: Map<number, CellModel[]>): Records[] {
  const out: Records[] = [];
  for (let r = 1; r <= HEADER_ROWS; r++) {
    const names = new Map<string, number>();
    const repeated = new Set<string>();
    for (const cell of rows.get(r) ?? []) {
      if (cell.formula || typeof cell.value !== 'string') continue;
      const name = cell.value.trim().toLowerCase();
      if (!name) continue;
      if (names.has(name)) repeated.add(name);
      names.set(name, cell.c);
    }
    for (const name of repeated) names.delete(name);
    if (names.size >= 2) out.push({ names, headerRow: r });
  }
  return out;
}

/** The header row of a version that best matches the starting point's names (two or more in common). */
function matchingHeader(
  candidates: Records[],
  baseNames: Map<string, number>,
): Records | undefined {
  let best: Records | undefined;
  let bestShared = 1;
  for (const candidate of candidates) {
    let shared = 0;
    for (const name of candidate.names.keys()) if (baseNames.has(name)) shared++;
    if (shared > bestShared) [best, bestShared] = [candidate, shared];
  }
  return best;
}

/**
 * A row's key: its key columns' constants, joined; '=' when one is a
 * formula; undefined when one is empty (no record).
 */
function keyTokenOf(cells: readonly CellModel[], keyCols: readonly number[]): string | undefined {
  const parts: string[] = [];
  for (const col of keyCols) {
    const token = tokenOf(cells.find((cell) => cell.c === col));
    if (token === undefined) return undefined;
    if (token === '=') return '=';
    parts.push(token);
  }
  return parts.join('\u0001');
}

/**
 * One version's records under the key columns `key`, with the constants of
 * the columns `names`: undefined when the key's constants are not unique, a
 * key cell is a formula, or the column numbers the rows one by one.
 */
function keyedBy(
  rows: Map<number, CellModel[]>,
  header: Records,
  key: readonly string[],
  names: string[],
): Keyed | undefined {
  const keyCols: number[] = [];
  for (const name of key) {
    const col = header.names.get(name);
    if (col === undefined) return undefined;
    keyCols.push(col);
  }
  const columnOf = new Map<number, string>();
  for (const name of names)
    columnOf.set(must(header.names.get(name), 'a column named in the header'), name);
  const out: Keyed = new Map();
  // a running number (1, 2, 3 down the rows) numbers places, not records: no key
  let counting = true;
  let last: number | undefined;
  for (const r of [...rows.keys()].toSorted((x, y) => x - y)) {
    if (r <= header.headerRow) continue;
    const cells = must(rows.get(r), 'a row listed');
    const keyToken = keyTokenOf(cells, keyCols);
    const record = new Map<string, string | undefined>();
    for (const cell of cells) {
      const name = columnOf.get(cell.c);
      if (name !== undefined) record.set(name, tokenOf(cell));
    }
    if (keyToken === undefined) continue;
    if (keyToken === '=' || out.has(keyToken)) return undefined;
    const n = keyToken.startsWith('number') ? Number(keyToken.slice('number'.length)) : undefined;
    if (n === undefined || (last !== undefined && n !== last + 1)) counting = false;
    last = n;
    out.set(keyToken, record);
  }
  return counting && out.size > 1 ? undefined : out;
}

/** A record's constants, the key aside, as one string (formulas left out): to follow a renamed key. */
function bodyOf(record: Map<string, string | undefined>, key: string, names: string[]): string {
  return names
    .filter((name) => name !== key)
    .map((name) => {
      const token = record.get(name);
      return token === '=' ? '' : (token ?? '');
    })
    .join('\u0000');
}

/**
 * How a side's keys stand for the starting point's: `same` maps each of the
 * side's keys that is the starting point's record (under the same key, or
 * renamed with the rest of the record unchanged) to the starting point's
 * key; `loose` holds keys, of either, whose records cannot be followed.
 */
function followed(
  base: Keyed,
  side: Keyed,
  key: string,
  names: string[],
): { identity: Map<string, string>; loose: Set<string> } {
  const identity = new Map<string, string>();
  const loose = new Set<string>();
  for (const k of side.keys()) if (base.has(k)) identity.set(k, k);
  const gone = [...base.keys()].filter((k) => !side.has(k));
  const added = [...side.keys()].filter((k) => !base.has(k));
  if (!gone.length || !added.length) return { identity, loose };
  const byBody = (keyed: Keyed, keys: string[]) => {
    const out = new Map<string, string[]>();
    for (const k of keys) {
      const body = bodyOf(must(keyed.get(k), 'a record listed'), key, names);
      const list = out.get(body);
      if (list) list.push(k);
      else out.set(body, [k]);
    }
    return out;
  };
  const goneBy = byBody(base, gone);
  const addedBy = byBody(side, added);
  const unpaired = { gone: new Set(gone), added: new Set(added) };
  for (const [body, ks] of addedBy) {
    const from = goneBy.get(body);
    if (ks.length === 1 && from?.length === 1) {
      identity.set(ks[0], from[0]);
      unpaired.gone.delete(from[0]);
      unpaired.added.delete(ks[0]);
    }
  }
  // a key and its record changed together (a renamed record edited): the two cannot be told from a
  // deletion and an addition, so records gone and added that share most of their other cells are not held
  if (unpaired.gone.size && unpaired.added.size) {
    const others = names.filter((name) => name !== key);
    for (const u of unpaired.gone)
      for (const n of unpaired.added) {
        const [x, y] = [must(base.get(u), 'a record gone'), must(side.get(n), 'a record added')];
        let shared = 0;
        let filled = 0;
        for (const name of others) {
          if (x.get(name) === undefined && y.get(name) === undefined) continue;
          filled++;
          if (x.get(name) === y.get(name)) shared++;
        }
        if (shared > 0 && shared * 2 >= filled) loose.add(u).add(n);
      }
  }
  return { identity, loose };
}

/** A token as a person reads it. */
function shown(token: string | undefined): string {
  if (token?.includes('\u0001'))
    return token
      .split('\u0001')
      .map((part) => shown(part))
      .join(' / ');
  if (token === undefined) return 'empty';
  if (token.startsWith('o')) return token.slice(1);
  if (token.startsWith('string')) return `"${token.slice('string'.length)}"`;
  if (token.startsWith('number')) return formatValue(Number(token.slice('number'.length)));
  if (token.startsWith('boolean')) return token.slice('boolean'.length).toUpperCase();
  return token;
}

/** What the three versions give for one cell: the one value, or the values any decision may keep. */
function threeWay(
  b: string | undefined,
  m: string | undefined,
  d: string | undefined,
): Array<string | undefined> {
  if (m === b) return [d];
  if (d === b || d === m) return [m];
  return [m, d, b];
}

/** The findings for one sheet, at most `MOST_SAID` said and the rest counted. */
function checkSheet(
  sheets: { base: SheetModel; main: SheetModel; draft: SheetModel; merged: SheetModel },
  /** columns of the starting point a decision kept or deleted whole: not compared */
  decidedColumns: ReadonlySet<number>,
  /** rows a decision read another way: a decision may place records by row, so only a record written twice is held */
  onlyCounts = false,
  /** the merged sheet's cells a person typed a value into (`r:c`): decided, not compared */
  typed: ReadonlySet<string> = new Set(),
  /** keys both sides added that a person decided to keep twice */
  keptTwice: ReadonlySet<string> = new Set(),
): string[] {
  const rows = {
    base: rowsOf(sheets.base),
    main: rowsOf(sheets.main),
    draft: rowsOf(sheets.draft),
    merged: rowsOf(sheets.merged),
  };
  const baseHeader = headerCandidates(rows.base)[0];
  if (!baseHeader) return [];
  const headers = {
    base: baseHeader,
    main: matchingHeader(headerCandidates(rows.main), baseHeader.names),
    draft: matchingHeader(headerCandidates(rows.draft), baseHeader.names),
    merged: matchingHeader(headerCandidates(rows.merged), baseHeader.names),
  };
  const { main, draft, merged } = headers;
  if (!main || !draft || !merged) return [];
  // the columns named alike in all four versions, in the starting point's order
  const names = [...baseHeader.names.entries()]
    .filter(
      ([name, col]) =>
        !decidedColumns.has(col) &&
        main.names.has(name) &&
        draft.names.has(name) &&
        merged.names.has(name),
    )
    .toSorted((x, y) => x[1] - y[1])
    .map(([name]) => name);
  // one column: a pair of columns tried as one key read records whose key both sides changed
  // as lost (Track A's long-text merge, 17 December), so a sheet with no one-column key is not checked
  const keys: string[][] = names.map((name) => [name]);
  for (const key of keys) {
    const keyed = {
      base: keyedBy(rows.base, headers.base, key, names),
      main: keyedBy(rows.main, main, key, names),
      draft: keyedBy(rows.draft, draft, key, names),
    };
    if (!keyed.base || !keyed.main || !keyed.draft || keyed.base.size < FEWEST_RECORDS) continue;
    return checkByKey(
      keyed.base,
      keyed.main,
      keyed.draft,
      rows.merged,
      merged,
      key,
      names,
      sheets.merged.name,
      onlyCounts,
      typed,
      keptTwice,
    );
  }
  return [];
}

/** The findings for one sheet whose key column is `key`. */
function checkByKey(
  base: Keyed,
  main: Keyed,
  draft: Keyed,
  mergedRows: Map<number, CellModel[]>,
  mergedHeader: Records,
  keyNames: readonly string[],
  names: string[],
  sheetName: string,
  onlyCounts = false,
  typed: ReadonlySet<string> = new Set(),
  keptTwice: ReadonlySet<string> = new Set(),
): string[] {
  const findings: string[] = [];
  /** a finding that holds whatever a decision chose: no version holds a key twice */
  const counted = (text: string) => findings.push(text);
  const say = (text: string) => {
    if (!onlyCounts) findings.push(text);
  };
  const key = keyNames.join('" and "');
  const fromMain = followed(base, main, key, names);
  const fromDraft = followed(base, draft, key, names);
  // the merged file's records by key; a key held twice is said, its records not compared
  const merged: Keyed = new Map();
  const twice = new Set<string>();
  /** how many merged records hold each key */
  const held = new Map<string, number>();
  /** a merged record's columns a person typed a value into: what they decided, held to nothing */
  const typedIn = new Map<string, Set<string>>();
  /** the keys of merged records whose key a person typed (the eighteenth review, should 5) */
  const typedKeys: string[] = [];
  {
    const keyCols = keyNames.map((name) => must(mergedHeader.names.get(name), 'a key column'));
    const columnOf = new Map<number, string>();
    for (const name of names)
      columnOf.set(must(mergedHeader.names.get(name), 'a column named in the header'), name);
    for (const [r, cells] of mergedRows) {
      if (r <= mergedHeader.headerRow) continue;
      const keyToken = keyTokenOf(cells, keyCols);
      const record = new Map<string, string | undefined>();
      for (const cell of cells) {
        const name = columnOf.get(cell.c);
        if (name !== undefined) record.set(name, tokenOf(cell));
      }
      if (keyToken === undefined || keyToken === '=') continue;
      if (merged.has(keyToken)) twice.add(keyToken);
      held.set(keyToken, (held.get(keyToken) ?? 0) + 1);
      merged.set(keyToken, record);
      const decided = new Set<string>();
      for (const cell of cells) {
        const name = columnOf.get(cell.c);
        if (name !== undefined && typed.has(`${r}:${cell.c}`)) decided.add(name);
      }
      if (decided.size) typedIn.set(keyToken, decided);
      if (keyCols.some((c) => typed.has(`${r}:${c}`))) typedKeys.push(keyToken);
    }
  }
  const loose = new Set([...fromMain.loose, ...fromDraft.loose]);
  const expected = new Set<string>();
  /** Holds the merged record under one of `keys` to the cells the versions give; says what differs. */
  const hold = (
    label: string,
    keys: string[],
    cell: (name: string) => Array<string | undefined>,
  ) => {
    for (const k of keys) expected.add(k);
    const at = keys.find((k) => merged.has(k));
    if (at === undefined) {
      // a record whose key a person typed is that record, as decided
      if (typedKeys.length) {
        expected.add(must(typedKeys.shift(), 'a typed key'));
        return;
      }
      say(`the record ${label} is not in the merged file`);
      return;
    }
    if (twice.has(at)) return;
    const record = must(merged.get(at), 'a record found');
    const decided = typedIn.get(at);
    for (const name of names) {
      if (keyNames.includes(name) || decided?.has(name)) continue;
      const allowed = cell(name);
      const got = record.get(name);
      if (got === '=' || allowed.includes('=')) continue;
      if (!allowed.includes(got))
        say(
          `the record ${label} holds ${shown(got)} under "${name}", where the three versions give ${allowed.map(shown).join(' or ')} for it`,
        );
    }
  };
  // each side's record of a starting point's key
  const sideRecord = (side: Keyed, follow: { identity: Map<string, string> }) => {
    const out = new Map<string, { key: string; record: Map<string, string | undefined> }>();
    for (const [k, baseKey] of follow.identity)
      out.set(baseKey, { key: k, record: must(side.get(k), 'a record followed') });
    return out;
  };
  const mainOf = sideRecord(main, fromMain);
  const draftOf = sideRecord(draft, fromDraft);
  const same = (x: Map<string, string | undefined>, y: Map<string, string | undefined>) =>
    names.every((name) => x.get(name) === y.get(name));
  for (const [k, b] of base) {
    const m = mainOf.get(k);
    const d = draftOf.get(k);
    if (loose.has(k)) {
      // a record that cannot be held to its cells is still a version's: under the key a side
      // gave it, it is no record "in none of the three versions" (the nineteenth review, should 3)
      for (const kept of [m, d]) if (kept) expected.add(kept.key);
      continue;
    }
    const label = shown(k);
    if (m && d) {
      const keys = threeWay(k, m.key, d.key).filter((one): one is string => one !== undefined);
      hold(label, keys, (name) => threeWay(b.get(name), m.record.get(name), d.record.get(name)));
    } else if (!m && !d) {
      if (merged.has(k) && !twice.has(k))
        say(`the record ${label}, deleted on both sides, is still in the merged file`);
    } else {
      // deleted on one side: gone, unless the other side changed it (then asked: gone or kept)
      const kept = must(m ?? d, 'a side keeping the record');
      if (same(kept.record, b)) {
        if (merged.has(kept.key) && !twice.has(kept.key) && !loose.has(kept.key))
          say(
            `the record ${label}, deleted on ${m ? 'the draft' : 'Main'}, is still in the merged file`,
          );
      } else expected.add(kept.key);
    }
  }
  // records a side added (under a key the starting point does not have, and not a renamed one)
  const addedBy = (side: Keyed, follow: { identity: Map<string, string> }) =>
    [...side.keys()].filter((k) => !follow.identity.has(k) && !loose.has(k));
  const addedMain = addedBy(main, fromMain);
  const addedDraft = new Set(addedBy(draft, fromDraft));
  for (const k of addedMain) {
    const m = must(main.get(k), 'a record added');
    const d = addedDraft.has(k) ? draft.get(k) : undefined;
    addedDraft.delete(k);
    hold(shown(k), [k], (name) =>
      d && d.get(name) !== m.get(name) ? [m.get(name), d.get(name)] : [m.get(name)],
    );
  }
  for (const k of addedDraft) {
    const d = must(draft.get(k), 'a record added');
    hold(shown(k), [k], (name) => [d.get(name)]);
  }
  // a key the versions themselves give two records: each side set a different record's key to the
  // same value (Main row 3 to 5, the draft row 5 to 5), or a side added a record under a key the
  // other side gave an existing one. The merge keeps both, as it should: no fault (the
  // twenty-second review, should 4). Counted from each record's key as the three versions give it
  // when they agree on one, and the keys records were added under
  const foreseen = new Map<string, number>();
  const foresee = (k: string) => foreseen.set(k, (foreseen.get(k) ?? 0) + 1);
  for (const k of base.keys()) {
    const keys = threeWay(k, mainOf.get(k)?.key ?? k, draftOf.get(k)?.key ?? k);
    const [only] = keys;
    if (keys.length === 1 && only !== undefined && (mainOf.has(k) || draftOf.has(k))) foresee(only);
  }
  for (const k of addedMain) foresee(k);
  for (const k of addedDraft) foresee(k);
  for (const k of twice)
    if (
      !loose.has(k) &&
      !keptTwice.has(k) &&
      (held.get(k) ?? 0) > Math.max(1, foreseen.get(k) ?? 0)
    )
      counted(`the record ${shown(k)} is in the merged file twice`);
  for (const k of merged.keys())
    if (!expected.has(k) && !loose.has(k) && !base.has(k))
      say(`the record ${shown(k)} is in the merged file, but in none of the three versions`);
  if (!findings.length) return [];
  const listed = findings.slice(0, MOST_SAID);
  const more = findings.length - listed.length;
  return [
    `Sheet "${sheetName}", its records found by their "${key}" without the merge's pairing of rows: ${listed.join('; ')}${more ? `; and ${more} more` : ''}.`,
  ];
}

/**
 * The records of each sheet in the merged file, found by key in each version
 * without the merge's pairing of rows, against what the three versions give
 * for each key: one sentence per sheet with a difference.
 */
/** A workbook's sheets by name, lower-cased. */
function named(workbook: WorkbookModel): Map<string, SheetModel> {
  return new Map(workbook.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet]));
}

export function checkRecordsByKey(
  base: WorkbookModel,
  main: WorkbookModel,
  draft: WorkbookModel,
  merged: WorkbookModel,
  conflicts: MergeConflict[],
): string[] {
  const [inMain, inDraft, inMerged] = [named(main), named(draft), named(merged)];
  const readAnotherWay = new Set(
    conflicts.filter((one) => ROW_READINGS.has(one.kind)).map((one) => one.sheet.toLowerCase()),
  );
  // columns of the starting point a decision kept or deleted whole (`col|sheet|column`): a cell
  // there may hold what the decision left, not what the three versions give
  // keys both sides added, kept twice by a decision (merge-axis.ts `sameKeyAdded`), by base sheet
  const keptTwice = new Map<string, Set<string>>();
  for (const one of conflicts) {
    if (!(one.id ?? '').startsWith('rowaddadd|') || one.resolution !== 'both') continue;
    const [, sheet, , , ...key] = one.id.split('|');
    const set = keptTwice.get(sheet.toLowerCase()) ?? new Set<string>();
    keptTwice.set(sheet.toLowerCase(), set.add(key.join('|')));
  }
  // cells a person typed a value into, by merged sheet (`r:c`): decided, as typed
  const typed = new Map<string, Set<string>>();
  for (const one of conflicts) {
    if (one.kind !== 'cell' || !one.resolution || typedText(one.resolution) === undefined) continue;
    const at = /^([A-Za-z]{1,3})(\d+)$/.exec(one.location ?? '');
    if (!at) continue;
    const set = typed.get(one.sheet.toLowerCase()) ?? new Set<string>();
    typed.set(one.sheet.toLowerCase(), set.add(`${at[2]}:${lettersToCol(at[1])}`));
  }
  const decidedColumns = new Map<string, Set<number>>();
  for (const one of conflicts) {
    if (!one.kind.startsWith('col-')) continue;
    const sheet = one.sheet.toLowerCase();
    const column = /^col\|.*\|(\d+)$/.exec(one.id)?.[1];
    if (column === undefined) readAnotherWay.add(sheet);
    else {
      const set = decidedColumns.get(sheet) ?? new Set<number>();
      decidedColumns.set(sheet, set.add(Number(column)));
    }
  }
  const out: string[] = [];
  for (const sheet of base.sheets) {
    const name = sheet.name.toLowerCase();
    const [m, d, w] = [inMain.get(name), inDraft.get(name), inMerged.get(name)];
    if (!m || !d || !w) continue;
    const sheets = { base: sheet, main: m, draft: d, merged: w };
    out.push(
      ...checkSheet(
        sheets,
        decidedColumns.get(name) ?? new Set(),
        readAnotherWay.has(name),
        typed.get(w.name.toLowerCase()),
        keptTwice.get(name),
      ),
    );
  }
  return out;
}
