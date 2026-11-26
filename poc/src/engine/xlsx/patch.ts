/**
 * Lossless writer: patch Main's original .xlsx package instead of regenerating it.
 *
 * - Every zip entry we do not need to touch is copied byte for byte (charts,
 *   drawings, pivot tables, images, macros, styles, shared strings, themes...).
 * - Sheets whose rows did not move: only the changed <c> elements are rewritten.
 * - Sheets where rows were inserted or deleted (and that use only supported
 *   features): <sheetData> is regenerated with each cell keeping its original
 *   style index, and every address stored elsewhere in that sheet (merged
 *   cells, conditional formats, data validation, hyperlinks, autofilter,
 *   drawing anchors) plus chart series and defined names pointing at it are
 *   shifted the same way Excel would.
 * - calcChain.xml is dropped and Excel is asked to recalculate on open.
 *
 * Anything we cannot patch safely (sheets added/removed/renamed, columns
 * inserted/deleted, tables, comments, array formulas, x14 extensions on a
 * restructured sheet...) returns a reason, and the caller falls back to the
 * ExcelJS rebuild, which is reported to the user.
 */
import JSZip from 'jszip';
import { colToLetters, lettersToCol, parseRange, toA1 } from './a1';
import { AxisMap, refText, rewriteRefs, transformFormula, type SheetTransform } from './formula';
import type { MergePlan, Origin, PlanSheet } from './merge';
import { cellKey, type CellModel, type CellValue, type SheetModel, type WorkbookModel } from './types';
import { dateToSerial, valuesEqual } from './values';
import { StyleImporter } from './styles';

export interface PatchResult {
  ok: true;
  buffer: Buffer;
  /** package parts whose bytes changed */
  touched: string[];
  restructured: string[];
  notices: string[];
}
export interface PatchRefusal { ok: false; reason: string }

const REL_WORKSHEET = /\/worksheet$/;

// ------------------------------------------------------------------ small XML helpers

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const unesc = (s: string) => s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');

function attrsOf(text: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const m of text.matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g)) out[m[1]] = m[2];
  return out;
}
/** Set (or remove with null) one attribute in an attribute string, keeping the others in order. */
function setAttr(text: string, name: string, value: string | null): string {
  const re = new RegExp(`(\\s)${name.replace(/[.:]/g, '\\$&')}\\s*=\\s*"[^"]*"`);
  if (re.test(text)) return value === null ? text.replace(re, '') : text.replace(re, `$1${name}="${value}"`);
  return value === null ? text : `${text} ${name}="${value}"`;
}

interface XCell { r: number; c: number; attrText: string; inner: string | null; raw: string }
interface XRow { r: number; attrText: string; cells: XCell[]; raw: string }

function parseSheetData(inner: string): XRow[] | null {
  const rows: XRow[] = [];
  let lastRow = 0;
  const rowRe = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
  let consumed = 0;
  for (const m of inner.matchAll(rowRe)) {
    if (inner.slice(consumed, m.index).trim()) return null; // unexpected content between rows
    consumed = m.index! + m[0].length;
    const a = attrsOf(m[1]);
    const r = a.r ? parseInt(a.r, 10) : lastRow + 1;
    lastRow = r;
    const cells: XCell[] = [];
    let lastCol = 0;
    if (m[3] !== undefined) {
      let cc = 0;
      for (const cm of m[3].matchAll(/<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g)) {
        if (m[3].slice(cc, cm.index).trim()) return null;
        cc = cm.index! + cm[0].length;
        const ca = attrsOf(cm[1]);
        let c = lastCol + 1;
        if (ca.r) {
          const mm = /^([A-Z]+)(\d+)$/.exec(ca.r);
          if (!mm) return null;
          c = lettersToCol(mm[1]);
        }
        lastCol = c;
        cells.push({ r, c, attrText: cm[1], inner: cm[3] ?? null, raw: cm[0] });
      }
      if (m[3].slice(cc).trim()) return null;
    }
    rows.push({ r, attrText: m[1], cells, raw: m[0] });
  }
  if (inner.slice(consumed).trim()) return null;
  return rows;
}

function sharedInfo(cell: XCell): { type?: string; si?: string; ref?: string } | null {
  if (!cell.inner) return null;
  const m = /<f\b([^>]*)/.exec(cell.inner);
  if (!m) return null;
  const a = attrsOf(m[1]);
  return { type: a.t, si: a.si, ref: a.ref };
}

function numberText(n: number): string {
  return Number.isFinite(n) ? String(n) : '0';
}

/** XML for one cell. `keep` carries attributes to preserve (s, plus others when the formula is unchanged). */
function cellXml(addr: string, cell: CellModel | undefined, keepAttrs: string): string {
  let attrs = setAttr(setAttr(keepAttrs, 'r', null), 't', null);
  attrs = ` r="${addr}"${attrs.trim() ? ' ' + attrs.trim() : ''}`;
  if (!cell || (!cell.formula && (cell.value === null || cell.value === ''))) return `<c${attrs}/>`;
  const v = cell.value;
  const valueParts = (val: CellValue): { t: string | null; v: string | null } => {
    if (val === null || val === undefined) return { t: null, v: null };
    if (typeof val === 'number') return { t: null, v: numberText(val) };
    if (typeof val === 'boolean') return { t: 'b', v: val ? '1' : '0' };
    if (typeof val === 'string') return { t: cell.formula ? 'str' : 'inlineStr', v: val };
    if ('error' in val) return { t: 'e', v: val.error };
    return { t: null, v: numberText(dateToSerial(new Date(val.date))) };
  };
  const { t, v: vt } = valueParts(v);
  const tAttr = t ? ` t="${t}"` : '';
  if (cell.formula) {
    return `<c${attrs}${tAttr}><f>${esc(cell.formula)}</f>${vt !== null ? `<v>${esc(vt)}</v>` : ''}</c>`;
  }
  if (t === 'inlineStr') return `<c${attrs}${tAttr}><is><t xml:space="preserve">${esc(vt!)}</t></is></c>`;
  return `<c${attrs}${tAttr}><v>${esc(vt!)}</v></c>`;
}

function sameContent(a: CellModel | undefined, b: CellModel | undefined): boolean {
  const ea = !a || (!a.formula && (a.value === null || a.value === ''));
  const eb = !b || (!b.formula && (b.value === null || b.value === ''));
  if (ea || eb) return ea && eb;
  if ((a!.formula ?? '') !== (b!.formula ?? '')) return false;
  if (typeof a!.value !== typeof b!.value) return a!.formula ? valuesEqual(a!.value, b!.value) : false;
  return valuesEqual(a!.value, b!.value);
}

// ------------------------------------------------------------------ package

interface Pkg {
  zip: JSZip;
  workbookPath: string;
  sheetPaths: Map<string, string>; // sheet name -> part path
  order: string[];
}

function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = `${baseDir}/${target}`.split('/');
  const out: string[] = [];
  for (const p of parts) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); }
  return out.join('/');
}

function relsPathFor(part: string): string {
  const i = part.lastIndexOf('/');
  return `${part.slice(0, i)}/_rels/${part.slice(i + 1)}.rels`;
}

async function readRels(zip: JSZip, part: string): Promise<Array<{ id: string; type: string; target: string; mode?: string }>> {
  const xml = await zip.file(relsPathFor(part))?.async('string');
  if (!xml) return [];
  return [...xml.matchAll(/<Relationship\b([^>]*?)\/?>/g)].map((m) => {
    const a = attrsOf(m[1]);
    return { id: a.Id, type: a.Type, target: a.Target, mode: a.TargetMode };
  });
}

async function openPackage(buf: Buffer): Promise<Pkg | null> {
  const zip = await JSZip.loadAsync(buf);
  const ct = await zip.file('[Content_Types].xml')?.async('string');
  if (!ct) return null;
  const rootRels = await zip.file('_rels/.rels')?.async('string');
  const officeDoc = rootRels
    ? [...rootRels.matchAll(/<Relationship\b([^>]*?)\/?>/g)].map((m) => attrsOf(m[1])).find((a) => /\/officeDocument$/.test(a.Type ?? ''))
    : undefined;
  const workbookPath = officeDoc ? resolveTarget('', officeDoc.Target) : 'xl/workbook.xml';
  const wb = await zip.file(workbookPath)?.async('string');
  if (!wb) return null;
  const wbRels = await readRels(zip, workbookPath);
  const dir = workbookPath.slice(0, workbookPath.lastIndexOf('/'));
  const sheetPaths = new Map<string, string>();
  const order: string[] = [];
  for (const m of wb.matchAll(/<sheet\b([^>]*?)\/?>/g)) {
    const a = attrsOf(m[1]);
    const rid = a['r:id'] ?? Object.entries(a).find(([k]) => k.endsWith(':id'))?.[1];
    const rel = wbRels.find((r) => r.id === rid);
    if (!rel || !REL_WORKSHEET.test(rel.type)) return null; // chartsheets / dialog sheets: not supported here
    const name = unesc(a.name);
    sheetPaths.set(name, resolveTarget(dir, rel.target));
    order.push(name);
  }
  return { zip, workbookPath, sheetPaths, order };
}

// ------------------------------------------------------------------ main entry

export interface PatchInput {
  /** Main's original package (the template) */
  main: Buffer;
  /** the draft's package, used only to copy style indexes when styles are identical */
  branch?: Buffer;
  /** Main as a model (as parsed from `main`) */
  mainModel: WorkbookModel;
  /** the result to write (merged, values recalculated) */
  model: WorkbookModel;
  plan: MergePlan;
}

function identityOrigins(origins: Origin[], side: 'main'): boolean {
  return origins.every((o, i) => o[side] === i + 1);
}

function originAxisMap(origins: Origin[], srcLen: number): AxisMap {
  const map = new Array<number>(srcLen + 1).fill(0);
  origins.forEach((o, i) => { if (o.main !== undefined && o.main <= srcLen) map[o.main] = i + 1; });
  return new AxisMap(map, origins.length - srcLen);
}

export async function patchXlsx(input: PatchInput): Promise<PatchResult | PatchRefusal> {
  const pkg = await openPackage(input.main);
  if (!pkg) return { ok: false, reason: 'the package layout was not recognised' };
  const { zip } = pkg;
  const plan = input.plan;
  // ---- eligibility
  if (plan.sheets.length !== pkg.order.length) return { ok: false, reason: 'sheets were added or removed' };
  for (let i = 0; i < plan.sheets.length; i++) {
    const ps = plan.sheets[i];
    if (ps.kind === 'branch' || ps.mainName !== pkg.order[i] || ps.name !== ps.mainName) return { ok: false, reason: 'sheets were added, removed, renamed or reordered' };
    if (!identityOrigins(ps.cols, 'main')) return { ok: false, reason: `columns were inserted or deleted on “${ps.name}”` };
  }
  const branchPkg = input.branch ? await openPackage(input.branch) : null;
  let branchStylesSame = false;
  // draft styles are copied into Main's style table when the two tables differ
  let importer: StyleImporter | null = null;
  if (branchPkg) {
    const a = await zip.file('xl/styles.xml')?.async('nodebuffer');
    const b = await branchPkg.zip.file('xl/styles.xml')?.async('nodebuffer');
    branchStylesSame = !!a && !!b && a.equals(b);
    if (a && b && !branchStylesSame) importer = new StyleImporter(a.toString('utf8'), b.toString('utf8'));
  }
  const branchStyle = (attrText: string): string | undefined => {
    const s = attrsOf(attrText).s;
    if (branchStylesSame) return s;
    return importer?.importXf(s);
  };
  const notices: string[] = [];
  const touched: string[] = [];
  const restructured: string[] = [];
  // transforms for sheets whose rows moved (main coordinates -> result coordinates)
  const transforms = new Map<string, SheetTransform>();
  for (const ps of plan.sheets) {
    const ms = input.mainModel.sheets.find((s) => s.name === ps.mainName)!;
    if (!identityOrigins(ps.rows, 'main')) {
      transforms.set(ps.name.toLowerCase(), { newName: ps.name, rows: originAxisMap(ps.rows, Math.max(ms.rowCount, ps.rows.reduce((m, o) => Math.max(m, o.main ?? 0), 0))), cols: AxisMap.identity() });
    }
  }
  const lookup = (n: string) => transforms.get(n.toLowerCase());
  const shiftRefs = (text: string, ownSheet: string) => transformFormula(text, ownSheet, (n) => lookup(n) ?? undefined);

  // ---- refuse structural patches on sheets with features we do not shift
  for (const ps of plan.sheets) {
    if (!transforms.has(ps.name.toLowerCase())) continue;
    const xml = await zip.file(pkg.sheetPaths.get(ps.mainName!)!)!.async('string');
    for (const [needle, what] of [
      ['<tableParts', 'Excel tables'], ['<legacyDrawing', 'cell comments'], ['x14:conditionalFormatting', 'extended conditional formats'],
      ['x14:dataValidation', 'extended data validation'], ['sparkline', 'sparklines'], ['<oleObjects', 'embedded objects'], ['<controls', 'form controls'],
    ] as const) {
      if (xml.includes(needle)) return { ok: false, reason: `rows moved on “${ps.name}”, which has ${what}` };
    }
    for (const f of Object.keys(zip.files)) {
      if (/pivotCacheDefinition\d*\.xml$/.test(f)) {
        const pc = await zip.file(f)!.async('string');
        if (pc.includes(`sheet="${esc(ps.name)}"`)) return { ok: false, reason: `rows moved on “${ps.name}”, which feeds a pivot table` };
      }
    }
  }

  // ---- sheets
  for (const ps of plan.sheets) {
    const path = pkg.sheetPaths.get(ps.mainName!)!;
    const xml = await zip.file(path)!.async('string');
    const ms = input.mainModel.sheets.find((s) => s.name === ps.mainName)!;
    const ts = input.model.sheets.find((s) => s.name === ps.name)!;
    const sd = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(xml);
    if (!sd) return { ok: false, reason: `could not read the cells of “${ps.name}”` };
    const rows = parseSheetData(sd[1] ?? '');
    if (!rows) return { ok: false, reason: `unusual cell markup on “${ps.name}”` };
    const structural = transforms.has(ps.name.toLowerCase());
    const branchSheetPath = branchPkg && ps.branchName ? branchPkg.sheetPaths.get(ps.branchName) : undefined;
    const branchCells = new Map<string, XCell>();
    if (branchPkg && branchSheetPath && (branchStylesSame || importer)) {
      const bx = await branchPkg.zip.file(branchSheetPath)!.async('string');
      const bsd = /<sheetData\b[^>]*?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(bx);
      for (const row of (bsd ? parseSheetData(bsd[1] ?? '') : null) ?? []) for (const cell of row.cells) branchCells.set(cellKey(cell.r, cell.c), cell);
    }
    const branchCell = (r: number, c: number) => branchCells.get(cellKey(r, c));
    let skippedStyles = 0;

    let newInner: string;
    let changedAny = false;
    if (!structural) {
      // ---- cell patch
      const byRow = new Map(rows.map((r) => [r.r, r]));
      const want = new Map<number, Map<number, { cell: CellModel | undefined; styleAttr?: string }>>();
      const mark = (r: number, c: number, cell: CellModel | undefined, styleAttr?: string) => {
        if (!want.has(r)) want.set(r, new Map());
        want.get(r)!.set(c, { cell, styleAttr });
      };
      const keys = new Set([...Object.keys(ms.cells), ...Object.keys(ts.cells)]);
      for (const k of keys) {
        const a = ms.cells[k], b = ts.cells[k];
        const [r, c] = k.split(':').map(Number);
        const sf = ps.styleFrom[k];
        const fromBranch = sf?.side === 'branch' && ((b?.numFmt ?? '') !== (a?.numFmt ?? '') || (b?.styleKey ?? '') !== (a?.styleKey ?? ''));
        if (sameContent(a, b) && !fromBranch) continue;
        let styleAttr: string | undefined;
        if (fromBranch) {
          const bc = branchCell(sf.r, sf.c);
          if (bc) styleAttr = branchStyle(bc.attrText) ?? '0';
          else skippedStyles++;
        }
        mark(r, c, b, styleAttr);
      }
      // a touched cell inside a shared-formula group: write the whole group out explicitly
      const groups = new Map<string, XCell[]>();
      for (const row of rows) for (const cell of row.cells) {
        const si = sharedInfo(cell);
        if (si?.type === 'array' && want.get(cell.r)?.has(cell.c)) return { ok: false, reason: `an array formula on “${ps.name}” changed` };
        if (si?.type === 'shared' && si.si !== undefined) groups.set(si.si, [...(groups.get(si.si) ?? []), cell]);
      }
      for (const members of groups.values()) {
        if (!members.some((m) => want.get(m.r)?.has(m.c))) continue;
        for (const m of members) if (!want.get(m.r)?.has(m.c)) mark(m.r, m.c, ts.cells[cellKey(m.r, m.c)]);
      }
      if (!want.size) continue;
      changedAny = true;
      const allRows = new Set([...byRow.keys(), ...want.keys()]);
      const out: string[] = [];
      for (const r of [...allRows].sort((x, y) => x - y)) {
        const row = byRow.get(r);
        const w = want.get(r);
        if (row && !w) { out.push(row.raw); continue; }
        const cells = new Map<number, string>();
        for (const cell of row?.cells ?? []) cells.set(cell.c, cell.raw);
        for (const [c, { cell, styleAttr }] of w!) {
          const existing = row?.cells.find((x) => x.c === c);
          let keep = existing ? existing.attrText : '';
          // formula changed: dynamic-array metadata no longer applies
          keep = setAttr(setAttr(keep, 'cm', null), 'vm', null);
          if (styleAttr !== undefined) keep = setAttr(keep, 's', styleAttr);
          cells.set(c, cellXml(toA1(r, c), cell, keep));
        }
        const rowAttrs = setAttr(setAttr(row ? row.attrText : '', 'r', String(r)), 'spans', null);
        const body = [...cells.entries()].sort((x, y) => x[0] - y[0]).map(([, x]) => x).join('');
        out.push(`<row${rowAttrs.startsWith(' ') ? rowAttrs : ' ' + rowAttrs}>${body}</row>`);
      }
      newInner = out.join('');
    } else {
      // ---- rows moved: regenerate sheetData, keeping each cell's style index
      changedAny = true;
      restructured.push(ps.name);
      const mainRow = new Map(rows.map((r) => [r.r, r]));
      const out: string[] = [];
      for (let k = 0; k < ps.rows.length; k++) {
        const o = ps.rows[k];
        const R = k + 1;
        const tmpl = o.main !== undefined ? mainRow.get(o.main)
          : (() => { // a new row: take row formatting from the nearest Main row above it
            for (let j = k - 1; j >= 0; j--) if (ps.rows[j].main !== undefined) return mainRow.get(ps.rows[j].main!);
            return undefined;
          })();
        const cellsOut: string[] = [];
        const cols = new Set<number>();
        for (const cell of Object.values(ts.cells)) if (cell.r === R) cols.add(cell.c);
        if (o.main !== undefined) for (const c of mainRow.get(o.main)?.cells ?? []) cols.add(c.c);
        for (const c of [...cols].sort((x, y) => x - y)) {
          const key = cellKey(R, c);
          const sf = ps.styleFrom[key];
          let s: string | undefined;
          if (o.main !== undefined) s = attrsOf(mainRow.get(o.main)?.cells.find((x) => x.c === c)?.attrText ?? '').s;
          if (sf?.side === 'branch') {
            const bc = branchCell(sf.r, sf.c);
            if (bc) s = branchStyle(bc.attrText) ?? s;
            else if (o.main === undefined) skippedStyles++;
          } else if (o.main === undefined && sf?.side === 'main') {
            s = attrsOf(mainRow.get(sf.r)?.cells.find((x) => x.c === sf.c)?.attrText ?? '').s;
          }
          if (s === undefined && o.main === undefined && tmpl) s = attrsOf(tmpl.cells.find((x) => x.c === c)?.attrText ?? '').s;
          const cell = ts.cells[key];
          if (!cell && s === undefined) continue;
          cellsOut.push(cellXml(toA1(R, c), cell, s !== undefined ? ` s="${s}"` : ''));
        }
        let rowAttrs = tmpl ? tmpl.attrText : '';
        rowAttrs = setAttr(setAttr(rowAttrs, 'r', String(R)), 'spans', null);
        if (!cellsOut.length && !tmpl) continue;
        out.push(`<row${rowAttrs.startsWith(' ') ? rowAttrs : ' ' + rowAttrs}>${cellsOut.join('')}</row>`);
      }
      newInner = out.join('');
    }
    if (!changedAny) continue;
    if (skippedStyles) notices.push(`${skippedStyles} cell${skippedStyles === 1 ? '' : 's'} on “${ps.name}” kept Main’s formatting because the draft’s style table differs.`);
    let newXml = xml.slice(0, sd.index) + `<sheetData>${newInner}</sheetData>` + xml.slice(sd.index + sd[0].length);
    if (structural) newXml = shiftSheetRanges(newXml, ps.name, shiftRefs);
    newXml = updateDimension(newXml, ts);
    zip.file(path, newXml);
    touched.push(path);
    if (structural) {
      const drawingIds = [...newXml.matchAll(/<drawing\b[^>]*r:id="([^"]+)"/g)].map((m) => m[1]);
      if (drawingIds.length) {
        const rels = await readRels(zip, path);
        for (const id of drawingIds) {
          const rel = rels.find((r) => r.id === id);
          if (!rel) continue;
          const dpath = resolveTarget(path.slice(0, path.lastIndexOf('/')), rel.target);
          const dxml = await zip.file(dpath)?.async('string');
          if (!dxml) continue;
          const t = transforms.get(ps.name.toLowerCase())!;
          const shifted = dxml.replace(/(<xdr:(?:from|to)>[\s\S]*?<xdr:row>)(\d+)(<\/xdr:row>)/g, (_m, a, n, b) => {
            const nr = t.rows.rangeStart(+n + 1, +n + 1) ?? t.rows.get(+n + 1) ?? +n + 1;
            return `${a}${nr - 1}${b}`;
          });
          if (shifted !== dxml) { zip.file(dpath, shifted); touched.push(dpath); }
        }
      }
    }
  }

  // ---- styles copied over from the draft
  if (importer?.changed) {
    zip.file('xl/styles.xml', importer.xml());
    touched.push('xl/styles.xml');
  }

  // ---- references to moved rows stored outside the sheets: charts and defined names
  if (transforms.size) {
    for (const f of Object.keys(zip.files)) {
      if (!/^xl\/charts\/chart\d*\.xml$/.test(f)) continue;
      const cx = await zip.file(f)!.async('string');
      const nx = cx.replace(/<c:f>([\s\S]*?)<\/c:f>/g, (_m, t) => `<c:f>${esc(shiftRefs(unesc(t), '\u0000'))}</c:f>`);
      if (nx !== cx) { zip.file(f, nx); touched.push(f); }
    }
  }
  let wb = await zip.file(pkg.workbookPath)!.async('string');
  const wb0 = wb;
  if (transforms.size) {
    wb = wb.replace(/(<definedName\b[^>]*>)([\s\S]*?)(<\/definedName>)/g, (_m, a, t, b) => `${a}${esc(shiftRefs(unesc(t), '\u0000'))}${b}`);
  }
  if (touched.length) {
    // ask Excel to recalculate on open, and drop the (now stale) calculation chain
    if (/<calcPr\b/.test(wb)) wb = wb.replace(/<calcPr\b([^>]*?)(\/?)>/, (_m, a, close) => `<calcPr${setAttr(a, 'fullCalcOnLoad', '1')}${close}>`);
    else if (/<\/definedNames>/.test(wb)) wb = wb.replace('</definedNames>', '</definedNames><calcPr fullCalcOnLoad="1"/>');
    else wb = wb.replace('</sheets>', '</sheets><calcPr fullCalcOnLoad="1"/>');
    const chain = Object.keys(zip.files).find((f) => /calcChain\.xml$/.test(f));
    if (chain) {
      zip.remove(chain);
      const ct = await zip.file('[Content_Types].xml')!.async('string');
      zip.file('[Content_Types].xml', ct.replace(/<Override\b[^>]*calcChain\.xml"[^>]*\/>/, ''));
      const relsPath = relsPathFor(pkg.workbookPath);
      const wr = await zip.file(relsPath)!.async('string');
      zip.file(relsPath, wr.replace(/<Relationship\b[^>]*calcChain\.xml"[^>]*\/>/, ''));
      touched.push(chain, '[Content_Types].xml', relsPath);
    }
  }
  if (wb !== wb0) { zip.file(pkg.workbookPath, wb); touched.push(pkg.workbookPath); }
  const buffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  return { ok: true, buffer, touched: [...new Set(touched)], restructured, notices };
}

function updateDimension(xml: string, s: SheetModel): string {
  if (!s.rowCount || !s.colCount) return xml;
  return xml.replace(/<dimension\b([^>]*?)ref="([^"]*)"/, (_m, a) => `<dimension${a}ref="A1:${colToLetters(s.colCount)}${s.rowCount}"`);
}

/** Shift every stored address in a worksheet part whose rows moved. */
function shiftSheetRanges(xml: string, sheet: string, shift: (text: string, own: string) => string): string {
  const sqref = (list: string) => list.split(/\s+/).filter(Boolean).map((r) => {
    const t = shift(r, sheet);
    return t.includes('#REF!') ? '' : t;
  }).filter(Boolean).join(' ');
  const fixAttr = (tag: string, attr: string) => (x: string) =>
    x.replace(new RegExp(`(<${tag}\\b[^>]*?\\s${attr}=")([^"]*)(")`, 'g'), (_m, a, v, b) => `${a}${sqref(v)}${b}`);
  let out = xml;
  out = fixAttr('mergeCell', 'ref')(out);
  out = fixAttr('conditionalFormatting', 'sqref')(out);
  out = fixAttr('dataValidation', 'sqref')(out);
  out = fixAttr('hyperlink', 'ref')(out);
  out = fixAttr('autoFilter', 'ref')(out);
  out = out.replace(/<mergeCell\b[^>]*ref=""[^>]*\/>/g, '');
  out = out.replace(/(<(?:formula|formula1|formula2)>)([\s\S]*?)(<\/(?:formula|formula1|formula2)>)/g, (_m, a, t, b) => `${a}${esc(shift(unesc(t), sheet))}${b}`);
  // keep counts right after removals
  out = out.replace(/<mergeCells\b([^>]*?)count="\d+"([^>]*)>([\s\S]*?)<\/mergeCells>/, (_m, a, b, inner) => {
    const n = (inner.match(/<mergeCell\b/g) ?? []).length;
    return n ? `<mergeCells${a}count="${n}"${b}>${inner}</mergeCells>` : '';
  });
  return out;
}

export { refText, rewriteRefs, parseRange };
