/**
 * Copy cell styles from the draft's package into Main's package.
 *
 * A cell's look is an index into styles.xml (<cellXfs>), and each xf points at
 * a font, fill, border and number format. When the draft's styles.xml differs
 * from Main's (it usually does: the draft was saved by someone else), the
 * draft's index means nothing in Main's file. This finds or appends the same
 * font, fill, border, number format and xf in Main's styles.xml and returns
 * the index there, so a formatting change from the draft survives a merge.
 */

const attrsOf = (text: string): Record<string, string> => {
  const out: Record<string, string> = {};
  for (const m of text.matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g)) out[m[1]] = m[2];
  return out;
};

function setAttr(tag: string, name: string, value: string): string {
  const re = new RegExp(`(\\s)${name}\\s*=\\s*"[^"]*"`);
  if (re.test(tag)) return tag.replace(re, `$1${name}="${value}"`);
  return tag.replace(/^<(\w+)/, `<$1 ${name}="${value}"`);
}

interface Section { name: string; el: string; items: string[] }

function readSection(xml: string, name: string, el: string): Section | null {
  const m = new RegExp(`<${name}\\b[^>]*?(?:/>|>([\\s\\S]*?)</${name}>)`).exec(xml);
  if (!m) return null;
  const inner = m[1] ?? '';
  const items = [...inner.matchAll(new RegExp(`<${el}\\b[^>]*?/>|<${el}\\b[^>]*?>[\\s\\S]*?</${el}>`, 'g'))].map((x) => x[0]);
  return { name, el, items };
}

function writeSection(xml: string, s: Section): string {
  const body = `<${s.name} count="${s.items.length}">${s.items.join('')}</${s.name}>`;
  const re = new RegExp(`<${s.name}\\b[^>]*?(?:/>|>[\\s\\S]*?</${s.name}>)`);
  if (re.test(xml)) return xml.replace(re, () => body);
  // numFmts must be the first child of styleSheet
  return xml.replace(/(<styleSheet\b[^>]*>)/, (_m, open) => open + body);
}

export class StyleImporter {
  private t: Record<'numFmts' | 'fonts' | 'fills' | 'borders' | 'cellXfs', Section>;
  private s: Record<'numFmts' | 'fonts' | 'fills' | 'borders' | 'cellXfs', Section>;
  private cellStyleXfs: number;
  private cache = new Map<string, string | undefined>();
  changed = false;

  constructor(private targetXml: string, sourceXml: string) {
    const read = (xml: string) => ({
      numFmts: readSection(xml, 'numFmts', 'numFmt') ?? { name: 'numFmts', el: 'numFmt', items: [] },
      fonts: readSection(xml, 'fonts', 'font') ?? { name: 'fonts', el: 'font', items: [] },
      fills: readSection(xml, 'fills', 'fill') ?? { name: 'fills', el: 'fill', items: [] },
      borders: readSection(xml, 'borders', 'border') ?? { name: 'borders', el: 'border', items: [] },
      cellXfs: readSection(xml, 'cellXfs', 'xf') ?? { name: 'cellXfs', el: 'xf', items: [] },
    });
    this.t = read(targetXml);
    this.s = read(sourceXml);
    this.cellStyleXfs = readSection(targetXml, 'cellStyleXfs', 'xf')?.items.length ?? 1;
  }

  private findOrAdd(sec: 'fonts' | 'fills' | 'borders' | 'cellXfs', item: string): number {
    const i = this.t[sec].items.indexOf(item);
    if (i >= 0) return i;
    this.t[sec].items.push(item);
    this.changed = true;
    return this.t[sec].items.length - 1;
  }

  private numFmt(id: string | undefined): string {
    const n = Number(id ?? 0);
    if (n < 164) return String(n); // built-in formats share ids across files
    const src = this.s.numFmts.items.map(attrsOf).find((a) => Number(a.numFmtId) === n);
    if (!src) return '0';
    const existing = this.t.numFmts.items.map(attrsOf).find((a) => a.formatCode === src.formatCode);
    if (existing) return existing.numFmtId;
    const next = Math.max(163, ...this.t.numFmts.items.map((x) => Number(attrsOf(x).numFmtId) || 0)) + 1;
    this.t.numFmts.items.push(`<numFmt numFmtId="${next}" formatCode="${src.formatCode}"/>`);
    this.changed = true;
    return String(next);
  }

  /** Index in Main's cellXfs equivalent to the draft's style index `s` (undefined if the draft has no such style). */
  importXf(s: string | undefined): string | undefined {
    const key = s ?? '0';
    if (this.cache.has(key)) return this.cache.get(key);
    const xf = this.s.cellXfs.items[Number(key)];
    if (!xf) { this.cache.set(key, undefined); return undefined; }
    const open = /^<xf\b[^>]*?\/?>/.exec(xf)![0];
    const a = attrsOf(open);
    let tag = open;
    const sub = (sec: 'fonts' | 'fills' | 'borders', attr: string) => {
      if (a[attr] === undefined) return;
      const item = this.s[sec].items[Number(a[attr])];
      if (item !== undefined) tag = setAttr(tag, attr, String(this.findOrAdd(sec, item)));
    };
    sub('fonts', 'fontId'); sub('fills', 'fillId'); sub('borders', 'borderId');
    if (a.numFmtId !== undefined) tag = setAttr(tag, 'numFmtId', this.numFmt(a.numFmtId));
    if (a.xfId !== undefined && Number(a.xfId) >= this.cellStyleXfs) tag = setAttr(tag, 'xfId', '0');
    const out = String(this.findOrAdd('cellXfs', tag + xf.slice(open.length)));
    this.cache.set(key, out);
    return out;
  }

  xml(): string {
    let x = this.targetXml;
    for (const sec of ['numFmts', 'fonts', 'fills', 'borders', 'cellXfs'] as const) {
      if (sec === 'numFmts' && !this.t.numFmts.items.length) continue;
      x = writeSection(x, this.t[sec]);
    }
    return x;
  }
}
