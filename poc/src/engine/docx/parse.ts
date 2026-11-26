/**
 * .docx -> flat list of blocks (paragraphs and tables) with plain text, the
 * paragraph style and simple run formatting. We never diff XML or runs (Word
 * re-splits runs on every save); we diff the visible text.
 */
import JSZip from 'jszip';
import { DOMParser } from '@xmldom/xmldom';

export interface DocRun { text: string; b?: boolean; i?: boolean; u?: boolean }

export interface DocBlock {
  index: number;
  kind: 'p' | 'table';
  text: string;
  style?: string;
  /** 0 = title, 1..6 = heading level */
  level?: number;
  numbered?: boolean;
  align?: string;
  runs?: DocRun[];
  rows?: string[][];
}

export interface DocModel {
  blocks: DocBlock[];
}

type El = Element;

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

export function childElements(node: Node): El[] {
  const out: El[] = [];
  for (let n = node.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as El);
  return out;
}

function attr(el: El | undefined, name: string): string | undefined {
  if (!el) return undefined;
  return el.getAttribute(name) ?? el.getAttribute(name.replace(/^w:/, '')) ?? undefined;
}

function isOn(el: El | undefined): boolean {
  if (!el) return false;
  const v = attr(el, 'w:val');
  return v === undefined || v === null || v === '' || !/^(0|false|off|none)$/i.test(v);
}

function firstChild(el: El | undefined, name: string): El | undefined {
  if (!el) return undefined;
  return childElements(el).find((c) => c.nodeName === name);
}

/** Visible text of a paragraph-like element, collecting runs with formatting. */
export function paragraphText(p: El): { text: string; runs: DocRun[] } {
  const runs: DocRun[] = [];
  const walk = (node: El, inDel: boolean) => {
    for (const c of childElements(node)) {
      const name = c.nodeName;
      if (name === 'w:del' || name === 'w:moveFrom') continue; // tracked deletions are not visible
      if (name === 'w:pPr' || name === 'w:rPr' || name === 'w:instrText' || name === 'w:fldChar') continue;
      if (name === 'w:r') {
        const rPr = firstChild(c, 'w:rPr');
        const fmt = { b: isOn(firstChild(rPr, 'w:b')) || undefined, i: isOn(firstChild(rPr, 'w:i')) || undefined, u: (firstChild(rPr, 'w:u') && attr(firstChild(rPr, 'w:u'), 'w:val') !== 'none') || undefined };
        let text = '';
        for (const t of childElements(c)) {
          if (t.nodeName === 'w:t') text += t.textContent ?? '';
          else if (t.nodeName === 'w:tab') text += '\t';
          else if (t.nodeName === 'w:br' || t.nodeName === 'w:cr') text += '\n';
          else if (t.nodeName === 'w:noBreakHyphen') text += '-';
        }
        if (text) {
          const prev = runs[runs.length - 1];
          if (prev && prev.b === fmt.b && prev.i === fmt.i && prev.u === fmt.u) prev.text += text;
          else runs.push({ text, ...fmt });
        }
        continue;
      }
      walk(c, inDel);
    }
  };
  walk(p, false);
  return { text: runs.map((r) => r.text).join(''), runs };
}

export async function loadDocx(buf: Buffer | Uint8Array): Promise<{ zip: JSZip; doc: Document; body: El }> {
  const zip = await JSZip.loadAsync(buf);
  const xml = await zip.file('word/document.xml')?.async('string');
  if (!xml) throw new Error('Not a Word document (word/document.xml missing)');
  const doc = new DOMParser().parseFromString(xml, 'text/xml') as unknown as Document;
  const body = doc.getElementsByTagName('w:body')[0] as El | undefined;
  if (!body) throw new Error('Word document has no body');
  return { zip, doc, body };
}

/**
 * Top-level content elements of the body (paragraphs, tables, content controls).
 * Documents with tracked changes are read as if all changes were accepted, so a
 * paragraph whose paragraph mark is a tracked deletion is left out.
 */
export function bodyBlocks(body: El): El[] {
  return childElements(body).filter((c) => c.nodeName !== 'w:sectPr' && c.nodeName !== 'w:bookmarkStart' && c.nodeName !== 'w:bookmarkEnd' && !markDeleted(c));
}

function markDeleted(p: El): boolean {
  if (p.nodeName !== 'w:p') return false;
  const pPr = childElements(p).find((k) => k.nodeName === 'w:pPr');
  const rPr = pPr ? childElements(pPr).find((k) => k.nodeName === 'w:rPr') : undefined;
  return !!rPr && childElements(rPr).some((k) => k.nodeName === 'w:del');
}

export function blockFromElement(el: El, index: number): DocBlock {
  if (el.nodeName === 'w:tbl') {
    const rows: string[][] = [];
    for (const tr of childElements(el).filter((c) => c.nodeName === 'w:tr')) {
      rows.push(childElements(tr).filter((c) => c.nodeName === 'w:tc').map((tc) =>
        childElements(tc).filter((p) => p.nodeName === 'w:p').map((p) => paragraphText(p).text).join('\n')));
    }
    return { index, kind: 'table', text: rows.map((r) => r.join(' | ')).join('\n'), rows };
  }
  const pPr = firstChild(el, 'w:pPr');
  const style = attr(firstChild(pPr, 'w:pStyle'), 'w:val');
  const { text, runs } = paragraphText(el);
  const block: DocBlock = { index, kind: 'p', text, runs };
  if (style) block.style = style;
  const hm = style ? /^heading\s?(\d)$/i.exec(style) : null;
  if (hm) block.level = parseInt(hm[1], 10);
  else if (style && /^title$/i.test(style)) block.level = 0;
  if (firstChild(pPr, 'w:numPr')) block.numbered = true;
  const jc = attr(firstChild(pPr, 'w:jc'), 'w:val');
  if (jc) block.align = jc;
  return block;
}

export async function parseDocx(buf: Buffer | Uint8Array): Promise<DocModel> {
  const { body } = await loadDocx(buf);
  return { blocks: bodyBlocks(body).map((el, i) => blockFromElement(el, i)) };
}
