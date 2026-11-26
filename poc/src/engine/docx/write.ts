/**
 * Writing documents: start from Main's .docx and rebuild the body from the
 * original paragraph XML of whichever side each paragraph came from, so
 * formatting, numbering and styles survive. Only paragraphs whose wording was
 * typed during conflict resolution get new runs (copying the first run's format).
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { bodyBlocks, childElements, loadDocx } from './parse';
import type { DocOrigin } from './merge';

type El = Element;

function setParagraphText(doc: Document, p: El, text: string) {
  const kids = childElements(p);
  const firstRun = kids.find((k) => k.nodeName === 'w:r');
  const rPr = firstRun ? childElements(firstRun).find((k) => k.nodeName === 'w:rPr') : undefined;
  for (const k of kids) if (k.nodeName !== 'w:pPr') p.removeChild(k);
  const r = doc.createElement('w:r');
  if (rPr) r.appendChild(rPr.cloneNode(true));
  const parts = text.split(/(\t|\n)/);
  for (const part of parts) {
    if (part === '\t') r.appendChild(doc.createElement('w:tab'));
    else if (part === '\n') r.appendChild(doc.createElement('w:br'));
    else if (part) {
      const t = doc.createElement('w:t');
      t.setAttribute('xml:space', 'preserve');
      t.appendChild(doc.createTextNode(part));
      r.appendChild(t);
    }
  }
  p.appendChild(r);
}

async function save(zip: import('jszip'), doc: Document): Promise<Buffer> {
  zip.file('word/document.xml', new XMLSerializer().serializeToString(doc as never));
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

export async function writeMergedDocx(origins: DocOrigin[], sources: { main: Buffer; branch: Buffer; base: Buffer }): Promise<Buffer> {
  const out = await loadDocx(sources.main);
  const br = await loadDocx(sources.branch);
  const bs = await loadDocx(sources.base);
  const els = { main: bodyBlocks(out.body), branch: bodyBlocks(br.body), base: bodyBlocks(bs.body) };
  const sectPr = childElements(out.body).find((c) => c.nodeName === 'w:sectPr');
  const fresh: El[] = origins.map((o) => {
    const src = els[o.side][o.index];
    const el = (o.side === 'main' ? src.cloneNode(true) : out.doc.importNode(src, true)) as El;
    if (o.customText !== undefined && el.nodeName === 'w:p') setParagraphText(out.doc, el, o.customText);
    return el;
  });
  for (const el of els.main) out.body.removeChild(el);
  for (const el of fresh) out.body.insertBefore(el, sectPr ?? null);
  return save(out.zip, out.doc);
}

export interface ParagraphEdit {
  index: number;
  text: string;
  /** replace (default), insert a new paragraph after `index`, or delete it */
  op?: 'replace' | 'insertAfter' | 'delete';
}

/** In-browser edits: change paragraph wording in place, keeping formatting. */
export async function applyParagraphEdits(buf: Buffer, edits: ParagraphEdit[]): Promise<Buffer> {
  const d = await loadDocx(buf);
  const els = bodyBlocks(d.body);
  // apply from the bottom so indices stay valid
  const sorted = [...edits].sort((a, b) => b.index - a.index);
  for (const e of sorted) {
    const el = els[e.index];
    if (!el) throw new Error(`No paragraph ${e.index + 1}`);
    if (e.op === 'delete') { d.body.removeChild(el); continue; }
    if (el.nodeName !== 'w:p') throw new Error('Only paragraphs can be edited in the browser (not tables).');
    if (e.op === 'insertAfter') {
      const copy = el.cloneNode(true) as El;
      setParagraphText(d.doc, copy, e.text);
      d.body.insertBefore(copy, el.nextSibling);
    } else setParagraphText(d.doc, el, e.text);
  }
  return save(d.zip, d.doc);
}
