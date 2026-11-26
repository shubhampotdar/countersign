/**
 * Tracked-changes export: a standard Word redline of a document change request.
 * The result opens in Word with the changes as real revisions (w:ins / w:del,
 * author and date), so a lawyer can send it, review it, or accept/reject it.
 *   accept all -> the draft's text;  reject all -> the starting point's text.
 * Following 03a section 5.6: original paragraph XML is reused, a wholly inserted
 * or deleted paragraph also marks its paragraph mark, ids are unique.
 */
import { XMLSerializer } from '@xmldom/xmldom';
import { alignBlocks, wordSegments } from './diff';
import { bodyBlocks, childElements, loadDocx, parseDocx } from './parse';

type El = Element;

export async function redlineDocx(base: Buffer, head: Buffer, author: string, date: Date): Promise<Buffer> {
  const out = await loadDocx(head);
  const b = await loadDocx(base);
  const [mb, mh] = await Promise.all([parseDocx(base), parseDocx(head)]);
  const doc = out.doc;
  const headEls = bodyBlocks(out.body), baseEls = bodyBlocks(b.body);
  const when = date.toISOString().replace(/\.\d+Z$/, 'Z');
  let id = 1000;
  const revAttrs = (el: El) => { el.setAttribute('w:id', String(id++)); el.setAttribute('w:author', author); el.setAttribute('w:date', when); return el; };
  const firstRPr = (p: El) => {
    const r = childElements(p).find((k) => k.nodeName === 'w:r');
    return r ? childElements(r).find((k) => k.nodeName === 'w:rPr') : undefined;
  };
  const textRun = (text: string, rPr: El | undefined, deleted: boolean): El => {
    const r = doc.createElement('w:r');
    if (rPr) r.appendChild(rPr.cloneNode(true));
    for (const part of text.split(/(\t|\n)/)) {
      if (part === '\t') r.appendChild(doc.createElement('w:tab'));
      else if (part === '\n') r.appendChild(doc.createElement('w:br'));
      else if (part) {
        const t = doc.createElement(deleted ? 'w:delText' : 'w:t');
        t.setAttribute('xml:space', 'preserve');
        t.appendChild(doc.createTextNode(part));
        r.appendChild(t);
      }
    }
    return r;
  };
  /** mark the paragraph mark itself as inserted/deleted (needed for whole-paragraph revisions) */
  const markParagraph = (p: El, kind: 'w:ins' | 'w:del') => {
    let pPr = childElements(p).find((k) => k.nodeName === 'w:pPr');
    if (!pPr) { pPr = doc.createElement('w:pPr'); p.insertBefore(pPr, p.firstChild); }
    let rPr = childElements(pPr).find((k) => k.nodeName === 'w:rPr');
    if (!rPr) { rPr = doc.createElement('w:rPr'); pPr.appendChild(rPr); }
    rPr.appendChild(revAttrs(doc.createElement(kind)));
  };
  /** wrap every run of a paragraph in a revision element */
  const wrapRuns = (p: El, kind: 'w:ins' | 'w:del') => {
    for (const r of childElements(p).filter((k) => k.nodeName === 'w:r' || k.nodeName === 'w:hyperlink')) {
      const wrap = revAttrs(doc.createElement(kind));
      p.insertBefore(wrap, r);
      p.removeChild(r);
      if (kind === 'w:del') {
        const ts = (r as El).getElementsByTagName('w:t');
        for (const t of [...Array.from(ts)]) {
          const dt = doc.createElement('w:delText');
          dt.setAttribute('xml:space', 'preserve');
          dt.appendChild(doc.createTextNode(t.textContent ?? ''));
          t.parentNode!.replaceChild(dt, t);
        }
      }
      wrap.appendChild(r);
    }
  };

  const fresh: El[] = [];
  for (const p of alignBlocks(mb, mh)) {
    if (p.b !== null && p.a !== null) {
      const he = headEls[p.b];
      const bt = mb.blocks[p.a].text, ht = mh.blocks[p.b].text;
      if (bt === ht || he.nodeName !== 'w:p') { fresh.push(he.cloneNode(true) as El); continue; }
      const el = he.cloneNode(true) as El;
      const rPr = firstRPr(el);
      for (const k of childElements(el)) if (k.nodeName !== 'w:pPr') el.removeChild(k);
      for (const s of wordSegments(bt, ht)) {
        if (s.op === 'eq') el.appendChild(textRun(s.text, rPr, false));
        else {
          const wrap = revAttrs(doc.createElement(s.op === 'ins' ? 'w:ins' : 'w:del'));
          wrap.appendChild(textRun(s.text, rPr, s.op === 'del'));
          el.appendChild(wrap);
        }
      }
      fresh.push(el);
    } else if (p.b !== null) {
      const el = headEls[p.b].cloneNode(true) as El;
      if (el.nodeName === 'w:p') { wrapRuns(el, 'w:ins'); markParagraph(el, 'w:ins'); }
      fresh.push(el);
    } else if (p.a !== null) {
      const el = doc.importNode(baseEls[p.a], true) as El;
      if (el.nodeName === 'w:p') { wrapRuns(el, 'w:del'); markParagraph(el, 'w:del'); fresh.push(el); }
    }
  }
  const sectPr = childElements(out.body).find((c) => c.nodeName === 'w:sectPr');
  for (const el of headEls) out.body.removeChild(el);
  for (const el of fresh) out.body.insertBefore(el, sectPr ?? null);
  out.zip.file('word/document.xml', new XMLSerializer().serializeToString(doc as never));
  return out.zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}
