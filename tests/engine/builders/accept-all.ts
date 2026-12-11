/**
 * Word's "Accept All Changes", read straight from the XML of word/document.xml
 * with none of the engine's code: its own tokenizer and tree, no DOM parser.
 * It gives the text a reader sees, block by block, in the model's layout (a
 * table's rows on lines, cells between " | ", a cell's paragraphs on lines),
 * so it can be held against the model's text.
 *
 * Accepting:
 *  - inserted or moved-in content (w:ins, w:moveTo) stays;
 *  - deleted or moved-out content (w:del, w:moveFrom) goes;
 *  - a paragraph whose mark is deleted joins the next paragraph in the same
 *    place (the body, or a table cell); one before a table, or the last in
 *    its place, keeps its text as it stands;
 *  - a table row whose mark is deleted goes, and a table whose rows all go.
 * The same reading gives the text of a header's or footer's part, of each
 * footnote and endnote, and of each comment (acceptAllStory, acceptAllNotes,
 * acceptAllComments): their paragraphs and tables on lines, as a table cell's.
 *
 * Text: w:t, w:tab as a tab, w:br and w:cr as a line break, w:noBreakHyphen as
 * "-". What the model says it does not read is left out here too: properties,
 * field codes, and text in drawings, text boxes and embedded objects.
 */
interface XNode {
  name: string;
  /** the start tag as written, for an attribute */
  tag: string;
  children: XNode[];
  text: string;
}

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decode(text: string): string {
  return text.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (whole, code: string) => {
    if (code[0] !== '#') return ENTITIES[code] ?? whole;
    const n =
      code[1] === 'x' || code[1] === 'X'
        ? parseInt(code.slice(2), 16)
        : parseInt(code.slice(1), 10);
    return String.fromCodePoint(n);
  });
}

/** A tree of the XML's elements and text, from a tokenizer of its own. */
function tree(xml: string): XNode {
  const root: XNode = { name: '#root', tag: '', children: [], text: '' };
  const stack = [root];
  const tokens = xml.replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, (_, t: string) =>
    t.replace(/&/g, '&amp;').replace(/</g, '&lt;'),
  );
  for (const match of tokens.matchAll(/<[^>]*>|[^<]+/g)) {
    const token = match[0];
    const top = stack[stack.length - 1];
    if (token[0] !== '<') {
      top.children.push({ name: '#text', tag: '', children: [], text: decode(token) });
      continue;
    }
    if (token.startsWith('<?') || token.startsWith('<!')) continue;
    if (token.startsWith('</')) {
      stack.pop();
      continue;
    }
    const name = /^<([^\s/>]+)/.exec(token)?.[1] ?? '';
    const node: XNode = { name, tag: token, children: [], text: '' };
    top.children.push(node);
    if (!token.endsWith('/>')) stack.push(node);
  }
  return root;
}

const find = (node: XNode | undefined, name: string): XNode | undefined =>
  node?.children.find((child) => child.name === name);

const DROPPED = new Set(['w:del', 'w:moveFrom']);
const SKIPPED = new Set([
  'w:pPr',
  'w:rPr',
  'w:tcPr',
  'w:trPr',
  'w:tblPr',
  'w:tblGrid',
  'w:sectPr',
  'w:instrText',
  'w:delText',
  'w:txbxContent',
  'w:drawing',
  'w:pict',
  'w:object',
  'w:fldData',
  'w:sdtPr',
  'w:sdtEndPr',
]);

/** Whether properties (a paragraph's mark, a row) record a deletion. */
const deletes = (properties: XNode | undefined): boolean =>
  !!properties?.children.some((child) => DROPPED.has(child.name));

const markDeleted = (p: XNode): boolean => deletes(find(find(p, 'w:pPr'), 'w:rPr'));

/** A table's rows or a row's cells, through a content control or custom XML wrapped round them. */
function wrapped(node: XNode, name: 'w:tr' | 'w:tc'): XNode[] {
  return node.children.flatMap((child) =>
    child.name === name
      ? [child]
      : child.name === 'w:customXml'
        ? wrapped(child, name)
        : child.name === 'w:sdt'
          ? wrapped(find(child, 'w:sdtContent') ?? { ...child, children: [] }, name)
          : [],
  );
}

const liveRows = (table: XNode): XNode[] =>
  wrapped(table, 'w:tr').filter((row) => !deletes(find(row, 'w:trPr')));

/** The visible text of runs anywhere under a node, tables included as their runs. */
function runsText(node: XNode): string {
  let out = '';
  const walk = (at: XNode, inRun: boolean): void => {
    for (const child of at.children) {
      if (DROPPED.has(child.name) || SKIPPED.has(child.name)) continue;
      if (child.name === 'w:tr' && deletes(find(child, 'w:trPr'))) continue;
      if (inRun) {
        if (child.name === 'w:t') out += child.children.map((t) => t.text).join('');
        else if (child.name === 'w:tab') out += '\t';
        else if (child.name === 'w:br' || child.name === 'w:cr') out += '\n';
        else if (child.name === 'w:noBreakHyphen') out += '-';
        // anything else in a run (a drawing, an embedded object) holds no text the model reads
        continue;
      }
      walk(child, child.name === 'w:r');
    }
  };
  walk(node, node.name === 'w:r');
  return out;
}

/** A table's text: rows on lines, cells between bars. */
function tableText(table: XNode): string {
  return liveRows(table)
    .map((row) =>
      wrapped(row, 'w:tc')
        // a cell whose deletion is tracked is gone once accepted
        .filter((cell) => !find(find(cell, 'w:tcPr'), 'w:cellDel'))
        .map(cellText)
        .join(' | '),
    )
    .join('\n');
}

/** A cell's paragraphs and tables, one line each, paragraphs joined where a mark is deleted. */
function cellText(cell: XNode): string {
  const lines: string[] = [];
  let joining: string | null = null;
  const flush = (): void => {
    if (joining !== null) lines.push(joining);
    joining = null;
  };
  const walk = (at: XNode): void => {
    for (const child of at.children) {
      if (DROPPED.has(child.name) || SKIPPED.has(child.name)) continue;
      if (child.name === 'w:p') {
        const text: string = (joining ?? '') + runsText(child);
        joining = null;
        if (markDeleted(child)) joining = text;
        else lines.push(text);
      } else if (child.name === 'w:tbl') {
        if (!liveRows(child).length) continue;
        flush();
        lines.push(tableText(child));
      } else if (
        ['w:sdt', 'w:sdtContent', 'w:customXml', 'w:smartTag', 'w:ins', 'w:moveTo'].includes(
          child.name,
        )
      ) {
        walk(child);
      } else {
        const text = runsText(child);
        if (text) {
          flush();
          lines.push(text);
        }
      }
    }
  };
  walk(cell);
  flush();
  return lines.join('\n');
}

/** The text of each block of a document once every tracked change is accepted. */
export function acceptAllBlocks(documentXml: string): string[] {
  const body = find(find(tree(documentXml), 'w:document'), 'w:body');
  if (!body) return [];
  const out: string[] = [];
  let joining: string | null = null;
  for (const child of body.children) {
    if (child.name === '#text' || child.name === 'w:sectPr') continue;
    if (child.name === 'w:bookmarkStart' || child.name === 'w:bookmarkEnd') continue;
    if (child.name === 'w:p') {
      const text: string = (joining ?? '') + runsText(child);
      joining = null;
      if (markDeleted(child)) joining = text;
      else out.push(text);
      continue;
    }
    if (child.name === 'w:tbl' && !liveRows(child).length) continue;
    // a paragraph cannot join a table or a content control: it keeps its text
    if (joining !== null) out.push(joining);
    joining = null;
    out.push(child.name === 'w:tbl' ? tableText(child) : runsText(child));
  }
  if (joining !== null) out.push(joining);
  return out;
}

/** The part's root element (w:hdr, w:ftr, w:footnotes, w:comments). */
const partRoot = (xml: string): XNode | undefined =>
  tree(xml).children.find((child) => child.name !== '#text');

/** A header's or footer's text once every tracked change is accepted. */
export function acceptAllStory(partXml: string): string {
  const root = partRoot(partXml);
  return root ? cellText(root) : '';
}

/** Each element's accepted text, by its w:id, for the children named `name`. */
function byId(partXml: string, name: string, trim: boolean): Map<string, string> {
  const out = new Map<string, string>();
  for (const child of partRoot(partXml)?.children ?? []) {
    if (child.name !== name) continue;
    const id = /\bw:id="([^"]*)"/.exec(child.tag)?.[1];
    if (id === undefined) continue;
    const text = cellText(child);
    out.set(id, trim ? text.trim() : text);
  }
  return out;
}

/**
 * Each footnote's or endnote's text once accepted, by id, its ends trimmed as
 * the model holds it (Word writes a space after the note's mark).
 */
export function acceptAllNotes(partXml: string, kind: 'footnote' | 'endnote'): Map<string, string> {
  return byId(partXml, `w:${kind}`, true);
}

/** Each comment's text once accepted, by id. */
export function acceptAllComments(partXml: string): Map<string, string> {
  return byId(partXml, 'w:comment', false);
}
