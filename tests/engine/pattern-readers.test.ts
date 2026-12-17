/**
 * The engine reads XML parts as text only through its scanner (`XmlText`),
 * and the few patterns left read text the scanner has cut out and checked
 * (`PATTERN_READERS`). These properties hold each reader against a real XML
 * parser (xmldom) on generated parts full of what used to fool patterns:
 * comments and CDATA holding tags, processing instructions, either quote,
 * white space around `=` and before `>`, prefixed and longer names that start
 * the same way, and references.
 */
import { DOMParser, type Element, type Node } from '@xmldom/xmldom';
import * as fc from 'fast-check';
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { attributesOf, setAttribute, unescapeXml } from '../../src/engine/common/xml';
import { PATTERN_READERS, XmlText, type XmlElement } from '../../src/engine/common/xml-edit';
import { stampPackage, readStamp } from '../../src/engine/stamp';
import { axisMapFromOrigins, type Origin } from '../../src/engine/xlsx/plan';
import { PACKAGE_RELATIONSHIPS } from '../../src/engine/common/namespaces';
import { parseRelationships } from '../../src/engine/xlsx/package';
import { shiftDrawingAnchors } from '../../src/engine/xlsx/shift-refs';
import { WorksheetText } from '../../src/engine/xlsx/sheet-xml';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

const RUNS = { numRuns: 300 };
const NAMESPACES = 'xmlns:x="urn:x" xmlns:r="urn:r" xmlns:xdr="urn:xdr"';

// --- generating XML ---------------------------------------------------------

/** Characters text and values are made of; no `]` (so no `]]>`), no CR or tab (XML normalises those). */
const CHARACTER = fc.constantFrom(
  ...'aZ09 _-./:=!?#;'.split(''),
  '<',
  '>',
  '&',
  '"',
  "'",
  '\n',
  'é',
  '€',
  '𝄞',
);

/** A character written in a value or text: as itself where XML allows it, else as a reference. */
function written(ch: string, quote: string | null, how: number): string {
  const entity: Record<string, string> = {
    '<': '&lt;',
    '>': '&gt;',
    '&': '&amp;',
    '"': '&quot;',
    "'": '&apos;',
  };
  const point = ch.codePointAt(0) ?? 0;
  if (how === 1) return `&#${point};`;
  if (how === 2) return `&#x${point.toString(16).toUpperCase()};`;
  if (ch === '<' || ch === '&' || ch === quote) return entity[ch];
  if (ch === '\n' && quote !== null) return '&#10;';
  return ch;
}

const encodedText = (quote: string | null): fc.Arbitrary<{ value: string; text: string }> =>
  fc.array(fc.tuple(CHARACTER, fc.integer({ min: 0, max: 5 })), { maxLength: 8 }).map((pairs) => ({
    value: pairs.map(([ch]) => ch).join(''),
    text: pairs.map(([ch, how]) => written(ch, quote, how > 2 ? 0 : how)).join(''),
  }));

const SPACE = fc.constantFrom('', ' ', '  ', '\n', ' \n ');
const SOME_SPACE = fc.constantFrom(' ', '  ', '\n', ' \n ');

interface Attribute {
  name: string;
  value: string;
  text: string;
}

const attribute = (names: string[]): fc.Arbitrary<Attribute> =>
  fc
    .tuple(fc.constantFrom(...names), fc.constantFrom('"', "'"), SPACE, SPACE, SOME_SPACE)
    .chain(([name, quote, before, after, lead]) =>
      encodedText(quote).map(({ value, text }) => ({
        name,
        value,
        text: `${lead}${name}${before}=${after}${quote}${text}${quote}`,
      })),
    );

/** Markup that is not an element but may hold what looks like one. */
const decoy = fc.constantFrom(
  '<!-- <row r="9"><c r="Z9"/></row> -->',
  '<!-- </c> <f t="shared"> -->',
  '<![CDATA[<row r="7"></row><c>]]>',
  '<![CDATA[ <Relationship Id="rId9" Target="x"/> ]]>',
  '<!-- <property name="CountersignVersionId"><vt:lpwstr>9</vt:lpwstr></property> -->',
  '<?pi <row r="3"/> ?>',
  '<!-- <xdr:row>99</xdr:row> -->',
);

interface Generated {
  xml: string;
}

/** An element named from `names`, with attributes from `attributeNames`, holding up to `depth` levels. */
function elementXml(
  names: string[],
  attributeNames: string[],
  depth: number,
): fc.Arbitrary<string> {
  const content =
    depth <= 0
      ? fc.constant<string[]>([])
      : fc.array(
          fc.oneof(
            { weight: 4, arbitrary: elementXml(names, attributeNames, depth - 1) },
            { weight: 2, arbitrary: encodedText(null).map(({ text }) => text) },
            { weight: 1, arbitrary: decoy },
          ),
          { maxLength: 4 },
        );
  return fc
    .tuple(
      fc.constantFrom(...names),
      fc.uniqueArray(attribute(attributeNames), { selector: (a) => a.name, maxLength: 3 }),
      SPACE,
      content,
      fc.boolean(),
      SPACE,
    )
    .map(([name, attributes, beforeEnd, children, empty, endSpace]) => {
      const attrs = attributes.map((a) => a.text).join('');
      if (!children.length && empty) return `<${name}${attrs}${beforeEnd}/>`;
      return `<${name}${attrs}${beforeEnd}>${children.join('')}</${name}${endSpace}>`;
    });
}

function documentOf(rootName: string, body: fc.Arbitrary<string[]>): fc.Arbitrary<Generated> {
  return fc
    .tuple(fc.boolean(), body, fc.constantFrom('', '\n', '<!-- c -->'))
    .map(([declared, children, tail]) => ({
      xml:
        (declared ? '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' : '') +
        `<${rootName} ${NAMESPACES}>${children.join('')}</${rootName}>${tail}`,
    }));
}

// --- reading with a real parser --------------------------------------------

function parse(xml: string): Node {
  return new DOMParser().parseFromString(xml, 'text/xml');
}

function elementsIn(node: Node, out: Element[] = []): Element[] {
  for (let child = node.firstChild; child; child = child.nextSibling)
    if (child.nodeType === child.ELEMENT_NODE) {
      out.push(child as Element);
      elementsIn(child, out);
    }
  return out;
}

function attributesIn(element: Element): Record<string, string> {
  const out: Record<string, string> = {};
  for (let i = 0; i < element.attributes.length; i++) {
    const item = element.attributes.item(i);
    if (item) out[item.name] = item.value;
  }
  return out;
}

/** The element's text when it holds nothing but text, else null. */
function textIn(element: Element): string | null {
  let text = '';
  for (let child = element.firstChild; child; child = child.nextSibling) {
    if (child.nodeType !== child.TEXT_NODE) return null;
    text += child.nodeValue ?? '';
  }
  return text;
}

const childElements = (node: Node, name?: string): Element[] => {
  const out: Element[] = [];
  for (let child = node.firstChild; child; child = child.nextSibling)
    if (child.nodeType === child.ELEMENT_NODE && (!name || (child as Element).tagName === name))
      out.push(child as Element);
  return out;
};

/** Whether a node holds only these child elements and white space. */
function holdsOnly(node: Node, name: string): boolean {
  for (let child = node.firstChild; child; child = child.nextSibling) {
    if (child.nodeType === child.ELEMENT_NODE && (child as Element).tagName === name) continue;
    if (child.nodeType === child.TEXT_NODE && !(child.nodeValue ?? '').trim()) continue;
    return false;
  }
  return true;
}

// --- the properties ---------------------------------------------------------

const GENERAL_NAMES = ['row', 'c', 'x:row', 'rowx', 'r:c', 'f'];
const GENERAL_ATTRIBUTES = ['r', 's', 'x:r', 'rr', 't'];

/** What the writer should read, from xmldom: null wherever it should refuse. */
function referenceRows(
  xml: string,
): Array<{ r: number; cells: Array<{ c: number; t?: string }> }> | null {
  const sheetData = elementsIn(parse(xml)).find((e) => e.tagName === 'sheetData');
  if (!sheetData || !holdsOnly(sheetData, 'row')) return null;
  const rows = [];
  let lastRow = 0;
  for (const row of childElements(sheetData, 'row')) {
    if (!holdsOnly(row, 'c')) return null;
    const r = row.hasAttribute('r') ? Number(row.getAttribute('r')) : lastRow + 1;
    if (r <= lastRow) return null;
    lastRow = r;
    const cells = [];
    let lastCol = 0;
    for (const cell of childElements(row, 'c')) {
      let c = lastCol + 1;
      const address = cell.getAttribute('r');
      if (address) {
        const match = /^([A-Z]+)(\d+)$/.exec(address);
        if (!match || Number(match[2]) !== r) return null;
        c = [...match[1]].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
      }
      if (c <= lastCol) return null;
      lastCol = c;
      const f = childElements(cell, 'f')[0];
      cells.push(f ? { c, t: f.getAttribute('t') ?? undefined } : { c });
    }
    rows.push({ r, cells });
  }
  return rows;
}

const corner = (tag: string): fc.Arbitrary<string> =>
  fc
    .tuple(
      fc.integer({ min: 0, max: 12 }),
      fc.integer({ min: 0, max: 9999 }),
      fc.option(decoy, { nil: '' }),
    )
    .map(
      ([row, offset, junk]) =>
        `<xdr:${tag}><xdr:col>1</xdr:col>${junk}<xdr:row>${row}</xdr:row><xdr:rowOff>${offset}</xdr:rowOff></xdr:${tag}>`,
    );

const pidOf = (p: Element): number => Number(p.getAttribute('pid'));

/** The text of a part that must be in the zip. */
async function partIn(zip: JSZip, path: string): Promise<string> {
  const file = zip.file(path);
  if (!file) throw new Error(`no ${path}`);
  return file.async('string');
}

describe('every pattern reader is held against a real parser', () => {
  it('lists each remaining pattern with the rule that makes it safe, and each has a property here', () => {
    const covered = new Set([
      'common/xml.ts attributeSpans (attributesOf, setAttribute)',
      'common/xml.ts unescapeXml',
      'xlsx/shift-refs.ts DIGITS',
      'xlsx/sheet-xml.ts CELL_ADDRESS',
    ]);
    for (const reader of PATTERN_READERS) {
      expect(covered, reader.reader).toContain(reader.reader);
      expect(reader.safeBecause.length).toBeGreaterThan(20);
    }
  });

  it('XmlText finds exactly the elements, attributes, text and nesting xmldom finds', () => {
    fc.assert(
      fc.property(
        documentOf(
          'root',
          fc.array(elementXml(GENERAL_NAMES, GENERAL_ATTRIBUTES, 3), { maxLength: 4 }),
        ),
        ({ xml }) => {
          const wanted = ['row', 'c', 'f'];
          const part = new XmlText(xml, wanted);
          const expected = elementsIn(parse(xml)).filter((e) => wanted.includes(e.tagName));
          expect(part.elements.map((e) => e.name)).toEqual(expected.map((e) => e.tagName));
          const byElement = new Map<XmlElement, Element>();
          part.elements.forEach((found, i) => {
            const reference = expected[i];
            byElement.set(found, reference);
            // attributes, decoded, through the attribute tokenizer and unescapeXml
            expect(part.attributes(found)).toEqual(attributesIn(reference));
            expect(part.textOf(found)).toBe(textIn(reference));
            // the nearest enclosing element asked for
            let parent = reference.parentNode;
            while (
              parent &&
              !(parent.nodeType === 1 && wanted.includes((parent as Element).tagName))
            )
              parent = parent.parentNode;
            expect(found.parent ? byElement.get(found.parent) : null).toBe(
              parent?.nodeType === 1 ? parent : null,
            );
            // the offsets cut out the element whole: read alone, it is the same element
            const alone = elementsIn(parse(`<w ${NAMESPACES}>${part.outer(found)}</w>`))[1];
            expect(alone.tagName).toBe(reference.tagName);
            expect(alone.textContent).toBe(reference.textContent);
          });
        },
      ),
      RUNS,
    );
  });

  it('attributesOf reads a checked tag as xmldom does, and setAttribute changes only its attribute', () => {
    fc.assert(
      fc.property(
        fc.uniqueArray(attribute(['r', 's', 't', 'x:s', 'ss']), {
          selector: (a) => a.name,
          maxLength: 4,
        }),
        fc.constantFrom('r', 's', 'x:s', 'new'),
        fc.option(fc.stringMatching(/^[A-Z0-9]{0,4}$/), { nil: null }),
        (attributes, name, value) => {
          const text = attributes.map((a) => a.text).join('');
          const tag = `<c ${NAMESPACES}${text}/>`;
          const reference = attributesIn(elementsIn(parse(tag))[0]);
          const raw = attributesOf(text);
          const decoded = Object.fromEntries(
            Object.entries(raw).map(([key, v]) => [key, unescapeXml(v)]),
          );
          for (const a of attributes) expect(decoded[a.name]).toBe(reference[a.name]);
          const changed = attributesIn(
            elementsIn(parse(`<c ${NAMESPACES}${setAttribute(text, name, value)}/>`))[0],
          );
          const want = { ...reference };
          if (value === null) delete want[name];
          else want[name] = value;
          expect(changed).toEqual(want);
        },
      ),
      RUNS,
    );
  });
});

describe('the readers built on XmlText agree with xmldom', () => {
  /** Rows and cells, with decoys, odd spacing and both quotes. */
  const sheet = fc
    .array(
      fc.tuple(
        fc.option(fc.integer({ min: 1, max: 30 }), { nil: undefined }),
        fc.array(
          fc.tuple(
            fc.option(
              fc.tuple(fc.constantFrom('A', 'B', 'C', 'AA'), fc.integer({ min: 1, max: 30 })),
              {
                nil: undefined,
              },
            ),
            fc.constantFrom(
              '',
              '<v>1</v>',
              '<f t="shared" si="0"/><v>2</v>',
              "<f t='array' ref='A1'>A1</f>",
            ),
            fc.constantFrom('"', "'"),
          ),
          { maxLength: 4 },
        ),
        fc.option(decoy, { nil: undefined, freq: 6 }),
        SPACE,
      ),
      { maxLength: 6 },
    )
    .map((rows) => {
      const body = rows
        .map(([r, cells, junk, endSpace]) => {
          const cellXml = cells
            .map(([address, content, q]) => {
              const at = address ? ` r=${q}${address[0]}${address[1]}${q}` : '';
              return content ? `<c${at} s = ${q}1${q}>${content}</c >` : `<c${at}/>`;
            })
            .join(junk && cells.length % 2 ? junk : '');
          return `<row${r === undefined ? '' : ` r="${r}"`}>${cellXml}</row${endSpace}>`;
        })
        .join('\n');
      return `<worksheet ${NAMESPACES}><dimension ref="A1"/><sheetData>${body}</sheetData></worksheet>`;
    });

  it('reads the rows and cells of <sheetData>, or refuses, as xmldom says it should', () => {
    fc.assert(
      fc.property(sheet, (xml) => {
        const rows = new WorksheetText(xml, 256).rows();
        const expected = referenceRows(xml);
        expect(
          rows &&
            rows.map((row) => ({
              r: row.r,
              cells: row.cells.map((cell) =>
                cell.formula ? { c: cell.c, t: cell.formula.type } : { c: cell.c },
              ),
            })),
        ).toEqual(expected);
        // what is copied unchanged is the element as written
        for (const row of rows ?? []) expect(row.raw.startsWith('<row')).toBe(true);
      }),
      RUNS,
    );
  });

  // by namespace, as Office reads them (the server's eleventh look): x: is bound elsewhere, so its entries are not relationships
  it('reads relationships as xmldom does by namespace, whatever comments or prefixes are around them', () => {
    const relationship = fc
      .tuple(
        fc.constantFrom('Relationship', 'x:Relationship', 'Relationships2'),
        fc.uniqueArray(attribute(['Id', 'Type', 'Target', 'TargetMode']), {
          selector: (a) => a.name,
          maxLength: 4,
        }),
        SPACE,
      )
      .map(
        ([name, attributes, space]) =>
          `<${name}${attributes.map((a) => a.text).join('')}${space}/>`,
      );
    fc.assert(
      fc.property(
        documentOf('Relationships', fc.array(fc.oneof(relationship, decoy), { maxLength: 6 })).map(
          ({ xml }) => ({
            xml: xml.replace('<Relationships ', `<Relationships xmlns="${PACKAGE_RELATIONSHIPS}" `),
          }),
        ),
        ({ xml }) => {
          const expected = elementsIn(elementsIn(parse(xml))[0])
            .filter(
              (e) => e.namespaceURI === PACKAGE_RELATIONSHIPS && e.localName === 'Relationship',
            )
            .map((e) => ({
              id: e.getAttribute('Id') ?? undefined,
              type: e.getAttribute('Type') ?? undefined,
              target: e.getAttribute('Target') ?? undefined,
              mode: e.getAttribute('TargetMode') ?? undefined,
            }));
          expect(parseRelationships(xml)).toEqual(expected);
        },
      ),
      RUNS,
    );
  });

  it('moves drawing anchors as xmldom reads them, never a row inside a comment', () => {
    const anchors = fc.array(
      fc
        .tuple(corner('from'), corner('to'))
        .map(([from, to]) => `<xdr:twoCellAnchor>${from}${to}</xdr:twoCellAnchor>`),
      { maxLength: 4 },
    );
    // rows 3 and 4 deleted
    const origins: Origin[] = [1, 2, 5, 6, 7, 8, 9, 10, 11, 12, 13].map((main) => ({ main }));
    const rows = axisMapFromOrigins(origins, 'main', 13);
    fc.assert(
      fc.property(documentOf('xdr:wsDr', anchors), ({ xml }) => {
        const before = elementsIn(parse(xml)).filter((e) => e.tagName === 'xdr:row');
        const after = elementsIn(parse(shiftDrawingAnchors(xml, rows))).filter(
          (e) => e.tagName === 'xdr:row',
        );
        expect(after).toHaveLength(before.length);
        before.forEach((row, i) => {
          const at = Number(row.textContent) + 1;
          const kept = rows.get(at);
          const moved = kept ?? rows.rangeStart(at, Number.MAX_SAFE_INTEGER);
          expect(Number(after[i].textContent)).toBe((moved ?? 0) - 1);
        });
      }),
      RUNS,
    );
  });

  it('stamps beside other custom properties, replacing only an earlier stamp, comments and all', async () => {
    const other = fc
      .tuple(
        fc.constantFrom('Client', 'Matter', 'CountersignOld', 'Countersign'),
        fc.integer({ min: 2, max: 40 }),
        fc.constantFrom('"', "'"),
        SPACE,
      )
      .map(
        ([name, pid, q, space]) =>
          `<property fmtid=${q}{D5CDD505-2E9C-101B-9397-08002B2CF9AE}${q} pid=${q}${pid}${q} name=${q}${name}${q}${space}><vt:lpwstr>v</vt:lpwstr></property${space}>`,
      );
    await fc.assert(
      fc.asyncProperty(fc.array(fc.oneof(other, decoy), { maxLength: 5 }), async (children) => {
        const custom =
          '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" ' +
          'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
          children.join('') +
          '</Properties>';
        const zip = new JSZip();
        zip.file('[Content_Types].xml', '<Types xmlns="t"><!-- </Types> --></Types>');
        zip.file(
          '_rels/.rels',
          '<Relationships xmlns="r"><!-- <Relationship Target="docProps/custom.xml"/> --></Relationships>',
        );
        zip.file('docProps/custom.xml', custom);
        const file = await zip.generateAsync({ type: 'nodebuffer' });
        const stamped = await stampPackage(file, {
          versionId: 3,
          fileId: 7,
          fileName: 'Lease.docx',
          label: 'Main version 3',
          sha256: 'ab',
          downloadedAt: '2026-12-10',
        });
        expect((await readStamp(stamped))?.stamp.versionId).toBe(3);
        const out = await JSZip.loadAsync(stamped);
        const properties = childElements(
          elementsIn(parse(await partIn(out, 'docProps/custom.xml')))[0],
          'property',
        );
        const names = properties.map((p) => p.getAttribute('name') ?? '');
        const before = childElements(elementsIn(parse(custom))[0], 'property')
          .map((p) => p.getAttribute('name') ?? '')
          .filter((name) => !name.startsWith('Countersign'));
        expect(names.filter((name) => !name.startsWith('Countersign'))).toEqual(before);
        expect(names.filter((name) => name === 'CountersignVersionId')).toHaveLength(1);
        // the stamp's ids are its own: above every id kept
        const ours = properties.filter((p) =>
          (p.getAttribute('name') ?? '').startsWith('Countersign'),
        );
        const highest = Math.max(1, ...properties.filter((p) => !ours.includes(p)).map(pidOf));
        expect(ours.map(pidOf)).toEqual(ours.map((_, i) => highest + 1 + i));
        // the override and relationship were added once, past the comments that mention them
        const types = await partIn(out, '[Content_Types].xml');
        expect(childElements(elementsIn(parse(types))[0], 'Override')).toHaveLength(1);
        const rels = await partIn(out, '_rels/.rels');
        expect(childElements(elementsIn(parse(rels))[0], 'Relationship')).toHaveLength(1);
      }),
      { numRuns: 60 },
    );
  });
});

describe('the probes that broke the pattern readers (second review, group C)', () => {
  it('n01: stamps a custom part whose comment opens a property, in one pass', async () => {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="t"></Types>');
    zip.file('_rels/.rels', '<Relationships xmlns="r"></Relationships>');
    zip.file(
      'docProps/custom.xml',
      '<Properties xmlns="p" xmlns:vt="v">' + '<!-- <property -->'.repeat(50_000) + '</Properties>',
    );
    const started = cpuStart();
    const stamped = await stampPackage(await zip.generateAsync({ type: 'nodebuffer' }), {
      versionId: 1,
      fileId: 1,
      fileName: 'a.xlsx',
      label: 'v1',
      sha256: 'ab',
      downloadedAt: 'now',
    });
    expect(cpuMsSince(started)).toBeLessThan(5_000);
    expect((await readStamp(stamped))?.stamp.fileId).toBe(1);
  });

  it('n11: reads 200,000 rows closed as `</row >` in time proportional to the part', () => {
    const rows = Array.from(
      { length: 200_000 },
      (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"/></row >`,
    );
    const xml = `<worksheet><sheetData>${rows.join('')}</sheetData></worksheet>`;
    const started = cpuStart();
    const read = new WorksheetText(xml, 256).rows();
    expect(cpuMsSince(started)).toBeLessThan(5_000);
    expect(read).toHaveLength(200_000);
  });

  it('keeps single-quoted attributes single, never adding a second copy of one', () => {
    const tag = " r='A1' s='3' t='s'";
    expect(setAttribute(tag, 's', '7')).toBe(" r='A1' s=\"7\" t='s'");
    expect(setAttribute(tag, 't', null)).toBe(" r='A1' s='3'");
  });
});
