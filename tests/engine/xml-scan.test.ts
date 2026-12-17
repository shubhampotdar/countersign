/**
 * The strict scan every XML part goes through before a parser sees it: what
 * it accepts, what it refuses, what it tells a handler, and that its time
 * grows with the length of the part and nothing else.
 */
import { describe, expect, it } from 'vitest';
import { InvalidFileError, type InvalidFileCode } from '../../src/engine/common/errors';
import { EngineLimitError } from '../../src/engine/common/limits';
import { must } from '../../src/engine/common/must';
import { attributesOf } from '../../src/engine/common/xml';
import {
  MAX_ATTRIBUTES,
  scanXml,
  type TextMode,
  type XmlHandler,
} from '../../src/engine/common/xml-scan';
import { cpuMsSince, cpuStart } from './builders/cpu-time';

const DEPTH = 256;
const scan = (xml: string | Buffer, handler?: XmlHandler, depth = DEPTH): number =>
  scanXml(typeof xml === 'string' ? Buffer.from(xml, 'utf8') : xml, handler as XmlHandler, depth);

function refusedAs(xml: string | Buffer, code: InvalidFileCode, handler?: XmlHandler): string {
  try {
    scan(xml, handler);
  } catch (error) {
    expect(error).toBeInstanceOf(InvalidFileError);
    expect((error as InvalidFileError).code).toBe(code);
    return (error as Error).message;
  }
  throw new Error('the XML was accepted');
}

/** A handler that records what it is told about the elements named. */
function recorder(
  names: string[] | undefined,
  mode: TextMode,
): {
  handler: XmlHandler;
  seen: { local: string; qualified: string; a?: string; raw?: string; text?: number | string }[];
} {
  const seen: {
    local: string;
    qualified: string;
    a?: string;
    raw?: string;
    text?: number | string;
  }[] = [];
  const open: { local: string; qualified: string; a?: string; raw?: string }[] = [];
  return {
    seen,
    handler: {
      names: names && new Set(names),
      open(local, element) {
        open.push({
          local,
          qualified: element.qualifiedName(),
          a: element.text('a'),
          raw: element.raw('a'),
        });
        return mode;
      },
      close(_local, text) {
        const entry = must(open.pop(), 'an open element');
        seen.push({ ...entry, ...(text === undefined ? {} : { text }) });
      },
    },
  };
}

/** `n` elements, each inside the one before. */
const nested = (n: number): string => '<a>'.repeat(n) + '</a>'.repeat(n);

/** Milliseconds to scan (or refuse) `xml`. */
function timed(xml: string): number {
  const bytes = Buffer.from(xml, 'utf8');
  const started = cpuStart();
  try {
    scanXml(bytes, undefined as unknown as XmlHandler, DEPTH);
  } catch {
    // refused: only the time matters here
  }
  return cpuMsSince(started);
}

describe('what the scan accepts', () => {
  it('counts every element of plain Office-style XML', () => {
    const xml =
      '﻿<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a:root xmlns:a="u" b=\'1\'>' +
      '<!-- a comment --><x/><y z = "2" >text &amp; &#x41;&#66;<![CDATA[<raw>]]></y><?pi data?></a:root>\n';
    expect(scan(xml)).toBe(3);
  });

  it('reads attribute values in either quotes, decoded or as written', () => {
    const { handler, seen } = recorder(['e'], 'ignore');
    scan(`<r><e a='x &amp; &#x3C;y'/><e a="it's"/><p:e a="1"/></r>`, handler);
    expect(seen).toEqual([
      { local: 'e', qualified: 'e', a: 'x & <y', raw: 'x &amp; &#x3C;y' },
      { local: 'e', qualified: 'e', a: "it's", raw: "it's" },
      { local: 'e', qualified: 'p:e', a: '1', raw: '1' },
    ]);
  });

  it('counts text in UTF-16 units, references decoded, nested text included', () => {
    const { handler, seen } = recorder(['t', 'u'], 'count');
    scan('<r><t>ab&amp;<u>é😀</u><![CDATA[cd]]>&#x1F600;</t></r>', handler);
    // é is one unit and 😀 two; the outer element counts the inner one's text too
    expect(seen.map((entry) => entry.text)).toEqual([3, 3 + 3 + 2 + 2]);
  });

  it('collects text with references decoded, character references included', () => {
    const { handler, seen } = recorder(['t'], 'collect');
    scan('<r><t>S!&#36;A&#36;1 &lt;x&gt;</t></r>', handler);
    expect(seen[0].text).toBe('S!$A$1 <x>');
  });

  it('watches every element when the handler names none', () => {
    const { handler, seen } = recorder(undefined, 'ignore');
    scan('<r><a/><b><c/></b></r>', handler);
    expect(seen.map((entry) => entry.local)).toEqual(['a', 'c', 'b', 'r']);
  });

  it('accepts nesting up to the depth it is given', () => {
    expect(scan(nested(DEPTH))).toBe(DEPTH);
    expect(() => scan(nested(DEPTH + 1))).toThrow(EngineLimitError);
    try {
      scan(nested(DEPTH + 1));
    } catch (error) {
      expect((error as EngineLimitError).code).toBe('depth');
    }
  });
});

describe('what the scan refuses', () => {
  it.each([
    ['an unclosed element', '<a><b></a>'],
    ['an end tag that does not match', '<a></b>'],
    ['an end tag with nothing open', '<a/></a>'],
    ['a second root', '<a/><b/>'],
    ['text outside the root', '<a/>text'],
    ['no root at all', '<?xml version="1.0"?>'],
    ['an unquoted attribute', '<a b=1/>'],
    ['attributes not separated by white space', '<a b="1"c="2"/>'],
    ['an attribute without a value', '<a b/>'],
    ['an attribute named twice', '<a b="1" c="2" b="3"/>'],
    ['an unclosed attribute value', '<a><b c="1</a>'],
    ['a < in an attribute value', '<a b="<"/>'],
    ['an undeclared entity', '<a>&c;</a>'],
    ['an unterminated reference', '<a>&amp</a>'],
    ['a reference to character zero', '<a>&#0;</a>'],
    ['a reference to a surrogate', '<a>&#xD800;</a>'],
    ['a reference beyond Unicode', '<a>&#x110000;</a>'],
    ['an over-long reference', '<a>&#x000000000041;</a>'],
    ['an unclosed comment', '<a><!-- </a>'],
    ['an unclosed CDATA section', '<a><![CDATA[ </a>'],
    ['an unclosed processing instruction', '<a><? </a>'],
    ['a name that is not ASCII', '<é/>'],
    ['a name starting with a digit', '<1a/>'],
    ['an unclosed tag at the end', '<a><b '],
  ])('refuses %s as damaged', (_what, xml) => {
    refusedAs(xml, 'damaged');
  });

  it('refuses bytes that are not UTF-8 as damaged, and UTF-16 as unsupported', () => {
    refusedAs(Buffer.from([0x3c, 0x61, 0x3e, 0xff, 0x3c, 0x2f, 0x61, 0x3e]), 'damaged');
    refusedAs(Buffer.from('﻿<a/>', 'utf16le'), 'unsupported');
    refusedAs(
      Buffer.concat([Buffer.from([0xfe, 0xff]), Buffer.from('<a/>', 'latin1')]),
      'unsupported',
    );
  });

  it('refuses a document type declaration however it is written, wherever it stands', () => {
    for (const xml of [
      '<!DOCTYPE a [<!ENTITY b "c">]><a/>',
      '<!doctype a><a/>',
      '﻿<?xml version="1.0"?><!-- long comment --><!DOCTYPE a><a/>',
      '<a><!ENTITY b "c"></a>',
    ])
      expect(refusedAs(xml, 'unsafe')).toMatch(/document type declaration/);
  });

  it('reads an unescaped > in an attribute, which XML allows (number formats such as [>100])', () => {
    expect(scan(`<a b="x > y" c='[>100]0'/>`)).toBe(1);
  });

  it('refuses an element with more attributes than any Office element has', () => {
    const many = Array.from({ length: MAX_ATTRIBUTES + 1 }, (_, i) => `a${i}="1"`).join(' ');
    expect(refusedAs(`<a ${many}/>`, 'unsafe')).toMatch(/more than 256 attributes/);
    expect(scan(`<a ${many.slice(0, many.lastIndexOf(' '))}/>`)).toBe(1);
  });

  it('refuses markup inside text it collects, and character references inside plain text', () => {
    for (const inner of ['a<b/>c', 'a<!-- -->c', 'a<![CDATA[b]]>c', 'a<?pi?>c'])
      refusedAs(`<r><t>${inner}</t></r>`, 'unsafe', recorder(['t'], 'collect').handler);
    refusedAs('<r><t>&#36;A</t></r>', 'unsafe', recorder(['t'], 'collect-plain').handler);
    // the five predefined entities are not markup
    const { handler, seen } = recorder(['t'], 'collect-plain');
    scan('<r><t>a&amp;b</t></r>', handler);
    expect(seen[0].text).toBe('a&b');
  });
});

/**
 * A scan that goes back over what it read takes hours on 4 MB; one pass takes
 * well under half a second. The limit leaves room for a busy machine (the whole
 * suite in parallel), not for slower code.
 */
const ONE_PASS_MS = 10_000;

describe('time in proportion to length', () => {
  it.each([
    ['unclosed start tags', '<mergeCell '],
    ['unclosed start tags with an attribute', '<definedName name="a" '],
    ['unclosed attribute values', '<a b="'],
    ['unclosed comments', '<!--'],
    ['ampersands', '&'],
    ['open angle brackets', '<'],
  ])('refuses 4 MB of %s in one pass', (_what, unit) => {
    const xml = `<r>${unit.repeat(Math.ceil((4 * 1024 * 1024) / unit.length))}`;
    expect(timed(xml)).toBeLessThan(ONE_PASS_MS);
  });

  it('reads the attributes of a 4 MB broken tag in one pass', () => {
    for (const tag of [
      '<a ' + 'b'.repeat(4_000_000),
      '<a ' + 'b= '.repeat(1_300_000),
      '<a b="'.repeat(700_000),
    ]) {
      const started = cpuStart();
      attributesOf(tag);
      expect(cpuMsSince(started)).toBeLessThan(ONE_PASS_MS);
    }
  });
});
