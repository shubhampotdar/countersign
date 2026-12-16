/**
 * The narrow-screen and print rules restate base rules at the same specificity, so they win only
 * by coming later: a stylesheet imported after them silently undoes them (the compare page's two
 * boxes stayed side by side on a phone). They are imported last.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';

const read = (file: string): string =>
  readFileSync(path.join(__dirname, '../../src/web/styles', file), 'utf8');
const INDEX = path.join(__dirname, '../../src/web/styles/index.css');
const imports = [...readFileSync(INDEX, 'utf8').matchAll(/@import '\.\/([\w-]+)\.css';/g)].map(
  (m) => m[1],
);

describe('the order of the stylesheets', () => {
  it('reads the imports', () => {
    expect(imports.length).toBeGreaterThan(20);
  });

  it('imports the narrow-screen rules, then the print rules, after every base stylesheet', () => {
    expect(imports.slice(-2)).toEqual(['tablet', 'print']);
  });
});

describe('on a phone, long controls and rows wrap', () => {
  const css = readFileSync(path.join(__dirname, '../../src/web/styles/tablet.css'), 'utf8');
  const phone = css.slice(css.indexOf('@media (max-width: 640px)'));

  it('a button’s label wraps rather than run past the screen (a moved column’s long options)', () => {
    expect(phone).toMatch(/(^|[\s,}])\.btn\s*\{[^}]*white-space:\s*normal/);
  });

  it('a list row puts its buttons on a second line (“What changed since…”, “End access”)', () => {
    expect(phone).toMatch(/\.list-item\s*\{[^}]*flex-wrap:\s*wrap/);
  });
});

describe('printing a page', () => {
  const css = readFileSync(path.join(__dirname, '../../src/web/styles/print.css'), 'utf8');

  it('keeps its colours, which mark the kind of each change, even without background graphics', () => {
    const page = /\n {2}body,\n {2}:root \{([^}]*)\}/.exec(css)?.[1] ?? '';
    expect(page).toMatch(/(^|[;\s])print-color-adjust:\s*exact/);
    expect(page).toMatch(/-webkit-print-color-adjust:\s*exact/);
  });
});

/**
 * `.grow` has no width of its own (flex: 1, a zero basis): in a row that wraps, the browser keeps
 * it on the first line beside the controls and squeezes its words to a sliver, one to a line. Where
 * rows wrap, it is given a width to keep, so the controls go to the next line instead.
 */
describe('words beside controls keep a readable width', () => {
  it('a page header wraps its actions under the title rather than squeeze it (the editor at 768 px)', () => {
    const css = read('page-header.css');
    expect(css).toMatch(/\n\.ph \{[^}]*flex-wrap:\s*wrap/);
    expect(css).toMatch(/\.ph > \.grow \{[^}]*flex-basis:\s*\d+rem/);
  });

  it('on a phone, the words of a row or list row keep a width (file rows, search results)', () => {
    const css = read('tablet.css');
    const phone = css.slice(css.indexOf('@media (max-width: 640px)'));
    // a banner's words too (phone-wrap-styles.test.ts)
    expect(phone).toMatch(
      /\.row > \.grow,\s*\.list-item > \.grow,[^{]*\{[^}]*flex-basis:\s*\d+rem/,
    );
  });
});
