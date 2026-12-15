/**
 * Text as it is drawn reaches AA on every page the run visits: its colour with the opacity of
 * everything it sits in applied, against the colours actually under it, and again with the person
 * button hovered. The unit test (tests/web/contrast.test.ts) reads the token pairs the stylesheets
 * name; this sees what they cannot: opacity, hover, and colours a file brings into the grid.
 * Disabled controls are not held to it (WCAG leaves them out).
 */
import type { Page } from 'puppeteer-core';
import { ok } from './harness';

/** Hovered on each page, then measured again: what changes colour under the pointer. */
const HOVERED = ['.user-btn'];

/** The text below AA on the page as it is drawn now, each named with its ratio and colours. */
async function belowAa(page: Page): Promise<string[]> {
  // the run compiles the function below with names kept, which calls a helper the page lacks:
  // given here as text, which the compiler leaves alone
  await page.evaluate('globalThis.__name = (fn) => fn');
  return page.evaluate(() => {
    // the page runs this function on its own, so its helpers live inside it
    /* oxlint-disable unicorn/consistent-function-scoping */
    type Rgba = [number, number, number, number];
    const parse = (value: string): Rgba | null => {
      const parts = /rgba?\(([^)]+)\)/
        .exec(value)?.[1]
        .split(/[\s,/]+/)
        .filter(Boolean);
      if (!parts || parts.length < 3) return null;
      const [r, g, b] = parts.slice(0, 3).map(Number);
      return [r, g, b, parts[3] === undefined ? 1 : Number(parts[3])];
    };
    const over = (top: Rgba, under: Rgba): Rgba => {
      const a = top[3];
      return [0, 1, 2].map((i) => top[i] * a + under[i] * (1 - a)).concat(1) as Rgba;
    };
    const luminance = ([r, g, b]: Rgba): number => {
      const [lr, lg, lb] = [r, g, b].map((v) => {
        const c = v / 255;
        return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
      });
      return 0.2126 * lr + 0.7152 * lg + 0.0722 * lb;
    };
    /* oxlint-enable unicorn/consistent-function-scoping */
    const found: string[] = [];
    for (const element of document.body.querySelectorAll('*')) {
      const own = [...element.childNodes]
        .filter((node) => node.nodeType === Node.TEXT_NODE)
        .map((node) => node.textContent ?? '')
        .join('')
        .trim();
      if (!own) continue;
      const box = element.getBoundingClientRect();
      // hidden from sight (and read out only), or not drawn at all
      if (box.width < 2 || box.height < 2) continue;
      const style = getComputedStyle(element);
      if (style.visibility !== 'visible') continue;
      if (element.closest(':disabled, [aria-disabled="true"]')) continue;
      // the backgrounds under the text, from the page up to the text, and every opacity it is in
      const layers: Rgba[] = [];
      let opacity = 1;
      let unknownUnder = false;
      for (let at: Element | null = element; at; at = at.parentElement) {
        const look = getComputedStyle(at);
        opacity *= Number(look.opacity);
        // an image or gradient under the text: its colours cannot be read here
        if (look.backgroundImage !== 'none') unknownUnder = true;
        const back = parse(look.backgroundColor);
        if (back && back[3] > 0) layers.unshift(back);
      }
      if (unknownUnder) continue;
      const under = layers.reduce<Rgba>((below, layer) => over(layer, below), [255, 255, 255, 1]);
      const colour = parse(style.color);
      if (!colour) continue;
      const drawn = over([colour[0], colour[1], colour[2], colour[3] * opacity], under);
      const [light, dark] = [luminance(drawn), luminance(under)].toSorted((a, b) => b - a);
      const ratio = (light + 0.05) / (dark + 0.05);
      const size = Number.parseFloat(style.fontSize);
      const bold = Number(style.fontWeight) >= 700;
      const large = size >= 24 || (bold && size >= 18.66);
      const needs = large ? 3 : 4.5;
      if (ratio + 0.005 < needs) {
        const id = element.getAttribute('data-testid');
        const name = id ?? element.tagName.toLowerCase();
        found.push(`${ratio.toFixed(2)} < ${needs}: ${name} “${own.slice(0, 40)}”`);
      }
    }
    return found;
  });
}

const measured = new Set<string>();
let pagesMeasured = 0;
const faint: string[] = [];

const routeOf = (pathname: string): string => pathname.replace(/\d+/g, ':n');

/** Measures the page now shown, as drawn and with the pointer on what changes under it, once per route. */
export async function checkContrast(page: Page): Promise<void> {
  const pathname = new URL(page.url()).pathname;
  const route = routeOf(pathname);
  if (measured.has(route)) return;
  measured.add(route);
  const problems = (await belowAa(page)).map((p) => `as drawn, ${p}`);
  for (const selector of HOVERED) {
    const target = await page.$(selector);
    if (!target) continue;
    await target.hover();
    for (const p of await belowAa(page)) problems.push(`with ${selector} hovered, ${p}`);
    await page.mouse.move(0, 0);
  }
  if (problems.length) faint.push(`${pathname}: ${[...new Set(problems)].join('; ')}`);
  pagesMeasured += 1;
}

/** Said once at the end of the run; throws naming every page with text below AA. */
export function contrastChecked(): void {
  if (faint.length)
    throw new Error(
      `${faint.length} of ${pagesMeasured} pages draw text below AA:\n  ${faint.join('\n  ')}`,
    );
  ok(`${pagesMeasured} pages measured as drawn, and hovered: all text reaches AA`);
}
