/**
 * The browser driver behind capture.mjs. It clicks and types in the real app, takes a full-page
 * screenshot after each action, and records a "step" for each: which narration line it belongs to,
 * which screenshot to show, where the pointer clicked, what the camera should frame and what to
 * highlight. All boxes are in page coordinates (CSS pixels from the top of the page), so the renderer
 * can zoom into the screenshot without knowing anything about the app.
 *
 * Step options shared by look(), click() and type():
 *   view  box (or async function giving one) the camera frames; full() is the whole viewport
 *   hl    box or list of boxes to highlight; the first one also dims the rest of the screen
 *   at    when the step happens: fraction of its narration line (above 1 = into the pause after it)
 */
import path from 'node:path';

/** The browser window the app is recorded in, and its pixel density (screenshots are 2x for zooming). */
export const VIEWPORT = { width: 1440, height: 810 };
export const DEVICE_SCALE = 2;
const WAIT_MS = 15_000; // for an element to appear
const NETWORK_IDLE = { idleTime: 250, timeout: 8_000 };
const SETTLE_MS = 450; // after the network goes quiet: lets the app finish rendering and animating
const SCROLL_SETTLE_MS = 150;
const JPEG_QUALITY = 90;
const DESC_MAX = 70;

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const resolve = async (v) => (typeof v === 'function' ? v() : v);
const asList = async (v) => {
  const r = await resolve(v);
  return r == null ? [] : Array.isArray(r) ? r : [r];
};

export const full = (y = 0) => ({ x: 0, y, w: VIEWPORT.width, h: VIEWPORT.height, full: true });

export function createRecorder(page, { outDir, base }) {
  const steps = [];
  let shots = 0;
  let last = null;

  const handle = (target) =>
    typeof target === 'string'
      ? page.waitForSelector(target, { visible: true, timeout: WAIT_MS })
      : target;

  // ---------------------------------------------------------------- geometry
  async function box(target, pad = 0) {
    const h = await handle(target);
    const r = await h.evaluate((e) => {
      const b = e.getBoundingClientRect();
      return { x: b.left + scrollX, y: b.top + scrollY, w: b.width, h: b.height };
    });
    return { x: r.x - pad, y: r.y - pad, w: r.w + 2 * pad, h: r.h + 2 * pad };
  }

  async function union(targets, pad = 0) {
    const bs = [];
    for (const t of targets) bs.push(await box(t));
    const x0 = Math.min(...bs.map((b) => b.x));
    const y0 = Math.min(...bs.map((b) => b.y));
    const x1 = Math.max(...bs.map((b) => b.x + b.w));
    const y1 = Math.max(...bs.map((b) => b.y + b.h));
    return { x: x0 - pad, y: y0 - pad, w: x1 - x0 + 2 * pad, h: y1 - y0 + 2 * pad };
  }

  /** The innermost element matching `sel` whose text contains `text` (or every string of an array). */
  async function byText(sel, text, nth = 0) {
    const texts = Array.isArray(text) ? text : [text];
    await page.waitForFunction(
      (s, ts) =>
        [...document.querySelectorAll(s)].some((e) =>
          ts.every((t) => (e.innerText ?? '').includes(t)),
        ),
      { timeout: WAIT_MS },
      sel,
      texts,
    );
    const hits = [];
    for (const h of await page.$$(sel)) {
      const t = await h.evaluate((e) => e.innerText ?? '');
      if (texts.every((x) => t.includes(x))) hits.push({ h, len: t.length });
    }
    hits.sort((a, b) => a.len - b.len); // shortest text = innermost; the sort is stable, so ties keep page order
    if (!hits[nth]) throw new Error(`no ${sel} containing "${text}" (#${nth})`);
    return hits[nth].h;
  }

  // ---------------------------------------------------------------- recording
  async function settle(ms = SETTLE_MS) {
    try {
      await page.waitForNetworkIdle(NETWORK_IDLE);
    } catch {
      // a long poll keeps the network busy; the fixed wait below is enough then
    }
    await sleep(ms);
  }

  /** Full-page screenshot from the top, so every image shares one coordinate system. */
  async function snap() {
    await page.evaluate(() => window.scrollTo(0, 0));
    await sleep(SCROLL_SETTLE_MS);
    const file = `f${String(++shots).padStart(4, '0')}.jpg`;
    await page.screenshot({
      path: path.join(outDir, file),
      type: 'jpeg',
      quality: JPEG_QUALITY,
      fullPage: true,
      captureBeyondViewport: true,
    });
    const docH = await page.evaluate(() => document.documentElement.scrollHeight);
    last = { file, docH };
    return last;
  }

  /** Show the page as it is (reuse: keep the last screenshot), moving the camera or highlighting. */
  async function look(line, o = {}) {
    const img = o.reuse && last ? last : await snap();
    steps.push({
      line,
      img: img.file,
      docH: img.docH,
      view: await resolve(o.view),
      hl: await asList(o.hl),
      at: o.at,
    });
  }

  /** Click an element for real, wait for the app, screenshot the result. `after` waits for more. */
  async function click(line, target, o = {}) {
    const h = await handle(target);
    await h.evaluate((e) => e.scrollIntoView({ block: 'center', inline: 'nearest' }));
    await sleep(SCROLL_SETTLE_MS);
    const b = await box(h);
    const pointer = { x: b.x + b.w / 2, y: b.y + b.h / 2 };
    const desc = await h.evaluate((e) =>
      (e.innerText || e.value || e.placeholder || e.getAttribute('data-testid') || e.tagName)
        .replace(/\s+/g, ' ')
        .trim(),
    );
    await h.click();
    await settle(o.wait);
    if (o.after) await o.after();
    const img = await snap();
    steps.push({
      line,
      img: img.file,
      docH: img.docH,
      pointer,
      click: true,
      desc: desc.slice(0, DESC_MAX),
      view: await resolve(o.view),
      hl: await asList(o.hl),
      at: o.at,
    });
  }

  /**
   * Type into the focused field a few characters at a time, with a screenshot after each chunk, so the
   * video shows the text appearing. `dur` is how long the typing lasts in the video.
   */
  async function type(line, text, o = {}) {
    const chunk = o.chunk ?? 4;
    const imgs = [];
    for (let i = 0; i < text.length; i += chunk) {
      await page.keyboard.type(text.slice(i, i + chunk), { delay: 10 });
      await sleep(40);
      imgs.push((await snap()).file);
    }
    await settle(o.wait ?? 300);
    const end = await snap();
    imgs.push(end.file);
    const dur = o.dur ?? Math.min(3.2, Math.max(1.2, text.length / 20)); // about 20 characters a second
    steps.push({
      line,
      img: imgs[0],
      imgs,
      docH: end.docH,
      typing: true,
      desc: `type “${text}”`,
      dur,
      view: await resolve(o.view),
      hl: await asList(o.hl),
      at: o.at,
    });
  }

  /** Open a page of the app, as `user` if given (the demo has no passwords; it keeps the user locally). */
  async function go(p, user) {
    if (user) {
      await page.goto(`${base}/`, { waitUntil: 'domcontentloaded' });
      await page.evaluate((u) => localStorage.setItem('countersign.user', u), user);
    }
    await page.goto(`${base}${p}`, { waitUntil: 'networkidle0' });
    await settle(500);
  }

  /** Select the text of the focused field (Cmd+A on macOS, Ctrl+A elsewhere). */
  async function selectAll() {
    const mod = process.platform === 'darwin' ? 'Meta' : 'Control';
    await page.keyboard.down(mod);
    await page.keyboard.press('a');
    await page.keyboard.up(mod);
  }

  return {
    page,
    steps,
    shotCount: () => shots,
    box,
    union,
    byText,
    settle,
    look,
    click,
    type,
    go,
    selectAll,
  };
}
