/**
 * The browser driver behind gifs.mjs. Unlike recorder.mjs (one full-page screenshot per step, framed
 * later by the renderer), this records the viewport frame by frame, as the GIF will show it: a drawn
 * pointer glides to each target, presses, the real click happens, and the result is held on screen.
 *
 * Every frame is a PNG with a duration. Pointer motion is stepped one frame at a time, so the GIF does
 * not depend on how fast the machine takes screenshots. Each frame shows the times on screen as the
 * stills do (lib/steady.mjs), so no GIF shows when it was recorded.
 */
import { mkdirSync, rmSync } from 'node:fs';
import path from 'node:path';
import { actInPage } from './demo.mjs';
import { STAND_IN, dressPage, steadyTimes, unsteadyTimes } from './steady.mjs';

/** The browser window. GIFs are this size, so the app's text is shown at its real size. */
export const VIEWPORT = { width: 1200, height: 720 };
export const FPS = 12;
const FRAME = 1 / FPS;
const WAIT_MS = 15_000; // for an element to appear
const NETWORK_IDLE = { idleTime: 250, timeout: 8_000 };
const SETTLE_MS = 350; // after the network goes quiet: lets the app finish rendering
const MOVE_SECONDS = 0.6; // pointer travel time to the next target
const PRESS_FRAMES = 2; // frames showing the press ring before the click lands
const TYPE_CHARS_PER_FRAME = 2;
const SCROLL_SETTLE_MS = 200;

/**
 * The pointer: an arrow with a white outline, and a ring that shows a press. It is drawn by the page
 * (fixed position, above everything, ignoring the mouse), so it appears in screenshots.
 */
const POINTER_SCRIPT = () => {
  const draw = () => {
    if (document.getElementById('__ptr')) return;
    const el = document.createElement('div');
    el.id = '__ptr';
    el.innerHTML =
      '<div class="ring"></div><svg width="22" height="30" viewBox="0 0 22 30">' +
      '<path d="M2 2 L2 24 L7.5 18.8 L11.4 27.6 L15 26 L11.2 17.4 L18.6 17.4 Z" ' +
      'fill="#111" stroke="#fff" stroke-width="1.8" stroke-linejoin="round"/></svg>';
    const css = document.createElement('style');
    css.textContent =
      '#__ptr{position:fixed;left:0;top:0;z-index:2147483647;pointer-events:none;' +
      'transform:translate(var(--x,-100px),var(--y,-100px));filter:drop-shadow(0 1px 2px rgba(0,0,0,.35))}' +
      '#__ptr svg{position:absolute;left:-2px;top:-2px}' +
      '#__ptr .ring{position:absolute;left:-16px;top:-16px;width:32px;height:32px;border-radius:50%;' +
      'background:rgba(37,99,235,.22);border:2px solid rgba(37,99,235,.75);transform:scale(var(--ring,0));opacity:var(--ring,0)}' +
      '*{caret-color:transparent}';
    document.head.appendChild(css);
    document.body.appendChild(el);
  };
  window.__pointer = (x, y, ring = 0) => {
    draw();
    const s = document.getElementById('__ptr').style;
    s.setProperty('--x', `${x}px`);
    s.setProperty('--y', `${y}px`);
    s.setProperty('--ring', String(ring));
  };
};

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const ease = (t) => (t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2);

/**
 * A page for a GIF: the pointer drawn on every document it opens, and the page dressed as the stills
 * are (its language and zone fixed, and its Content-Security-Policy bypassed, without which the
 * pointer's style is refused and it is drawn unstyled at the foot of the page).
 */
export async function preparePage(page) {
  await dressPage(page);
  await page.evaluateOnNewDocument(POINTER_SCRIPT);
}

export function createFrames(page, { outDir, base }) {
  rmSync(outDir, { recursive: true, force: true });
  mkdirSync(outDir, { recursive: true });
  const frames = []; // { file, dur }
  const unsteady = new Set(); // times on screen that steadyTimes could not redraw, for a warning
  let pointer = { x: VIEWPORT.width * 0.62, y: VIEWPORT.height * 0.55 };
  let home = pointer; // where the first frame shows it; the GIF returns there before looping

  const handle = (target) =>
    typeof target === 'string'
      ? page.waitForSelector(target, { visible: true, timeout: WAIT_MS })
      : target;

  /** Centre of an element in viewport coordinates, or a point given as { x, y }. */
  async function pointOf(target, at = { x: 0.5, y: 0.5 }) {
    if (target && typeof target.x === 'number') return target;
    const h = await handle(target);
    // a target below the fold of its own list (or the page) would put the pointer off the picture and
    // the click nowhere, so bring it into view first, smoothly, the way a person would scroll to it
    await h.evaluate(async (e) => {
      const r = e.getBoundingClientRect();
      let box = e.parentElement;
      while (box && box.scrollHeight <= box.clientHeight) box = box.parentElement;
      const shown = box ? box.getBoundingClientRect() : { top: 0, bottom: innerHeight };
      if (r.top >= Math.max(0, shown.top) && r.bottom <= Math.min(innerHeight, shown.bottom))
        return;
      e.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
      await new Promise((done) => setTimeout(done, 600));
    });
    const b = await h.evaluate((e) => {
      const r = e.getBoundingClientRect();
      return { x: r.left, y: r.top, w: r.width, h: r.height };
    });
    return { x: Math.round(b.x + b.w * at.x), y: Math.round(b.y + b.h * at.y) };
  }

  async function capture(dur, ring = 0) {
    await page.evaluate((p, r) => window.__pointer(p.x, p.y, r), pointer, ring);
    await page.evaluate(steadyTimes, STAND_IN);
    for (const text of await page.evaluate(unsteadyTimes)) unsteady.add(text);
    const file = path.join(outDir, `${String(frames.length).padStart(4, '0')}.png`);
    await page.screenshot({ path: file, type: 'png' });
    frames.push({ file, dur });
  }

  async function settle(ms = SETTLE_MS) {
    try {
      await page.waitForNetworkIdle(NETWORK_IDLE);
    } catch {
      // a long poll keeps the network busy; the fixed wait below is enough then
    }
    await sleep(ms);
  }

  /** Keep the screen as it is for `seconds`. */
  const hold = (seconds) => capture(seconds);

  /** Glide the pointer to a target (an element, a selector or a point). */
  async function move(target, o = {}) {
    const to = await pointOf(target, o.at);
    const from = pointer;
    const n = Math.max(1, Math.round((o.seconds ?? MOVE_SECONDS) * FPS));
    for (let i = 1; i <= n; i++) {
      const t = ease(i / n);
      pointer = { x: from.x + (to.x - from.x) * t, y: from.y + (to.y - from.y) * t };
      await page.mouse.move(pointer.x, pointer.y);
      await capture(FRAME);
    }
  }

  /**
   * Move to a target, show the press, click for real, wait for the app, show the result. `file`: the
   * click opens a file picker, which gets this file.
   */
  async function click(target, o = {}) {
    await move(target, o);
    for (let i = 1; i <= PRESS_FRAMES; i++) await capture(FRAME, i / PRESS_FRAMES);
    if (o.file) {
      const [chooser] = await Promise.all([
        page.waitForFileChooser({ timeout: WAIT_MS }),
        page.mouse.click(pointer.x, pointer.y),
      ]);
      await chooser.accept([o.file]);
    } else {
      await page.mouse.click(pointer.x, pointer.y);
    }
    await settle(o.wait);
    if (o.after) await o.after();
    await capture(FRAME, 0.4);
    if (o.hold) await hold(o.hold);
  }

  /** Type into the focused field, a couple of characters per frame. */
  async function type(text, o = {}) {
    for (let i = 0; i < text.length; i += TYPE_CHARS_PER_FRAME) {
      await page.keyboard.type(text.slice(i, i + TYPE_CHARS_PER_FRAME));
      await capture(FRAME);
    }
    await settle(o.wait);
    await capture(FRAME);
  }

  /** Open a page of the app as `user` (a demo session, kept in the browser's cookie). */
  async function go(p, user) {
    await page.goto(`${base}/`, { waitUntil: 'domcontentloaded' });
    await actInPage(page, user);
    await page.goto(`${base}${p}`, { waitUntil: 'networkidle0' });
    await settle(500);
  }

  /**
   * Scroll so `target` comes into view, the way a person would: the window (`within` omitted) brings
   * the target to just below the sticky header; a scrolling element centres it. `seconds`: 0 jumps
   * there without recording frames.
   */
  async function scroll(target, o = {}) {
    const goal = await page.evaluate(
      (t, w, gap) => {
        const e = document.querySelector(t);
        const r = e.getBoundingClientRect();
        if (!w) {
          const header =
            document.querySelector('header.topbar')?.getBoundingClientRect().height ?? 0;
          return { top: r.top + window.scrollY - header - gap, left: window.scrollX };
        }
        const box = document.querySelector(w);
        const b = box.getBoundingClientRect();
        return {
          top: box.scrollTop + r.top - b.top - (b.height - r.height) / 2,
          left: box.scrollLeft + r.left - b.left - (b.width - r.width) / 2,
        };
      },
      target,
      o.within ?? null,
      o.gap ?? 8,
    );
    if (o.axis === 'x') delete goal.top;
    if (o.axis === 'y') delete goal.left;
    const set = (pos) =>
      page.evaluate(
        (w, p) => (w ? document.querySelector(w) : window).scrollTo(p),
        o.within ?? null,
        pos,
      );
    const seconds = o.seconds ?? MOVE_SECONDS;
    if (!seconds) {
      await set(goal);
      await sleep(SCROLL_SETTLE_MS);
      return;
    }
    const start = await page.evaluate((w) => {
      const e = w ? document.querySelector(w) : document.scrollingElement;
      return { top: e.scrollTop, left: e.scrollLeft };
    }, o.within ?? null);
    const n = Math.max(1, Math.round(seconds * FPS));
    for (let i = 1; i <= n; i++) {
      const t = ease(i / n);
      const pos = {};
      for (const k of Object.keys(goal)) pos[k] = start[k] + (goal[k] - start[k]) * t;
      await set(pos);
      await capture(FRAME);
    }
    await sleep(SCROLL_SETTLE_MS);
  }

  /** Put the pointer somewhere without recording the move (for the first frame). */
  async function place(target, at) {
    pointer = await pointOf(target, at);
    home = pointer;
    await page.mouse.move(pointer.x, pointer.y);
  }

  /** Glide back to where the pointer was on the first frame, so the loop does not jump. */
  const returnHome = (seconds) => move(home, { seconds });

  return {
    page,
    frames,
    unsteady,
    pointer: () => pointer,
    pointOf,
    hold,
    move,
    click,
    type,
    go,
    scroll,
    place,
    returnHome,
    settle,
  };
}
