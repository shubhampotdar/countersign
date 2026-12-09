/**
 * Joins the voice timings (voice-timing.json), the footage (work/capture/manifest.json) and the
 * storyboard (cards, chapters) into one timeline the renderer draws: when each screenshot shows, where
 * the camera is, where the pointer moves and clicks, what is highlighted, and which card, caption and
 * chapter chip are up. Also writes script.md (narration with timestamps and the shot list).
 *
 *   node scripts/build-timeline.mjs
 */
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { VIDEO, WORK, readJson, readVoiceTiming } from './lib/config.mjs';
import { CARDS, CHAPTERS, FPS, LEAD, TAIL } from './storyboard.mjs';

const W = 1920;
const H = 1080;
/** The part of the frame above the caption band: what the camera frames must fit in here. */
const SAFE_H = 900;
const MAX_ZOOM = 2.6; // beyond this the 2x screenshots start to look soft
const EDGE = 10; // pixels: a pointer this close to the edge of the view counts as outside it
/** All in seconds. */
const TIMING = {
  pointerTravel: 0.62, // the pointer arrives at the click target this long before the click
  camBeforeClick: [1.1, 0.3], // move to frame a click target that is off screen: from, to (before the click)
  camAfterClick: [0.25, 1.05], // or follow the result after the click: from, to
  imageAfterClick: 0.12, // the new screenshot fades in this long after the click
  clickFade: 0.12,
  lookFade: 0.25,
  camMove: 0.9, // a camera move without a click
  typingCamMove: 0.8,
  minGapClick: 0.75, // a click never comes sooner than this after the previous step
  minGap: 0.3,
  hlAfterClick: 0.35, // highlights appear once the click has landed
  hlAfterLook: 0.15,
  hlMin: 0.4,
  chip: 3.6, // how long a chapter chip stays up
  captionLinger: 0.45, // a caption stays this long after its last word, unless the next line starts
};
/** Captions: up to two lines on screen; break at a sentence end, else at a clause, never leave a scrap. */
const CAPTION = {
  max: 96,
  sentenceMin: 28,
  clauseMin: 64,
  restMin: 20,
  clauseRestMin: 24,
  scrap: 22,
};

const voice = readVoiceTiming();
const manifest = readJson(path.join(WORK, 'capture/manifest.json'));
const VW = manifest.view.width;
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
const r3 = (v) => Math.round(v * 1000) / 1000;

// ------------------------------------------------------------------ lines on the video clock
const shift = (x) => ({ ...x, start: x.start + LEAD, end: x.end + LEAD });
const lines = voice.lines.map((l) => ({ ...shift(l), words: l.words.map(shift) }));
const byId = Object.fromEntries(lines.map((l, i) => [l.id, { ...l, i }]));
const nextStart = (id) => {
  const i = byId[id].i;
  return i + 1 < lines.length ? lines[i + 1].start : byId[id].end + TAIL;
};
const duration = Math.ceil((lines.at(-1).end + TAIL) * FPS) / FPS;

// ------------------------------------------------------------------ camera
/** The camera (top-left corner in page pixels, and scale) that frames `view` above the captions. */
function camFor(view, docH) {
  let s = view.full ? W / VW : Math.min(W / view.w, SAFE_H / view.h);
  s = clamp(s, W / VW, MAX_ZOOM);
  const visW = W / s;
  const visH = H / s;
  const x = clamp(view.x + view.w / 2 - visW / 2, 0, VW - visW);
  const y0 = view.full ? view.y : view.y + view.h / 2 - SAFE_H / s / 2;
  // the framed area may end at the bottom of the page; below it there is only background
  const y = clamp(y0, 0, Math.max(0, view.full ? docH - visH : docH - SAFE_H / s));
  return { x: r3(x), y: r3(y), s: r3(s) };
}
const inside = (p, c) =>
  p.x >= c.x + EDGE &&
  p.x <= c.x + W / c.s - EDGE &&
  p.y >= c.y + EDGE &&
  p.y <= c.y + SAFE_H / c.s - EDGE;

// ------------------------------------------------------------------ step times
const missing = [...new Set(manifest.steps.map((s) => s.line))].filter((id) => !byId[id]);
if (missing.length)
  throw new Error(`steps refer to lines not in narration.json: ${missing.join(', ')}`);
const steps = [];
let prevEnd = 0;
for (const s of manifest.steps) {
  const l = byId[s.line];
  const lineDur = l.end - l.start;
  const pause = nextStart(s.line) - l.end;
  const at = s.at ?? 0;
  // `at` up to 1 is a fraction of the spoken line; above 1 it reaches into the pause after it
  let t = at > 1 ? l.end + (at - 1) * pause : l.start + at * lineDur;
  t = Math.max(t, steps.length ? prevEnd + (s.click ? TIMING.minGapClick : TIMING.minGap) : t);
  steps.push({ ...s, t: r3(t) });
  prevEnd = t + (s.typing ? s.dur : 0);
}

// ------------------------------------------------------------------ images, camera, pointer, clicks, highlights
const imgs = []; // { t, src, fade }
const cams = []; // { t0, t1, cam }
const ptr = []; // { t0, t1, from, to }
const clicks = []; // t
const hls = []; // { t0, t1, boxes }
let cam = null;
let lastImg = null;
let pointer = null;
steps.forEach((s, i) => {
  const next = steps[i + 1];
  const target = s.view ? camFor(s.view, s.docH) : cam;
  const newPage = !s.click && !s.typing && s.img !== lastImg;
  if (s.click) {
    const from = pointer ?? { x: s.pointer.x + 140, y: s.pointer.y + 90 }; // first click: enter from below right
    ptr.push({ t0: r3(s.t - TIMING.pointerTravel), t1: s.t, from, to: s.pointer });
    pointer = s.pointer;
    clicks.push(s.t);
    const imgAt = r3(s.t + TIMING.imageAfterClick);
    // the new page may end above where the camera is looking: cut with the image instead of panning over blank
    const offPage = cam && s.img !== lastImg && cam.y + SAFE_H / cam.s / 2 > s.docH;
    if (target && cam && !inside(s.pointer, cam)) {
      const [a, b] = TIMING.camBeforeClick;
      cams.push({ t0: r3(s.t - a), t1: r3(s.t - b), cam: target });
    } else if (target && offPage) {
      cams.push({ t0: imgAt, t1: imgAt, cam: target });
    } else if (target) {
      const [a, b] = TIMING.camAfterClick;
      cams.push({ t0: r3(s.t + a), t1: r3(s.t + b), cam: target });
    }
    imgs.push({ t: imgAt, src: s.img, fade: TIMING.clickFade });
  } else if (s.typing) {
    if (target) cams.push({ t0: s.t, t1: r3(s.t + TIMING.typingCamMove), cam: target });
    s.imgs.forEach((src, k) =>
      imgs.push({ t: r3(s.t + (k * s.dur) / s.imgs.length), src, fade: 0 }),
    );
  } else {
    if (newPage && target)
      cams.push({ t0: s.t, t1: s.t, cam: target }); // a new page: cut
    else if (target) cams.push({ t0: s.t, t1: r3(s.t + TIMING.camMove), cam: target });
    if (s.img !== lastImg) imgs.push({ t: s.t, src: s.img, fade: newPage ? 0 : TIMING.lookFade });
  }
  lastImg = s.typing ? s.imgs.at(-1) : s.img;
  cam = target ?? cam;
  if (s.hl?.length) {
    const t0 = r3(
      s.t + (s.click ? TIMING.hlAfterClick : TIMING.hlAfterLook) + (s.typing ? s.dur : 0),
    );
    const t1 = next ? Math.max(t0 + TIMING.hlMin, next.t - 0.05) : duration;
    hls.push({ t0, t1: r3(t1), boxes: s.hl });
  }
});

// ------------------------------------------------------------------ cards, captions, chapter chips
const cards = CARDS.map((c, i) => {
  const t0 = i === 0 ? 0 : byId[c.from].start - 0.3;
  const t1 = c.to === lines.at(-1).id ? duration : nextStart(c.to) - 0.05;
  return { t0: r3(t0), t1: r3(t1), card: c.card };
});

/** A line's words in caption-sized chunks. */
function chunks(l) {
  const out = [];
  let cur = [];
  const len = (ws) => ws.map((w) => w.w).join(' ').length;
  l.words.forEach((w, i) => {
    cur.push(w);
    const L = len(cur);
    const rest = len(l.words.slice(i + 1));
    const sentence = /[.!?]$/.test(w.w) && L > CAPTION.sentenceMin && rest > CAPTION.restMin;
    const clause = /[,;:—]$/.test(w.w) && L > CAPTION.clauseMin && rest > CAPTION.clauseRestMin;
    if (i === l.words.length - 1 || sentence || clause || L > CAPTION.max) {
      out.push(cur);
      cur = [];
    }
  });
  if (out.length > 1 && len(out.at(-1)) < CAPTION.scrap) out.at(-2).push(...out.pop());
  return out;
}
const captions = [];
lines.forEach((l, li) => {
  const cs = chunks(l);
  const hardEnd = li + 1 < lines.length ? lines[li + 1].start - 0.05 : duration;
  cs.forEach((ws, k) => {
    const t0 = k === 0 ? l.start - 0.05 : ws[0].start;
    const t1 =
      k === cs.length - 1 ? Math.min(hardEnd, l.end + TIMING.captionLinger) : cs[k + 1][0].start;
    captions.push({ t0: r3(t0), t1: r3(t1), text: ws.map((w) => w.w).join(' '), line: l.id });
  });
});

const underCard = (t) => cards.some((c) => t >= c.t0 && t < c.t1);
const chips = [];
for (const ch of CHAPTERS) {
  if (!ch.chip) continue;
  const ids = lines.filter((l) => l.beat === ch.beat).map((l) => l.id);
  const first = steps.find((s) => ids.includes(s.line) && !underCard(s.t + 0.01));
  if (first) chips.push({ t0: r3(first.t), t1: r3(first.t + TIMING.chip), text: ch.chip });
}

const timeline = {
  fps: FPS,
  duration,
  W,
  H,
  safeH: SAFE_H,
  view: manifest.view,
  dsf: manifest.dsf,
  lead: LEAD,
  imgs,
  cams,
  ptr,
  clicks,
  hls,
  cards,
  captions,
  chips,
};
writeFileSync(path.join(WORK, 'timeline.json'), JSON.stringify(timeline));
console.log(
  `timeline: ${duration.toFixed(2)} s, ${steps.length} steps, ${imgs.length} image changes, ${clicks.length} clicks, ${cards.length} cards, ${captions.length} captions`,
);

// ------------------------------------------------------------------ script.md
const ts = (t) => `${Math.floor(t / 60)}:${String(Math.floor(t % 60)).padStart(2, '0')}`;
const cell = (s) => s.replace(/\|/g, '\\|');
const md = [
  '# Countersign explainer: script and shot list',
  '',
  'Generated by `scripts/build-timeline.mjs` from `narration.json`, `voice-timing.json`, `scripts/capture.mjs` and `scripts/storyboard.mjs`. Do not edit by hand.',
  '',
  `Length ${ts(duration)} (${duration.toFixed(1)} s) at ${FPS} fps, ${W}×${H}. Footage recorded ${manifest.capturedAt.slice(0, 10)} from a private copy of the app, browser window ${manifest.view.width}×${manifest.view.height} at ${manifest.dsf}×.`,
  '',
  '## Chapters',
  '',
];
const chapterLines = CHAPTERS.map((ch) => ({
  ch,
  ls: lines.filter((l) => l.beat === ch.beat),
})).filter((c) => c.ls.length);
for (const { ch, ls } of chapterLines) md.push(`- ${ts(ls[0].start)} ${ch.title}`);
md.push('');
for (const { ch, ls } of chapterLines) {
  md.push(
    `## ${ts(ls[0].start)} ${ch.title}`,
    '',
    '| time | narration (= caption) | on screen |',
    '|---|---|---|',
  );
  for (const l of ls) {
    const card = cards.find((c) => l.start >= c.t0 && l.start < c.t1);
    const shot = [];
    if (card) shot.push(`**Card** (${card.card.type}): ${card.card.title ?? card.card.def ?? ''}`);
    for (const s of steps.filter((x) => x.line === l.id)) {
      const what = s.click
        ? `click “${s.desc}”`
        : s.typing
          ? s.desc
          : s.hl?.length
            ? 'highlight'
            : 'camera move';
      shot.push(`${ts(s.t)} ${what}`);
    }
    if (!shot.length) shot.push('(continues)');
    md.push(`| ${ts(l.start)}–${ts(l.end)} | ${cell(l.text)} | ${cell(shot.join('<br>'))} |`);
  }
  md.push('');
}
writeFileSync(path.join(VIDEO, 'script.md'), md.join('\n'));
