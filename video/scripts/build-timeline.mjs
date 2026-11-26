/**
 * Joins the voice (work/audio/timeline.json), the footage (work/capture/manifest.json) and the storyboard
 * (cards, chapters) into one timeline the renderer draws: when each screenshot shows, where the camera is,
 * where the pointer moves and clicks, what is highlighted, which card and which caption is up.
 * Also writes script.md (narration with timestamps and the shot list).
 *
 *   node scripts/build-timeline.mjs
 */
import { readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { CARDS, CHAPTERS, FPS, LEAD, TAIL } from './storyboard.mjs';

const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const WORK = path.join(VIDEO, 'work');
const voice = JSON.parse(readFileSync(path.join(WORK, 'audio/timeline.json'), 'utf8'));
const manifest = JSON.parse(readFileSync(path.join(WORK, 'capture/manifest.json'), 'utf8'));
const W = 1920, H = 1080, SAFE_H = 900, VW = manifest.view.width;
const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
const r3 = (v) => Math.round(v * 1000) / 1000;

// ------------------------------------------------------------------ lines on the video clock
const lines = voice.lines.map((l) => ({ ...l, start: l.start + LEAD, end: l.end + LEAD, words: l.words.map((w) => ({ ...w, start: w.start + LEAD, end: w.end + LEAD })) }));
const byId = Object.fromEntries(lines.map((l, i) => [l.id, { ...l, i }]));
const nextStart = (id) => { const i = byId[id].i; return i + 1 < lines.length ? lines[i + 1].start : byId[id].end + TAIL; };
const duration = Math.ceil((lines.at(-1).end + TAIL) * FPS) / FPS;

// ------------------------------------------------------------------ camera
function camFor(view, docH) {
  let s = view.full ? W / VW : Math.min(W / view.w, SAFE_H / view.h);
  s = clamp(s, W / VW, 2.6);
  const visW = W / s, visH = H / s;
  const x = clamp(view.x + view.w / 2 - visW / 2, 0, VW - visW);
  const y0 = view.full ? view.y : view.y + view.h / 2 - SAFE_H / s / 2;
  // the safe area (above the captions) may end at the page bottom; below it is only background
  const y = clamp(y0, 0, Math.max(0, view.full ? docH - visH : docH - SAFE_H / s));
  return { x: r3(x), y: r3(y), s: r3(s) };
}
const inside = (p, c) => p.x >= c.x + 10 && p.x <= c.x + W / c.s - 10 && p.y >= c.y + 10 && p.y <= c.y + SAFE_H / c.s - 10;

// ------------------------------------------------------------------ step times
const missing = [...new Set(manifest.steps.map((s) => s.line))].filter((id) => !byId[id]);
if (missing.length) throw new Error(`steps refer to lines not in narration.json: ${missing.join(', ')}`);
const steps = [];
let prevEnd = 0;
for (const s of manifest.steps) {
  const l = byId[s.line];
  const span = nextStart(s.line) - l.start; // the line plus its pause
  const lineDur = l.end - l.start;
  let t = l.start + (s.at ?? 0) * (s.at > 1 ? span : lineDur);
  if (s.at > 1) t = l.start + lineDur + (s.at - 1) * (span - lineDur);
  const gap = s.click ? 0.75 : 0.3;
  if (steps.length && t < prevEnd + gap && steps.at(-1).line !== undefined) t = Math.max(t, prevEnd + gap);
  const step = { ...s, t: r3(t) };
  steps.push(step);
  prevEnd = t + (s.typing ? s.dur : 0);
}

// images, camera moves, pointer, clicks, highlights
const imgs = []; // {t, src, fade}
const cams = []; // {t0, t1, cam}
const ptr = []; // {t0, t1, x, y}
const clicks = []; // t
const hls = []; // {t0, t1, boxes}
let cam = null, lastImg = null, pointer = null;
steps.forEach((s, i) => {
  const next = steps[i + 1];
  const docH = s.docH;
  const target = s.view ? camFor(s.view, docH) : cam;
  const newPage = !s.click && !s.typing && s.img !== lastImg;
  if (s.click) {
    const from = pointer ?? { x: s.pointer.x + 140, y: s.pointer.y + 90 };
    ptr.push({ t0: r3(s.t - 0.62), t1: s.t, from, to: s.pointer });
    pointer = s.pointer;
    clicks.push(s.t);
    if (target && cam && !inside(s.pointer, cam)) cams.push({ t0: r3(s.t - 1.1), t1: r3(s.t - 0.3), cam: target });
    else if (target) cams.push({ t0: r3(s.t + 0.25), t1: r3(s.t + 1.05), cam: target });
    imgs.push({ t: r3(s.t + 0.12), src: s.img, fade: 0.12 });
  } else if (s.typing) {
    if (target) cams.push({ t0: s.t, t1: r3(s.t + 0.8), cam: target });
    s.imgs.forEach((src, k) => imgs.push({ t: r3(s.t + (k * s.dur) / s.imgs.length), src, fade: 0 }));
  } else {
    if (newPage && target) cams.push({ t0: s.t, t1: s.t, cam: target }); // a new page: cut
    else if (target) cams.push({ t0: s.t, t1: r3(s.t + 0.9), cam: target });
    if (s.img !== lastImg) imgs.push({ t: s.t, src: s.img, fade: newPage ? 0 : 0.25 });
  }
  lastImg = s.typing ? s.imgs.at(-1) : s.img;
  cam = target ?? cam;
  if (s.hl?.length) {
    const t0 = r3(s.t + (s.click ? 0.35 : 0.15) + (s.typing ? s.dur : 0));
    const t1 = next ? Math.max(t0 + 0.4, next.t - 0.05) : duration;
    hls.push({ t0, t1: r3(t1), boxes: s.hl });
  }
});

// ------------------------------------------------------------------ cards, captions, chapter chips
const cards = CARDS.map((c, i) => {
  const t0 = i === 0 ? 0 : byId[c.from].start - 0.3;
  const t1 = c.to === lines.at(-1).id ? duration : nextStart(c.to) - 0.05;
  return { t0: r3(t0), t1: r3(t1), card: c.card };
});

function chunks(l) {
  const out = [];
  let cur = [];
  const len = (ws) => ws.map((w) => w.w).join(' ').length;
  l.words.forEach((w, i) => {
    cur.push(w);
    const L = len(cur);
    const sentence = /[.!?]$/.test(w.w), clause = /[,;:—]$/.test(w.w);
    const last = i === l.words.length - 1;
    const rest = len(l.words.slice(i + 1));
    // up to two caption lines (~100 characters); break at a sentence end, else at a clause, never leaving a scrap
    if (last || (sentence && L > 28 && rest > 20) || (clause && L > 64 && rest > 24) || L > 96) { out.push(cur); cur = []; }
  });
  if (out.length > 1 && len(out.at(-1)) < 22) { const t = out.pop(); out[out.length - 1].push(...t); }
  return out;
}
const captions = [];
lines.forEach((l, li) => {
  const cs = chunks(l);
  const hardEnd = li + 1 < lines.length ? lines[li + 1].start - 0.05 : duration;
  cs.forEach((ws, k) => {
    const t0 = k === 0 ? l.start - 0.05 : ws[0].start;
    const t1 = k === cs.length - 1 ? Math.min(hardEnd, l.end + 0.45) : cs[k + 1][0].start;
    captions.push({ t0: r3(t0), t1: r3(t1), text: ws.map((w) => w.w).join(' '), line: l.id });
  });
});

const underCard = (t) => cards.some((c) => t >= c.t0 && t < c.t1);
const chips = [];
for (const ch of CHAPTERS) {
  if (!ch.chip) continue;
  const ids = lines.filter((l) => l.beat === ch.beat).map((l) => l.id);
  const first = steps.find((s) => ids.includes(s.line) && !underCard(s.t + 0.01));
  if (first) chips.push({ t0: r3(first.t), t1: r3(first.t + 3.6), text: ch.chip });
}

const timeline = { fps: FPS, duration, W, H, safeH: SAFE_H, view: manifest.view, dsf: manifest.dsf, lead: LEAD, imgs, cams, ptr, clicks, hls, cards, captions, chips };
writeFileSync(path.join(WORK, 'timeline.json'), JSON.stringify(timeline));
console.log(`timeline: ${duration.toFixed(2)} s, ${steps.length} steps, ${imgs.length} image changes, ${clicks.length} clicks, ${cards.length} cards, ${captions.length} captions`);

// ------------------------------------------------------------------ script.md
const ts = (t) => `${Math.floor(t / 60)}:${String(Math.floor(t % 60)).padStart(2, '0')}`;
const md = [];
md.push('# Countersign explainer: script and shot list', '');
md.push(`Generated by \`scripts/build-timeline.mjs\` from \`narration.json\`, \`scripts/capture.mjs\` and \`scripts/storyboard.mjs\`. Do not edit by hand; re-run \`npm run all\` (see README).`, '');
md.push(`Length ${ts(duration)} (${duration.toFixed(1)} s) at ${FPS} fps, 1920×1080. Footage recorded ${manifest.capturedAt.slice(0, 16).replace('T', ' ')} UTC from the private instance (${manifest.base}), viewport ${manifest.view.width}×${manifest.view.height} at ${manifest.dsf}×.`, '');
md.push('## Chapters', '');
for (const ch of CHAPTERS) {
  const ls = lines.filter((l) => l.beat === ch.beat);
  if (ls.length) md.push(`- ${ts(ls[0].start)} ${ch.title}`);
}
md.push('');
for (const ch of CHAPTERS) {
  const ls = lines.filter((l) => l.beat === ch.beat);
  if (!ls.length) continue;
  md.push(`## ${ts(ls[0].start)} ${ch.title}`, '');
  md.push('| time | narration (= caption) | on screen |', '|---|---|---|');
  for (const l of ls) {
    const card = cards.find((c) => l.start >= c.t0 && l.start < c.t1);
    const sts = steps.filter((s) => s.line === l.id);
    const shot = [];
    if (card) shot.push(`**Card** (${card.card.type}): ${card.card.title ?? card.card.def ?? ''}`);
    for (const s of sts) {
      const what = s.click ? `click ${s.desc ? `“${s.desc}”` : ''}` : s.typing ? s.desc : s.desc ?? (s.hl?.length ? 'highlight' : 'camera move');
      shot.push(`${ts(s.t)} ${what} (${s.img}${s.typing ? `…${s.imgs.at(-1)}` : ''})`);
    }
    if (!shot.length) shot.push('(continues)');
    md.push(`| ${ts(l.start)}–${ts(l.end)} | ${l.text.replace(/\|/g, '\\|')} | ${shot.join('<br>').replace(/\|/g, '\\|')} |`);
  }
  md.push('');
}
writeFileSync(path.join(VIDEO, 'script.md'), md.join('\n'));
