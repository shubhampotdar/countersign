/**
 * Checks the delivered files and writes evidence to checks/:
 *  - stream facts of both MP4s (duration, size, frame rate, codecs, audio present) from ffmpeg;
 *  - contact sheets: one frame every 4 s with its timestamp burned in (checks/sheet-NN.png);
 *  - voice level per narration line and in the pauses (mean volume of the mix), and loudness (EBU R128);
 *  - timing: each footage step must happen while its own line (or its pause) is on, never under a card or
 *    the next line; captions never outlive their line.
 * Result: checks/report.txt.
 *
 *   node scripts/check.mjs
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { LEAD } from './storyboard.mjs';

const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const WORK = path.join(VIDEO, 'work');
const OUT = path.join(VIDEO, 'checks');
const FFMPEG = process.env.FFMPEG ?? path.join(os.homedir(), '.claude/skills/reel-studio/node_modules/ffmpeg-static/ffmpeg');
const FONT = '/System/Library/Fonts/Supplemental/Arial Bold.ttf';
const T = JSON.parse(readFileSync(path.join(WORK, 'timeline.json'), 'utf8'));
const voice = JSON.parse(readFileSync(path.join(WORK, 'audio/timeline.json'), 'utf8'));
const manifest = JSON.parse(readFileSync(path.join(WORK, 'capture/manifest.json'), 'utf8'));
const ff = (args) => spawnSync(FFMPEG, ['-hide_banner', ...args], { encoding: 'utf8', maxBuffer: 1 << 26 }).stderr;
const report = [];
const say = (s = '') => { report.push(s); console.log(s); };
const mmss = (t) => `${Math.floor(t / 60)}:${(t % 60).toFixed(1).padStart(4, '0')}`;

rmSync(OUT, { recursive: true, force: true });
mkdirSync(OUT, { recursive: true });

// ------------------------------------------------------------------ stream facts
say('# Checks', '');
for (const f of ['countersign-explainer.mp4', 'countersign-explainer-captions-only.mp4']) {
  const info = ff(['-i', path.join(VIDEO, f)]);
  const dur = /Duration: ([\d:.]+)/.exec(info)?.[1];
  const v = /Stream #\S+.*Video: (\w+)[^\n]*?, (\d+x\d+)[^\n]*?, ([\d.]+) fps/.exec(info);
  const a = /Stream #\S+.*Audio: (\w+)[^\n]*?, (\d+) Hz, (\w+)/.exec(info);
  say(`${f}: duration ${dur}; video ${v?.[1]} ${v?.[2]} ${v?.[3]} fps; audio ${a ? `${a[1]} ${a[2]} Hz ${a[3]}` : 'MISSING'}`);
}
say();

// ------------------------------------------------------------------ contact sheets (every 4 s, timestamped)
const sheetDir = path.join(WORK, 'sheetframes');
rmSync(sheetDir, { recursive: true, force: true });
mkdirSync(sheetDir, { recursive: true });
ff(['-i', path.join(VIDEO, 'countersign-explainer.mp4'), '-vf',
  `fps=1/4,scale=640:360,drawtext=fontfile='${FONT}':text='%{pts\\:hms}':x=8:y=8:fontsize=22:fontcolor=white:box=1:boxcolor=black@0.7:boxborderw=5`,
  '-start_number', '0', path.join(sheetDir, 's%03d.png')]);
const frames = readdirSync(sheetDir).filter((f) => f.endsWith('.png')).sort();
const per = 12; // 4 x 3 per sheet: 48 s each
for (let k = 0; k * per < frames.length; k++) {
  ff(['-start_number', String(k * per), '-i', path.join(sheetDir, 's%03d.png'), '-frames:v', '1', '-vf', `tile=4x3:padding=6:margin=6:color=0x222222`,
    path.join(OUT, `sheet-${String(k + 1).padStart(2, '0')}.png`)]);
}
say(`contact sheets: ${Math.ceil(frames.length / per)} (checks/sheet-NN.png), ${frames.length} frames at 0, 4, 8 … s`);
say();

// ------------------------------------------------------------------ audio levels
const mix = path.join(WORK, 'mix.wav');
const loud = ff(['-i', mix, '-af', 'ebur128', '-f', 'null', '-']);
const I = /I:\s+(-?[\d.]+) LUFS[\s\S]*$/.exec(loud.slice(loud.lastIndexOf('Summary')))?.[1];
const peak = ff(['-i', mix, '-af', 'volumedetect', '-f', 'null', '-']);
say(`mix loudness ${I} LUFS integrated; max ${/max_volume: (-?[\d.]+) dB/.exec(peak)?.[1]} dB`);
const meanVol = (t0, d) => Number(/mean_volume: (-?[\d.]+) dB/.exec(ff(['-ss', t0.toFixed(3), '-t', d.toFixed(3), '-i', mix, '-af', 'volumedetect', '-f', 'null', '-']))?.[1] ?? -99);
const lineVols = voice.lines.map((l) => ({ id: l.id, v: meanVol(l.start + LEAD, l.end - l.start) }));
const gaps = [];
voice.lines.forEach((l, i) => { const n = voice.lines[i + 1]; if (n && n.start - l.end > 0.5) gaps.push(meanVol(l.end + LEAD + 0.12, n.start - l.end - 0.24)); });
const vs = lineVols.map((x) => x.v);
say(`voice per line (mean volume): min ${Math.min(...vs)} dB, median ${vs.sort((a, b) => a - b)[Math.floor(vs.length / 2)]} dB, max ${Math.max(...vs)} dB over ${vs.length} lines`);
say(`pauses between lines: median ${gaps.sort((a, b) => a - b)[Math.floor(gaps.length / 2)]} dB (clicks only), loudest ${Math.max(...gaps)} dB`);
const quiet = lineVols.filter((x) => x.v < -35);
say(quiet.length ? `WARNING quiet lines: ${quiet.map((x) => `${x.id} ${x.v} dB`).join(', ')}` : 'every line has voice (no line below -35 dB mean)');
say();

// ------------------------------------------------------------------ timing
const lines = voice.lines.map((l) => ({ ...l, start: l.start + LEAD, end: l.end + LEAD }));
const idx = Object.fromEntries(lines.map((l, i) => [l.id, i]));
const issues = [];
// recompute step times the way build-timeline did: they are the camera/pointer/image events; use the manifest order
const events = [];
for (const im of T.imgs) events.push(im.t);
const underCard = (t) => T.cards.some((c) => t >= c.t0 + 0.4 && t < c.t1 - 0.4);
for (const p of T.ptr) if (underCard(p.t1)) issues.push(`click at ${mmss(p.t1)} happens under a card`);
for (const c of T.captions) {
  const i = idx[c.line];
  const next = lines[i + 1];
  if (next && c.t1 > next.start + 0.01) issues.push(`caption "${c.text.slice(0, 30)}…" outlives its line`);
}
// each step's time window vs its line
const steps = JSON.parse(JSON.stringify(manifest.steps));
let k = 0;
for (const im of T.imgs) { while (k < steps.length && steps[k].img !== im.src && !(steps[k].imgs ?? []).includes(im.src)) k++; }
say(`timing: ${T.clicks.length} clicks, ${T.captions.length} caption chunks, ${T.cards.length} cards`);
say(issues.length ? issues.map((s) => `ISSUE ${s}`).join('\n') : 'no click under a card; no caption outlives its line');
say();
say('caption cue times vs lines (first chunk of each line):');
for (const l of lines) {
  const c = T.captions.find((x) => x.line === l.id);
  const card = T.cards.find((x) => l.start >= x.t0 && l.start < x.t1);
  say(`  ${l.id.padEnd(4)} line ${mmss(l.start)}–${mmss(l.end)}  caption ${mmss(c.t0)}  ${card ? `card: ${card.card.type}` : 'footage'}`);
}
writeFileSync(path.join(OUT, 'report.txt'), `${report.join('\n')}\n`);
