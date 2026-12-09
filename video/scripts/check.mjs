/**
 * Checks the finished files and writes the evidence to work/checks/:
 *  - stream facts of each MP4 (duration, frame size and rate, codecs, audio present);
 *  - contact sheets: a frame every 4 s with its timestamp burned in (sheet-NN.png, 48 s per sheet);
 *  - with the voice: loudness of the mix, voice level per narration line and in the pauses;
 *  - timing: no click while a card covers the screen, no caption still showing when the next line starts.
 * The summary is work/checks/report.txt. Nothing here changes the video.
 *
 *   node scripts/check.mjs
 */
import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import {
  CHECK_FONT,
  FFMPEG,
  NARRATED,
  OUTPUT,
  WORK,
  readJson,
  readVoiceTiming,
  requireTools,
} from './lib/config.mjs';
import { LEAD } from './storyboard.mjs';

const OUT = path.join(WORK, 'checks');
const SHEET = { every: 4, cols: 4, rows: 3, frameW: 640, frameH: 360 }; // seconds, tiles, pixels
const QUIET_LINE_DB = -35; // a narration line quieter than this has probably lost its voice
const PAUSE_MIN = 0.5; // seconds: shorter gaps between lines are not measured
const PAUSE_MARGIN = 0.12; // seconds trimmed off both ends of a pause, away from the words
const CARD_EDGE = 0.4; // seconds at the start and end of a card when a click may still show (fades)

requireTools(['ffmpeg', 'font']);
const T = readJson(path.join(WORK, 'timeline.json'));
const voice = readVoiceTiming();
const ff = (args) =>
  spawnSync(FFMPEG, ['-hide_banner', ...args], { encoding: 'utf8', maxBuffer: 1 << 26 }).stderr;
const report = [];
const say = (s = '') => {
  report.push(s);
  console.log(s);
};
const mmss = (t) => `${Math.floor(t / 60)}:${(t % 60).toFixed(1).padStart(4, '0')}`;
const median = (xs) => [...xs].sort((a, b) => a - b)[Math.floor(xs.length / 2)];

rmSync(OUT, { recursive: true, force: true });
mkdirSync(OUT, { recursive: true });

// ------------------------------------------------------------------ stream facts
const files = [OUTPUT.narrated, OUTPUT.captionsOnly].filter(existsSync);
say('# Checks');
say();
for (const f of files) {
  const info = ff(['-i', f]);
  const dur = /Duration: ([\d:.]+)/.exec(info)?.[1];
  const v = /Stream #\S+.*Video: (\w+)[^\n]*?, (\d+x\d+)[^\n]*?, ([\d.]+) fps/.exec(info);
  const a = /Stream #\S+.*Audio: (\w+)[^\n]*?, (\d+) Hz, (\w+)/.exec(info);
  const audio = a ? `${a[1]} ${a[2]} Hz ${a[3]}` : 'MISSING';
  say(
    `${path.basename(f)}: duration ${dur}; video ${v?.[1]} ${v?.[2]} ${v?.[3]} fps; audio ${audio}`,
  );
}
say();

// ------------------------------------------------------------------ contact sheets
const frameDir = path.join(OUT, 'frames');
mkdirSync(frameDir, { recursive: true });
const stamp = `drawtext=fontfile='${CHECK_FONT}':text='%{pts\\:hms}':x=8:y=8:fontsize=22:fontcolor=white:box=1:boxcolor=black@0.7:boxborderw=5`;
ff([
  ...['-i', files[0], '-vf', `fps=1/${SHEET.every},scale=${SHEET.frameW}:${SHEET.frameH},${stamp}`],
  ...['-start_number', '0', path.join(frameDir, 's%03d.png')],
]);
const frames = readdirSync(frameDir).filter((f) => f.endsWith('.png'));
const perSheet = SHEET.cols * SHEET.rows;
for (let k = 0; k * perSheet < frames.length; k++) {
  ff([
    ...[
      '-start_number',
      String(k * perSheet),
      '-i',
      path.join(frameDir, 's%03d.png'),
      '-frames:v',
      '1',
    ],
    ...['-vf', `tile=${SHEET.cols}x${SHEET.rows}:padding=6:margin=6:color=0x222222`],
    path.join(OUT, `sheet-${String(k + 1).padStart(2, '0')}.png`),
  ]);
}
rmSync(frameDir, { recursive: true, force: true });
say(
  `contact sheets: ${Math.ceil(frames.length / perSheet)}, ${frames.length} frames, one every ${SHEET.every} s`,
);
say();

// ------------------------------------------------------------------ audio levels (narrated version only)
if (NARRATED) {
  const mix = path.join(WORK, 'mix.wav');
  const loud = ff(['-i', mix, '-af', 'ebur128', '-f', 'null', '-']);
  const integrated = /I:\s+(-?[\d.]+) LUFS/.exec(loud.slice(loud.lastIndexOf('Summary')))?.[1];
  const peak = /max_volume: (-?[\d.]+) dB/.exec(
    ff(['-i', mix, '-af', 'volumedetect', '-f', 'null', '-']),
  )?.[1];
  say(`mix loudness ${integrated} LUFS integrated; max ${peak} dB`);
  const meanVol = (t0, d) => {
    const out = ff([
      '-ss',
      t0.toFixed(3),
      '-t',
      d.toFixed(3),
      '-i',
      mix,
      '-af',
      'volumedetect',
      '-f',
      'null',
      '-',
    ]);
    return Number(/mean_volume: (-?[\d.]+) dB/.exec(out)?.[1] ?? -99);
  };
  const lineVols = voice.lines.map((l) => ({
    id: l.id,
    v: meanVol(l.start + LEAD, l.end - l.start),
  }));
  const pauses = [];
  voice.lines.forEach((l, i) => {
    const next = voice.lines[i + 1];
    if (next && next.start - l.end > PAUSE_MIN) {
      pauses.push(meanVol(l.end + LEAD + PAUSE_MARGIN, next.start - l.end - 2 * PAUSE_MARGIN));
    }
  });
  const vs = lineVols.map((x) => x.v);
  say(
    `voice per line (mean volume): min ${Math.min(...vs)} dB, median ${median(vs)} dB, max ${Math.max(...vs)} dB over ${vs.length} lines`,
  );
  say(
    `pauses between lines: median ${median(pauses)} dB (clicks only), loudest ${Math.max(...pauses)} dB`,
  );
  const quiet = lineVols.filter((x) => x.v < QUIET_LINE_DB);
  say(
    quiet.length
      ? `WARNING quiet lines: ${quiet.map((x) => `${x.id} ${x.v} dB`).join(', ')}`
      : `every line has voice (none below ${QUIET_LINE_DB} dB mean)`,
  );
  say();
}

// ------------------------------------------------------------------ timing
const lines = voice.lines.map((l) => ({ ...l, start: l.start + LEAD, end: l.end + LEAD }));
const index = Object.fromEntries(lines.map((l, i) => [l.id, i]));
const underCard = (t) => T.cards.some((c) => t >= c.t0 + CARD_EDGE && t < c.t1 - CARD_EDGE);
const issues = [];
for (const p of T.ptr)
  if (underCard(p.t1)) issues.push(`click at ${mmss(p.t1)} happens under a card`);
for (const c of T.captions) {
  const next = lines[index[c.line] + 1];
  if (next && c.t1 > next.start + 0.01)
    issues.push(`caption "${c.text.slice(0, 30)}…" outlives its line`);
}
say(
  `timing: ${T.clicks.length} clicks, ${T.captions.length} caption chunks, ${T.cards.length} cards`,
);
say(
  issues.length
    ? issues.map((s) => `ISSUE ${s}`).join('\n')
    : 'no click under a card; no caption outlives its line',
);
say();
say('first caption of each line:');
for (const l of lines) {
  const c = T.captions.find((x) => x.line === l.id);
  const card = T.cards.find((x) => l.start >= x.t0 && l.start < x.t1);
  say(
    `  ${l.id.padEnd(4)} line ${mmss(l.start)}–${mmss(l.end)}  caption ${mmss(c.t0)}  ${card ? `card: ${card.card.type}` : 'footage'}`,
  );
}
writeFileSync(path.join(OUT, 'report.txt'), `${report.join('\n')}\n`);
