/**
 * Sound and the final files.
 *  1. work/clicks.wav: a soft synthesized click at every pointer click (no samples, no outside audio).
 *  2. work/mix.wav: the voice (work/audio/narration.wav, delayed by LEAD) with the clicks well under it,
 *     normalized in two passes to -16 LUFS integrated, -1.5 dBTP, exactly as long as the video.
 *  3. countersign-explainer.mp4 (voice and captions) and countersign-explainer-captions-only.mp4 (same
 *     picture with a silent AAC track, so it plays everywhere), both H.264 + AAC with faststart.
 *
 * With VOICE=none only step 3's captions-only file is written.
 *
 *   node scripts/finish.mjs
 */
import { spawnSync } from 'node:child_process';
import { writeFileSync } from 'node:fs';
import path from 'node:path';
import { FFMPEG, NARRATED, OUTPUT, WORK, readJson, requireTools } from './lib/config.mjs';
import { LEAD } from './storyboard.mjs';

const SAMPLE_RATE = 48_000;
const LOUDNESS = 'I=-16:TP=-1.5:LRA=11'; // the usual target for speech on the web
const TITLE = 'Countersign: change requests for Excel and Word (explainer)';
const CLICK = {
  length: 0.045, // seconds
  noiseDecay: 0.0035, // seconds: the "tick"
  toneHz: 1850,
  toneDecay: 0.006, // seconds: a little pitch so it reads as a click, not static
  gain: 0.16, // well under the voice
};

requireTools(['ffmpeg']);
const T = readJson(path.join(WORK, 'timeline.json'));

function ff(args, captureStderr = false) {
  const r = spawnSync(FFMPEG, ['-y', '-hide_banner', ...args], {
    encoding: 'utf8',
    maxBuffer: 1 << 26,
  });
  if (r.status !== 0) throw new Error(`ffmpeg failed: ${args.join(' ')}\n${r.stderr.slice(-2000)}`);
  return captureStderr ? r.stderr : '';
}

/** 16-bit mono PCM WAV. */
function writeWav(file, samples) {
  const bytes = samples.length * 2;
  const buf = Buffer.alloc(44 + bytes);
  buf.write('RIFF', 0);
  buf.writeUInt32LE(36 + bytes, 4);
  buf.write('WAVE', 8);
  buf.write('fmt ', 12);
  buf.writeUInt32LE(16, 16); // fmt chunk size
  buf.writeUInt16LE(1, 20); // PCM
  buf.writeUInt16LE(1, 22); // mono
  buf.writeUInt32LE(SAMPLE_RATE, 24);
  buf.writeUInt32LE(SAMPLE_RATE * 2, 28); // bytes per second
  buf.writeUInt16LE(2, 32); // bytes per frame
  buf.writeUInt16LE(16, 34); // bits per sample
  buf.write('data', 36);
  buf.writeUInt32LE(bytes, 40);
  for (let i = 0; i < samples.length; i++) {
    const v = Math.max(-32767, Math.min(32767, Math.round(samples[i] * 32767)));
    buf.writeInt16LE(v, 44 + i * 2);
  }
  writeFileSync(file, buf);
}

function writeClicks(file) {
  const n = Math.round(T.duration * SAMPLE_RATE);
  const out = new Float32Array(n);
  let seed = 7; // a fixed seed: every render has the same clicks
  const noise = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff) * 2 - 1;
  for (const t of T.clicks) {
    const at = Math.round(t * SAMPLE_RATE);
    let lowpassed = 0;
    for (let i = 0; i < SAMPLE_RATE * CLICK.length && at + i < n; i++) {
      const s = i / SAMPLE_RATE;
      lowpassed += 0.35 * (noise() - lowpassed);
      const tick = 0.55 * lowpassed * Math.exp(-s / CLICK.noiseDecay);
      const tone = 0.45 * Math.sin(2 * Math.PI * CLICK.toneHz * s) * Math.exp(-s / CLICK.toneDecay);
      out[at + i] += CLICK.gain * (tick + tone);
    }
  }
  writeWav(file, out);
}

/** Voice plus clicks, loudness-normalized in two passes (measure, then apply linearly). */
function writeMix(file) {
  const clicks = path.join(WORK, 'clicks.wav');
  writeClicks(clicks);
  const delayMs = Math.round(LEAD * 1000);
  const graph = [
    `[0:a]aresample=${SAMPLE_RATE},aformat=channel_layouts=mono,adelay=${delayMs}:all=1[v]`,
    '[1:a]aformat=channel_layouts=mono[c]',
    `[v][c]amix=inputs=2:normalize=0:duration=longest,apad,atrim=0:${T.duration.toFixed(3)}`,
  ].join(';');
  const inputs = ['-i', path.join(WORK, 'audio/narration.wav'), '-i', clicks];
  const measured = ff(
    [
      ...inputs,
      '-filter_complex',
      `${graph},loudnorm=${LOUDNESS}:print_format=json`,
      '-f',
      'null',
      '-',
    ],
    true,
  );
  const m = JSON.parse(measured.slice(measured.lastIndexOf('{'), measured.lastIndexOf('}') + 1));
  const apply =
    `loudnorm=${LOUDNESS}:measured_I=${m.input_i}:measured_TP=${m.input_tp}:measured_LRA=${m.input_lra}` +
    `:measured_thresh=${m.input_thresh}:offset=${m.target_offset}:linear=true`;
  ff([
    ...inputs,
    ...['-filter_complex', `${graph},${apply},aresample=${SAMPLE_RATE}`],
    ...['-ar', String(SAMPLE_RATE), '-ac', '2', file],
  ]);
  console.log(`mix: measured ${m.input_i} LUFS, normalized to -16 LUFS (${m.normalization_type})`);
}

const video = path.join(WORK, 'video.mp4');
const mp4 = [
  '-map',
  '0:v',
  '-map',
  '1:a',
  '-c:v',
  'copy',
  '-c:a',
  'aac',
  '-shortest',
  '-movflags',
  '+faststart',
];

if (NARRATED) {
  const mix = path.join(WORK, 'mix.wav');
  writeMix(mix);
  ff([
    '-i',
    video,
    '-i',
    mix,
    ...mp4,
    '-b:a',
    '192k',
    '-metadata',
    `title=${TITLE}`,
    OUTPUT.narrated,
  ]);
}
ff([
  ...['-i', video, '-f', 'lavfi', '-i', `anullsrc=r=${SAMPLE_RATE}:cl=stereo`],
  ...[...mp4, '-b:a', '96k', '-metadata', `title=${TITLE}, captions only`, OUTPUT.captionsOnly],
]);
const written = NARRATED ? [OUTPUT.narrated, OUTPUT.captionsOnly] : [OUTPUT.captionsOnly];
console.log(`wrote ${written.map((f) => path.basename(f)).join(' and ')}`);
