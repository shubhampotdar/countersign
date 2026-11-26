/**
 * Sound and final files.
 *  1. work/clicks.wav: a soft synthesized click at every pointer click (no samples, no external audio).
 *  2. work/mix.wav: the voice (work/audio/narration.wav, delayed by LEAD) plus the clicks well under it,
 *     normalized in two passes to -16 LUFS integrated, -1.5 dBTP, 48 kHz, exactly as long as the video.
 *  3. countersign-explainer.mp4 (narrated, captioned) and countersign-explainer-captions-only.mp4 (same
 *     picture, silent AAC track so it still plays everywhere), both H.264 + AAC, faststart.
 *
 *   node scripts/finish.mjs
 */
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { LEAD } from './storyboard.mjs';

const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const WORK = path.join(VIDEO, 'work');
const FFMPEG = process.env.FFMPEG ?? path.join(os.homedir(), '.claude/skills/reel-studio/node_modules/ffmpeg-static/ffmpeg');
const T = JSON.parse(readFileSync(path.join(WORK, 'timeline.json'), 'utf8'));
const SR = 48000;

function ff(args, capture = false) {
  const r = spawnSync(FFMPEG, ['-y', '-hide_banner', ...args], { encoding: 'utf8', maxBuffer: 1 << 26 });
  if (r.status !== 0) throw new Error(`ffmpeg failed: ${args.join(' ')}\n${r.stderr.slice(-2000)}`);
  return capture ? r.stderr : '';
}

// ------------------------------------------------------------------ clicks
function writeWav(file, samples) {
  const buf = Buffer.alloc(44 + samples.length * 2);
  buf.write('RIFF', 0); buf.writeUInt32LE(36 + samples.length * 2, 4); buf.write('WAVE', 8); buf.write('fmt ', 12);
  buf.writeUInt32LE(16, 16); buf.writeUInt16LE(1, 20); buf.writeUInt16LE(1, 22); buf.writeUInt32LE(SR, 24);
  buf.writeUInt32LE(SR * 2, 28); buf.writeUInt16LE(2, 32); buf.writeUInt16LE(16, 34); buf.write('data', 36); buf.writeUInt32LE(samples.length * 2, 40);
  for (let i = 0; i < samples.length; i++) buf.writeInt16LE(Math.max(-32767, Math.min(32767, Math.round(samples[i] * 32767))), 44 + i * 2);
  writeFileSync(file, buf);
}
const n = Math.round(T.duration * SR);
const clicks = new Float32Array(n);
let seed = 7;
const rnd = () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff) * 2 - 1;
for (const t of T.clicks) {
  const at = Math.round(t * SR);
  let lp = 0;
  for (let i = 0; i < SR * 0.045 && at + i < n; i++) {
    const s = i / SR;
    lp += 0.35 * (rnd() - lp); // softened noise
    const v = 0.55 * lp * Math.exp(-s / 0.0035) + 0.45 * Math.sin(2 * Math.PI * 1850 * s) * Math.exp(-s / 0.006);
    clicks[at + i] += 0.16 * v;
  }
}
writeWav(path.join(WORK, 'clicks.wav'), clicks);

// ------------------------------------------------------------------ mix and normalize (two-pass loudnorm)
const delay = Math.round(LEAD * 1000);
const graph = `[0:a]aresample=${SR},aformat=channel_layouts=mono,adelay=${delay}:all=1[v];[1:a]aformat=channel_layouts=mono[c];[v][c]amix=inputs=2:normalize=0:duration=longest,apad,atrim=0:${T.duration.toFixed(3)}`;
const inputs = ['-i', path.join(WORK, 'audio/narration.wav'), '-i', path.join(WORK, 'clicks.wav')];
const m = ff([...inputs, '-filter_complex', `${graph},loudnorm=I=-16:TP=-1.5:LRA=11:print_format=json`, '-f', 'null', '-'], true);
const j = JSON.parse(m.slice(m.lastIndexOf('{'), m.lastIndexOf('}') + 1));
ff([...inputs, '-filter_complex', `${graph},loudnorm=I=-16:TP=-1.5:LRA=11:measured_I=${j.input_i}:measured_TP=${j.input_tp}:measured_LRA=${j.input_lra}:measured_thresh=${j.input_thresh}:offset=${j.target_offset}:linear=true,aresample=${SR}`,
  '-ar', String(SR), '-ac', '2', path.join(WORK, 'mix.wav')]);
console.log(`mix: measured ${j.input_i} LUFS → -16 LUFS (two-pass, linear=${j.normalization_type})`);

// ------------------------------------------------------------------ final files
const video = path.join(WORK, 'video.mp4');
const narrated = path.join(VIDEO, 'countersign-explainer.mp4');
const silent = path.join(VIDEO, 'countersign-explainer-captions-only.mp4');
ff(['-i', video, '-i', path.join(WORK, 'mix.wav'), '-map', '0:v', '-map', '1:a', '-c:v', 'copy', '-c:a', 'aac', '-b:a', '192k', '-shortest', '-movflags', '+faststart',
  '-metadata', 'title=Countersign: change requests for Excel and Word (explainer)', narrated]);
ff(['-i', video, '-f', 'lavfi', '-i', `anullsrc=r=${SR}:cl=stereo`, '-map', '0:v', '-map', '1:a', '-c:v', 'copy', '-c:a', 'aac', '-b:a', '96k', '-shortest', '-movflags', '+faststart',
  '-metadata', 'title=Countersign: change requests for Excel and Word (explainer, captions only)', silent]);
console.log(`wrote ${path.basename(narrated)} and ${path.basename(silent)}`);
