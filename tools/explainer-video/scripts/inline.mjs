/**
 * A small copy of the narrated video for GitHub's inline player, which plays files up to 10 MB on a free
 * account: 1280x720, H.264 High, yuv420p, mono speech-rate AAC, faststart, encoded in two passes to a
 * bitrate computed from the length so the file lands just under the limit.
 *
 *   node scripts/inline.mjs     (after finish.mjs has written countersign-explainer.mp4)
 *
 * Writes countersign-explainer-inline.mp4 (not committed; attach it to the README or a release).
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, statSync } from 'node:fs';
import path from 'node:path';
import { FFMPEG, OUTPUT, VIDEO, WORK, requireTools } from './lib/config.mjs';

const OUT = path.join(VIDEO, 'countersign-explainer-inline.mp4');
const LIMIT_BYTES = 10_276_044; // 9.8 MiB, a margin under GitHub's 10 MB
const CONTAINER_OVERHEAD = 0.03; // MP4 boxes, AAC framing and rate-control drift (measured about 2%)
const FPS = 15; // the footage is screenshots and slow camera moves; 15 fps loses nothing visible
const AUDIO = { rate: 24_000, kbps: 32 }; // mono speech
const SIZE = '1280:720';

function ffmpeg(args) {
  const r = spawnSync(FFMPEG, ['-hide_banner', '-loglevel', 'error', '-y', ...args], {
    stdio: 'inherit',
  });
  if (r.status !== 0) throw new Error(`ffmpeg failed (${r.status ?? r.error})`);
}

function durationSeconds(file) {
  const r = spawnSync(FFMPEG, ['-hide_banner', '-i', file], { encoding: 'utf8' });
  const m = /Duration: (\d+):(\d+):([\d.]+)/.exec(r.stderr);
  if (!m) throw new Error(`could not read the length of ${file}`);
  return Number(m[1]) * 3600 + Number(m[2]) * 60 + Number(m[3]);
}

function main() {
  requireTools(['ffmpeg']);
  const source = OUTPUT.narrated;
  const seconds = durationSeconds(source);
  const totalKbps = ((LIMIT_BYTES * 8) / seconds / 1000) * (1 - CONTAINER_OVERHEAD);
  const videoKbps = Math.floor(totalKbps - AUDIO.kbps);
  const dir = path.join(WORK, 'inline');
  mkdirSync(dir, { recursive: true });
  const passlog = path.join(dir, 'x264');
  const video = [
    '-vf',
    `fps=${FPS},scale=${SIZE}:flags=lanczos`,
    '-c:v',
    'libx264',
    '-profile:v',
    'high',
    '-pix_fmt',
    'yuv420p',
    '-preset',
    'veryslow',
    '-b:v',
    `${videoKbps}k`,
    '-passlogfile',
    passlog,
  ];
  ffmpeg([
    '-i',
    source,
    ...video,
    '-pass',
    '1',
    '-an',
    '-f',
    'mp4',
    process.platform === 'win32' ? 'NUL' : '/dev/null',
  ]);
  ffmpeg([
    '-i',
    source,
    ...video,
    '-pass',
    '2',
    '-c:a',
    'aac',
    '-ac',
    '1',
    '-ar',
    String(AUDIO.rate),
    '-b:a',
    `${AUDIO.kbps}k`,
    '-movflags',
    '+faststart',
    OUT,
  ]);
  const bytes = statSync(OUT).size;
  console.log(
    `${path.basename(OUT)}: ${bytes} bytes (limit ${LIMIT_BYTES}), video ${videoKbps} kb/s, audio ${AUDIO.kbps} kb/s`,
  );
  if (bytes > LIMIT_BYTES) throw new Error('over the size limit; lower the video bitrate');
}

main();
