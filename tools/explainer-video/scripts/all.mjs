/**
 * The one command: record every shot again and render the video from scratch. See --help.
 */
import { spawnSync } from 'node:child_process';
import { copyFileSync } from 'node:fs';
import path from 'node:path';
import { parseArgs } from 'node:util';
import {
  KOKORO_NARRATE,
  KOKORO_PYTHON,
  NARRATED,
  APP_DIR,
  PORT,
  VIDEO,
  VOICE_TIMING,
  WORK,
  requireTools,
} from './lib/config.mjs';

const STEPS = [
  { id: 'snapshot', label: 'copy the app into work/app and build it', tools: ['app', 'rsync'] },
  { id: 'seed', label: 'seed fresh demo data into work/data', tools: ['app'] },
  {
    id: 'prepare',
    label: 'start the copy, find and add the example change requests',
    tools: ['app'],
  },
  { id: 'capture', label: 'record the footage, stop the copy', tools: ['chrome', 'puppeteer'] },
  { id: 'voice', label: 'synthesize the voice (Kokoro, local)', tools: ['kokoro'] },
  { id: 'timeline', label: 'build the timeline and script.md', tools: [] },
  { id: 'render', label: 'render the picture', tools: ['chrome', 'puppeteer', 'ffmpeg'] },
  { id: 'finish', label: 'mix the sound, write the MP4s', tools: ['ffmpeg'] },
  { id: 'check', label: 'contact sheets and checks in work/checks', tools: ['ffmpeg', 'font'] },
];
const ORDER = STEPS.map((s) => s.id);

const HELP = `Usage: node scripts/all.mjs [--from <step>] [--no-snapshot]

Records the explainer from the running app and renders it. Steps, in order:
${STEPS.map((s) => `  ${s.id.padEnd(9)} ${s.label}`).join('\n')}

  --from <step>    start at a later step. Starting at prepare or capture re-seeds first,
                   because recording approves and merges change requests.
  --no-snapshot    keep the current copy of the app in work/app
  --help           this text

Settings (environment or .env; see env.example):
  APP_DIR         the app to film (now ${path.relative(VIDEO, APP_DIR) || '.'})
  VIDEO_PORT      port for the private copy (now ${PORT})
  CHROME_PATH     Chrome or Chromium binary
  FFMPEG          ffmpeg binary (default: ffmpeg on PATH)
  VOICE           kokoro (default) or none: no synthesis, captions-only video from voice-timing.json
  KOKORO_NARRATE  path to Kokoro's narrate.py; KOKORO_PYTHON its interpreter
  CHECK_FONT      .ttf for contact-sheet timestamps`;

const { values: opt } = parseArgs({
  options: {
    from: { type: 'string', default: 'snapshot' },
    'no-snapshot': { type: 'boolean', default: false },
    help: { type: 'boolean', default: false },
  },
});
if (opt.help) {
  console.log(HELP);
  process.exit(0);
}
if (!ORDER.includes(opt.from)) {
  console.error(`--from must be one of: ${ORDER.join(', ')}`);
  process.exit(1);
}
// recording changes the data, so it always starts from freshly seeded data
const from = ['prepare', 'capture'].includes(opt.from) ? 'seed' : opt.from;
const runs = (id) =>
  ORDER.indexOf(id) >= ORDER.indexOf(from) &&
  !(id === 'snapshot' && opt['no-snapshot']) &&
  !(id === 'voice' && !NARRATED);

try {
  requireTools(STEPS.filter((s) => runs(s.id)).flatMap((s) => s.tools));
} catch (e) {
  console.error(e.message);
  process.exit(1);
}

function run(label, cmd, args) {
  console.log(`\n=== ${label}`);
  const t0 = Date.now();
  const r = spawnSync(cmd, args, { cwd: VIDEO, stdio: 'inherit' });
  if (r.status !== 0) {
    console.error(`${label} failed`);
    process.exit(r.status ?? 1);
  }
  console.log(`--- ${label}: ${((Date.now() - t0) / 1000).toFixed(0)} s`);
}
const node = (label, script, args = []) =>
  run(label, process.execPath, [path.join('scripts', script), ...args]);

if (runs('snapshot')) node('copy the app into work/app', 'app.mjs', ['snapshot']);
if (runs('seed')) node('seed private data (work/data)', 'app.mjs', ['seed']);
if (runs('prepare')) {
  node(`start the private copy on port ${PORT}`, 'app.mjs', ['start']);
  node('add the example change requests', 'prepare.mjs');
}
if (runs('capture')) {
  node('record the footage', 'capture.mjs');
  node('stop the private copy', 'app.mjs', ['stop']);
}
if (runs('voice')) {
  run('synthesize the voice (Kokoro, local)', KOKORO_PYTHON, [
    KOKORO_NARRATE,
    'narration.json',
    'work/audio/',
  ]);
  // keep the timings in the repo, so the video can be rebuilt without Kokoro (VOICE=none)
  copyFileSync(path.join(WORK, 'audio/timeline.json'), VOICE_TIMING);
}
if (runs('timeline')) node('build the timeline and script.md', 'build-timeline.mjs');
if (runs('render')) node('render the picture', 'render.mjs');
if (runs('finish')) node('mix the sound, write the MP4s', 'finish.mjs');
if (runs('check')) node('check', 'check.mjs');
