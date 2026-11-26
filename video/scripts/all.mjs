/**
 * The one command: re-record every shot and re-render both videos from scratch.
 *
 *   node scripts/all.mjs                 snapshot ../poc, seed private data, add the examples, record, voice,
 *                                         render, mix, mux, check
 *   node scripts/all.mjs --no-snapshot   keep the current copy of the app (work/app)
 *   node scripts/all.mjs --from render   start at a later step: snapshot|seed|prepare|capture|voice|timeline|render|finish|check
 */
import { spawnSync } from 'node:child_process';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const TTS = path.join(os.homedir(), '.claude/skills/reel-studio/tts');
const args = process.argv.slice(2);
let from = args.includes('--from') ? args[args.indexOf('--from') + 1] : 'snapshot';
// recording approves and merges things, so it always needs freshly seeded data
if (from === 'prepare' || from === 'capture') from = 'seed';
const ORDER = ['snapshot', 'seed', 'prepare', 'capture', 'voice', 'timeline', 'render', 'finish', 'check'];
if (!ORDER.includes(from)) throw new Error(`--from must be one of ${ORDER.join(', ')}`);

const run = (label, cmd, a) => {
  console.log(`\n=== ${label}`);
  const t0 = Date.now();
  const r = spawnSync(cmd, a, { cwd: VIDEO, stdio: 'inherit' });
  if (r.status !== 0) { console.error(`${label} failed`); process.exit(r.status ?? 1); }
  console.log(`--- ${label}: ${((Date.now() - t0) / 1000).toFixed(0)} s`);
};
const node = (label, script, a = []) => run(label, process.execPath, [path.join('scripts', script), ...a]);
const at = (step) => ORDER.indexOf(step) >= ORDER.indexOf(from);

if (at('snapshot') && !args.includes('--no-snapshot')) node('snapshot ../poc into work/app', 'app.mjs', ['snapshot']);
if (at('seed')) node('seed private data (work/data)', 'app.mjs', ['seed']);
if (at('prepare') || at('capture')) node('start private server on :4320', 'app.mjs', ['start']);
if (at('prepare')) node('add the example change requests', 'prepare.mjs');
if (at('capture')) node('record the footage', 'capture.mjs');
if (at('capture')) node('stop private server', 'app.mjs', ['stop']);
if (at('voice')) run('synthesize the voice (Kokoro, local)', path.join(TTS, '.venv/bin/python'), [path.join(TTS, 'narrate.py'), 'narration.json', 'work/audio/']);
if (at('timeline')) node('build the timeline and script.md', 'build-timeline.mjs');
if (at('render')) node('render the picture', 'render.mjs');
if (at('finish')) node('mix the sound, write the MP4s', 'finish.mjs');
if (at('check')) node('check', 'check.mjs');
