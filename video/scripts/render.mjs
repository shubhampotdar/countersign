/**
 * Renders the scene (scene/scene.html + work/timeline.json) frame by frame in headless Chrome and encodes
 * H.264 with ffmpeg. Each frame is drawn by window.seek(t), a pure function of time, so workers can render
 * separate ranges in parallel and the result is identical frame for frame.
 *
 *   node scripts/render.mjs [--workers 6] [--out work/video.mp4] [--no-captions]
 *   node scripts/render.mjs --stills 12.5,40,... --out-dir work/stills     (single frames as PNG)
 */
import { spawn } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { KIND } from './storyboard.mjs';

const VIDEO = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const WORK = path.join(VIDEO, 'work');
export const FFMPEG = process.env.FFMPEG ?? path.join(os.homedir(), '.claude/skills/reel-studio/node_modules/ffmpeg-static/ffmpeg');
const require = createRequire(path.join(WORK, 'app', 'package.json'));
const puppeteer = require('puppeteer-core');
const CHROME = process.env.CHROME_PATH ?? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome';

const { values: opt } = parseArgs({ options: {
  workers: { type: 'string', default: String(Math.max(2, Math.min(6, os.cpus().length - 2))) },
  out: { type: 'string', default: path.join(WORK, 'video.mp4') },
  'no-captions': { type: 'boolean', default: false },
  stills: { type: 'string' },
  'out-dir': { type: 'string', default: path.join(WORK, 'stills') },
} });
const T = JSON.parse(readFileSync(path.join(WORK, 'timeline.json'), 'utf8'));
const total = Math.round(T.duration * T.fps);

async function openScene(browser) {
  const page = await browser.newPage();
  await page.setViewport({ width: T.W, height: T.H, deviceScaleFactor: 1 });
  page.on('pageerror', (e) => console.error('scene error:', e.message));
  await page.goto(pathToFileURL(path.join(VIDEO, 'scene/scene.html')).href, { waitUntil: 'load' });
  await page.evaluate(async (tl, kinds, base, noCap) => { window.__noCaptions = noCap; await window.init(tl, kinds, base); },
    T, KIND, pathToFileURL(path.join(WORK, 'capture')).href + '/', opt['no-captions']);
  return page;
}
const launch = () => puppeteer.launch({ executablePath: CHROME, headless: true, args: ['--allow-file-access-from-files', '--disable-web-security', '--hide-scrollbars', '--force-color-profile=srgb'] });

async function renderRange(a, b, file, idx) {
  const browser = await launch();
  const page = await openScene(browser);
  const ff = spawn(FFMPEG, ['-y', '-loglevel', 'error', '-f', 'image2pipe', '-framerate', String(T.fps), '-c:v', 'mjpeg', '-i', '-',
    '-c:v', 'libx264', '-preset', 'medium', '-crf', '18', '-pix_fmt', 'yuv420p', '-r', String(T.fps), '-movflags', '+faststart', file], { stdio: ['pipe', 'inherit', 'inherit'] });
  const done = new Promise((res, rej) => ff.on('exit', (c) => (c === 0 ? res() : rej(new Error(`ffmpeg exit ${c}`)))));
  const t0 = Date.now();
  for (let f = a; f < b; f++) {
    await page.evaluate((t) => window.seek(t), f / T.fps);
    const buf = await page.screenshot({ type: 'jpeg', quality: 93, optimizeForSpeed: true });
    if (!ff.stdin.write(buf)) await new Promise((r) => ff.stdin.once('drain', r));
    if ((f - a) % 600 === 0) console.log(`  worker ${idx}: frame ${f - a}/${b - a} (${((f - a) / ((Date.now() - t0) / 1000 + 1e-9)).toFixed(1)} fps)`);
  }
  ff.stdin.end();
  await done;
  await browser.close();
}

async function stills(times) {
  mkdirSync(opt['out-dir'], { recursive: true });
  const browser = await launch();
  const page = await openScene(browser);
  for (const t of times) {
    const f = Math.round(t * T.fps);
    await page.evaluate((x) => window.seek(x), f / T.fps);
    await page.screenshot({ path: path.join(opt['out-dir'], `t${String(f).padStart(5, '0')}.png`) });
  }
  await browser.close();
}

async function main() {
  if (opt.stills) return stills(opt.stills.split(',').map(Number));
  const n = Number(opt.workers);
  const tmp = path.join(WORK, 'segments');
  rmSync(tmp, { recursive: true, force: true });
  mkdirSync(tmp, { recursive: true });
  const per = Math.ceil(total / n);
  const jobs = [];
  for (let i = 0; i < n; i++) {
    const a = i * per, b = Math.min(total, (i + 1) * per);
    if (a < b) jobs.push({ a, b, file: path.join(tmp, `seg${i}.mp4`), i });
  }
  console.log(`rendering ${total} frames (${T.duration.toFixed(2)} s) with ${jobs.length} workers${opt['no-captions'] ? ', no captions' : ''}`);
  const t0 = Date.now();
  await Promise.all(jobs.map((j) => renderRange(j.a, j.b, j.file, j.i)));
  writeFileSync(path.join(tmp, 'list.txt'), jobs.map((j) => `file '${j.file.replace(/'/g, "'\\''")}'`).join('\n'));
  await new Promise((res, rej) => spawn(FFMPEG, ['-y', '-loglevel', 'error', '-f', 'concat', '-safe', '0', '-i', path.join(tmp, 'list.txt'), '-c', 'copy', '-movflags', '+faststart', opt.out], { stdio: 'inherit' })
    .on('exit', (c) => (c === 0 ? res() : rej(new Error('concat failed')))));
  console.log(`video: ${path.relative(VIDEO, opt.out)} in ${((Date.now() - t0) / 1000).toFixed(0)} s`);
}
await main();
