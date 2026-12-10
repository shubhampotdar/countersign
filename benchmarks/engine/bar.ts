/**
 * The bar every engine operation must meet on any file the guard accepts at
 * the default limits: no more than 30 seconds and no more than 1.5 GB of
 * memory growth. Each case in `cases/*.ts` (and each read case of
 * `limits.ts`, through `cases/reads.ts`) is the costliest input found for
 * one operation. Each is prepared in a process of its own and, when it is
 * files, handed over on disk; a fresh process reads them, loads them as the
 * case says (not measured), collects garbage, and runs the operation while
 * another thread samples the process's resident set every 5 ms. Growth is
 * the highest sample less the resident set just before the operation.
 *
 * The operation runs as the server should run it: with V8's heap capped at
 * `HEAP_MB`. Without a cap, V8 on a machine with plenty of memory lets
 * garbage pile up, and the resident set grows hundreds of megabytes past
 * what the operation keeps: typing a cell into the costliest workbook grew
 * it by 1.8 GB uncapped, by up to 1.6 GB capped at 1.5 GB (the heap, and the
 * file's bytes outside it), and by 1.0 GB capped at 1.25 GB, in the same
 * time. An operation that needs more heap than the cap runs out of memory and
 * shows as not finished: at 1 GB, a rebuilt merge of workbooks at the cell
 * limit did.
 *
 * Prints a Markdown table, one row per case, and exits with 1 when any case
 * breaks the bar or fails.
 *
 * Usage: npm run bench:bar [-- case ...]
 */
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { Worker } from 'node:worker_threads';
import type { OperationCase, OperationCases } from './cases/types';

const BAR_MS = 30_000;
const BAR_BYTES = 1.5 * 1024 * 1024 * 1024;
/**
 * Memory growth varies by about 10% from run to run, so a case passes only
 * at least 10% under the memory bar (1,382 MB): one that passes nearer it
 * would fail on another run, and in the product a worker over its budget
 * dies under someone's edit. RESULTS.md holds the rule: the worst of three
 * runs at least 10% under the cap.
 */
const MARGIN = 0.1;
const MARGIN_BYTES = (1 - MARGIN) * BAR_BYTES;
const MB = 1024 * 1024;
/**
 * V8's heap limit for each case (`--max-old-space-size`), as the server should
 * set it; `BAR_HEAP_MB` tries another.
 */
export const HEAP_MB = Number(process.env.BAR_HEAP_MB ?? 1280);
/** A case is stopped after this long, so a hang still gives a row. */
const STOP_AFTER_MS = 300_000;

const CASES_DIR = join(dirname(import.meta.filename), 'cases');

/** Every case module: each file of `cases/` but the types. */
function caseModules(): string[] {
  return readdirSync(CASES_DIR)
    .filter((name) => name.endsWith('.ts') && name !== 'types.ts')
    .toSorted()
    .map((name) => join(CASES_DIR, name));
}

async function casesOf(module: string): Promise<OperationCases> {
  return ((await import(module)) as { CASES: OperationCases }).CASES;
}

interface Measurement {
  ms: number;
  growth: number;
  error?: string;
}

/** The resident set's highest value while `run` runs, sampled on another thread. */
async function measure(spec: OperationCase, input: unknown): Promise<Measurement> {
  const peak = new BigInt64Array(new SharedArrayBuffer(8));
  const sampler = new Worker(
    `const { workerData } = require('node:worker_threads');
     const peak = workerData;
     setInterval(() => {
       const rss = BigInt(process.memoryUsage.rss());
       if (rss > Atomics.load(peak, 0)) Atomics.store(peak, 0, rss);
     }, 5);`,
    { eval: true, workerData: peak },
  );
  await new Promise((resolve) => sampler.once('online', resolve));
  (globalThis as { gc?: () => void }).gc?.();
  const before = process.memoryUsage.rss();
  Atomics.store(peak, 0, BigInt(before));
  const started = performance.now();
  let error: string | undefined;
  try {
    await spec.run(input);
  } catch (caught) {
    error = (caught as Error).message;
  }
  const ms = performance.now() - started;
  const after = process.memoryUsage.rss();
  await sampler.terminate();
  const highest = Math.max(Number(Atomics.load(peak, 0)), after);
  return { ms, growth: highest - before, error };
}

async function caseOf(module: string, name: string): Promise<OperationCase> {
  const spec = (await casesOf(module))[name];
  if (!spec) throw new Error(`No case ${name} in ${module}`);
  return spec;
}

/** What `prepare` made, as files in `dir`: a buffer, or an object of buffers; anything else stays in memory. */
type Handover = { kind: 'buffer' } | { kind: 'buffers'; keys: string[] } | { kind: 'memory' };

/** In the first child: prepare one case and write what it made to `dir`, if it is files. */
async function buildOne(module: string, name: string, dir: string): Promise<void> {
  const made = await (await caseOf(module, name)).prepare();
  let handover: Handover = { kind: 'memory' };
  if (Buffer.isBuffer(made)) {
    writeFileSync(join(dir, 'input'), made);
    handover = { kind: 'buffer' };
  } else if (
    made &&
    typeof made === 'object' &&
    Object.values(made).every((value) => Buffer.isBuffer(value))
  ) {
    const keys = Object.keys(made);
    for (const key of keys) writeFileSync(join(dir, key), (made as Record<string, Buffer>)[key]);
    handover = { kind: 'buffers', keys };
  }
  console.log(JSON.stringify(handover));
}

/** In the second child: read what the first made (or prepare it here), load it, measure the operation. */
async function runOne(
  module: string,
  name: string,
  dir: string,
  handover: Handover,
): Promise<void> {
  const spec = await caseOf(module, name);
  const prepared =
    handover.kind === 'buffer'
      ? readFileSync(join(dir, 'input'))
      : handover.kind === 'buffers'
        ? Object.fromEntries(handover.keys.map((key) => [key, readFileSync(join(dir, key))]))
        : await spec.prepare();
  const input = spec.load ? await spec.load(prepared) : prepared;
  console.log(JSON.stringify(await measure(spec, input)));
}

/** Run this script in a fresh process with these arguments (and Node options); the last line it prints, parsed. */
function child(args: string[], nodeOptions = ''): { result?: unknown; error?: string } {
  const run = spawnSync('npx', ['tsx', import.meta.filename, ...args], {
    encoding: 'utf8',
    timeout: STOP_AFTER_MS,
    maxBuffer: 64 * MB,
    env: {
      ...process.env,
      NODE_OPTIONS: `${process.env.NODE_OPTIONS ?? ''} --expose-gc ${nodeOptions}`,
    },
  });
  const last = (run.stdout || '').trim().split('\n').pop() ?? '';
  if (run.error || run.status !== 0 || !last.startsWith('{'))
    return {
      error: run.error?.message ?? (run.stderr || '').trim().split('\n').slice(-3).join(' '),
    };
  return { result: JSON.parse(last) };
}

const seconds = (ms: number): string => `${(ms / 1000).toFixed(1)} s`;
const megabytes = (bytes: number): string => `${Math.round(bytes / MB).toLocaleString('en-US')} MB`;

async function main(): Promise<void> {
  if (process.argv[2] === '--build') {
    await buildOne(process.argv[3], process.argv[4], process.argv[5]);
    return;
  }
  if (process.argv[2] === '--run') {
    await runOne(
      process.argv[3],
      process.argv[4],
      process.argv[5],
      JSON.parse(process.argv[6]) as Handover,
    );
    return;
  }
  const only = new Set(process.argv.slice(2));
  const all: Array<{ module: string; name: string; spec: OperationCase }> = [];
  for (const module of caseModules())
    for (const [name, spec] of Object.entries(await casesOf(module)))
      if (only.size === 0 || only.has(name)) all.push({ module, name, spec });
  for (const name of only)
    if (!all.some((entry) => entry.name === name)) throw new Error(`No case ${name}`);

  console.log('| Operation | Case | Time | Memory growth | Result |');
  console.log('| --- | --- | --- | --- | --- |');
  let broken = 0;
  for (const { module, name, spec } of all) {
    const label = `${name} (${basename(module, '.ts')}): ${spec.what}`;
    const dir = mkdtempSync(join(tmpdir(), 'countersign-bar-'));
    let outcome: { result?: unknown; error?: string };
    try {
      const built = child(['--build', module, name, dir]);
      outcome = built.error
        ? built
        : child(
            ['--run', module, name, dir, JSON.stringify(built.result)],
            `--max-old-space-size=${HEAP_MB}`,
          );
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
    if (outcome.error !== undefined) {
      broken++;
      console.log(
        `| ${spec.operation} | ${label} | | | **did not finish**: ${outcome.error.slice(0, 300)} |`,
      );
      continue;
    }
    const result = outcome.result as Measurement;
    const over = result.ms > BAR_MS || result.growth > BAR_BYTES;
    const thin = !over && result.growth > MARGIN_BYTES;
    if (over || thin || result.error) broken++;
    const verdict = result.error
      ? `**failed**: ${result.error.slice(0, 200)}`
      : over
        ? '**over the bar**'
        : thin
          ? `**within the bar, not its margin** (memory over ${megabytes(MARGIN_BYTES)})`
          : 'within the bar';
    console.log(
      `| ${spec.operation} | ${label} | ${seconds(result.ms)} | ${megabytes(result.growth)} | ${verdict} |`,
    );
  }
  console.log(
    `\n${all.length - broken} of ${all.length} cases within the bar (${seconds(BAR_MS)}, ${megabytes(BAR_BYTES)}; memory at least 10% under it, ${megabytes(MARGIN_BYTES)}).`,
  );
  if (broken > 0) process.exitCode = 1;
}

await main();
