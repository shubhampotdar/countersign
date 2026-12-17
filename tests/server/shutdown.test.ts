/**
 * The shutdown deadline (D24): requests get COUNTERSIGN_SHUTDOWN_SECONDS to
 * finish, and so does the engine. Work still running then is stopped, so the
 * process ends on time whatever is queued.
 */
import { createServer } from 'node:http';
import { expect, it } from 'vitest';
import { createLogger } from '../../src/server/log';
import { stopServing } from '../../src/server/serve';
import { PATIENT_TEST_MS } from './harness';

it(
  'stops the engine at the deadline when its tasks would not end in time',
  async () => {
    const server = createServer();
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    const lines: Array<Record<string, unknown>> = [];
    let destroyed = false;
    // an engine whose tasks would run for a minute: close() waits for them, destroy() does not
    const tasks = { finish: (): void => undefined };
    const finished = new Promise<void>((resolve) => {
      tasks.finish = resolve;
    });
    const slow = setTimeout(() => tasks.finish(), 60_000);
    const engine = {
      close: () => finished,
      destroy: () => {
        destroyed = true;
        tasks.finish();
        return Promise.resolve();
      },
    };
    const services = { engine, close: () => engine.close() };
    const started = Date.now();
    await stopServing(
      server,
      services as never,
      200,
      createLogger('debug', (line) => lines.push(JSON.parse(line))),
    );
    clearTimeout(slow);
    expect(destroyed).toBe(true);
    // at the deadline, not when the work would have ended (a minute)
    expect(Date.now() - started).toBeLessThan(30_000);
    expect(lines.map((l) => l.message)).toContain(
      'The engine was still working at the shutdown deadline, and was stopped',
    );
  },
  PATIENT_TEST_MS,
);
