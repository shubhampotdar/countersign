/** The log is one JSON object per line, filtered by level, and an error's message never reaches it. */
import { describe, expect, it } from 'vitest';
import { createLogger, errorFields } from '../../src/server/log';

function collect(level: Parameters<typeof createLogger>[0]): {
  lines: Array<Record<string, unknown>>;
  log: ReturnType<typeof createLogger>;
} {
  const lines: Array<Record<string, unknown>> = [];
  return { lines, log: createLogger(level, (line) => lines.push(JSON.parse(line))) };
}

describe('the log', () => {
  it('writes time, level, message and fields, and drops lines below its level', () => {
    const { lines, log } = collect('info');
    log.debug('not written');
    log.info('Request', { route: 'GET /api/bootstrap', status: 200 });
    expect(lines).toHaveLength(1);
    expect(lines[0]).toMatchObject({
      level: 'info',
      message: 'Request',
      route: 'GET /api/bootstrap',
      status: 200,
    });
    expect(Date.parse(String(lines[0].time))).not.toBeNaN();
  });

  it('never lets a field replace the time, the level or the message', () => {
    const { lines, log } = collect('debug');
    log
      .child({ level: 'debug' })
      .error('Request failed', { message: undefined, time: 'yesterday', level: 'info' });
    expect(lines[0]).toMatchObject({ level: 'error', message: 'Request failed' });
    expect(Date.parse(String(lines[0].time))).not.toBeNaN();
  });

  it('adds a child logger’s fields to each of its lines', () => {
    const { lines, log } = collect('debug');
    log.child({ requestId: 'r1' }).warn('Slow', { durationMs: 900 });
    expect(lines[0]).toMatchObject({ level: 'warn', requestId: 'r1', durationMs: 900 });
  });

  it('keeps an error’s type and stack frames but not its message, which can quote a file', () => {
    const fields = errorFields(new TypeError('cell B4 holds =SECRET_FORMULA()'));
    expect(fields.errorType).toBe('TypeError');
    expect(String(fields.stack)).toMatch(/^at /);
    expect(JSON.stringify(fields)).not.toContain('SECRET_FORMULA');
  });
});
