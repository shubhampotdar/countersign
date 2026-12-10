/**
 * An error thrown by the engine or a library it uses (a zip reader, an XML
 * parser, the formula engine) can quote the file it was reading. What reaches
 * the log, a stored record or a reply is the error's class and the server's
 * own words about what it was doing, never the error's message.
 */
import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it } from 'vitest';
import { applyEdits, engineFor } from '../../src/engine';
import { errorFields } from '../../src/server/log';
import { addPeople, openTestServices, type TestServices } from './harness';

const SECRET = '=VLOOKUP(SecretDeal!A1)';

/** A library's error quoting a cell, with a line that looks like a stack frame. */
function quotingError(): TypeError {
  return new TypeError(`cell B4 holds ${SECRET}\n    at Secret Tab (/deal/terms.xlsx:4:2)`);
}

describe('what is logged about an error', () => {
  it('is its class and its stack frames, never its message, even one that looks like a frame', () => {
    const fields = errorFields(quotingError());
    expect(fields.errorType).toBe('TypeError');
    expect(String(fields.stack)).toMatch(/^at /);
    expect(JSON.stringify(fields)).not.toMatch(/VLOOKUP|SecretDeal|Secret Tab|terms\.xlsx/);
  });

  it('is its class when a library renamed it, or rewrote its message after it was made', () => {
    const renamed = new Error('x');
    renamed.name = SECRET;
    expect(errorFields(renamed).errorType).toBe('Error');
    const rewritten = new SyntaxError(`Unexpected token in ${SECRET}\n    at Secret Tab (x:1:1)`);
    rewritten.message = 'Failed to decode param';
    expect(JSON.stringify(errorFields(rewritten))).not.toMatch(/VLOOKUP|Secret Tab/);
  });
});

describe('a check that crashes', () => {
  let services: TestServices | undefined;
  const engine = engineFor('xlsx');
  const builtIn = engine.checks;

  afterEach(() => {
    engine.checks = builtIn;
    services?.close();
  });

  it('is recorded as failed in the server’s words, and logged by class with the request', async () => {
    services = openTestServices();
    const { wf } = services;
    addPeople(services, [
      ['ana', 'Ana', 'Analyst'],
      ['vp', 'Vera', 'VP'],
    ]);
    const ws = wf.createWorkspace('Deals', '', { members: { ana: 'owner', vp: 'owner' } });
    const bytes = readFileSync('examples/Harbor Way Model - as sent.xlsx');
    const file = await wf.addFile(ws.id, 'Model.xlsx', bytes, 'ana');
    const draft = wf.startDraft(file.id, 'Edit', 'ana');
    const edited = await applyEdits(bytes, [
      { kind: 'set', sheet: 'Assumptions', addr: 'B4', input: '1' },
    ]);
    await wf.addDraftVersion(draft.id, edited, 'One cell', 'ana', 'upload', 'Model.xlsx');
    engine.checks = [
      {
        key: 'crashes',
        name: 'Crashes',
        description: 'Throws what a library might throw',
        kinds: ['xlsx'],
        run: () => {
          throw quotingError();
        },
      },
    ];
    const cr = await wf.openChangeRequest(draft.id, 'Edit', '', ['vp'], 'ana');
    const [run] = wf.latestChecks(cr.id, wf.draft(draft.id).headVersionId);
    expect(run).toMatchObject({ status: 'failed', summary: 'The check could not finish.' });
    const line = services.lines.find((l) => l.message === 'A check crashed');
    expect(line).toMatchObject({
      level: 'error',
      crId: cr.id,
      check: 'crashes',
      errorType: 'TypeError',
    });
    expect(JSON.stringify(services.lines)).not.toMatch(/VLOOKUP|SecretDeal|Secret Tab/);
  });
});
