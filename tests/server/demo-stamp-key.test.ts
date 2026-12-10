/**
 * The demo's stamp key is public (its sample files are committed), so a copy
 * stamped with it proves nothing. Only a database marked as the demo's ever
 * has it; a real instance makes its own at random, and never verifies a stamp
 * made with the demo's key.
 */
import { readFileSync } from 'node:fs';
import { afterEach, describe, expect, it } from 'vitest';
import { readStamp, stampPackage } from '../../src/engine/stamp';
import { DEMO_STAMP_KEY } from '../../src/server/demo/data';
import { addPeople, openTestServices, type TestServices } from './harness';

let services: TestServices | undefined;
afterEach(() => services?.close());

const MODEL = readFileSync('examples/Harbor Way Model - as sent.xlsx');

describe('the demo’s stamp key', () => {
  it('is never preset on a real instance', () => {
    services = openTestServices();
    expect(() => services?.db.instanceKeys.preset('stamp-hmac', DEMO_STAMP_KEY)).toThrow(
      'Only the demo’s database has a preset key.',
    );
    expect(services.db.instanceKeys.get('stamp-hmac')).not.toBe(DEMO_STAMP_KEY);
  });

  it('is the demo’s, so the committed sample files verify there', async () => {
    services = openTestServices({ demo: true });
    expect(services.db.instanceKeys.get('stamp-hmac')).toBe(DEMO_STAMP_KEY);
    const reading = await readStamp(MODEL, { secret: DEMO_STAMP_KEY });
    expect(reading?.verified).toBe(true);
  });

  it('makes a forged stamp that a real instance reads as unverified', async () => {
    services = openTestServices();
    addPeople(services, [['ana', 'Ana', 'Analyst']]);
    const { wf } = services;
    const workspace = wf.createWorkspace('Deals', '', { members: { ana: 'owner' } });
    const file = await wf.addFile(workspace.id, 'Model.xlsx', MODEL, 'ana');
    const version = wf.version(wf.file(file.id).mainVersionId);
    const forged = await stampPackage(
      MODEL,
      {
        versionId: version.id,
        fileId: file.id,
        fileName: 'Model.xlsx',
        label: 'Main version 1',
        sha256: version.blob,
        downloadedAt: '2026-12-01T09:00:00.000Z',
      },
      { secret: DEMO_STAMP_KEY },
    );
    const placed = await wf.placeCopy(file.id, forged, 'Model.xlsx', 'ana');
    expect(placed).toMatchObject({ how: 'stamp', stamp: { verified: false } });
  });
});
