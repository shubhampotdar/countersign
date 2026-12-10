/**
 * A tab acts only as the person it shows. Every changing request says who that is (the server
 * refuses it if someone else is signed in now), and every answer is checked against it: an
 * answer for someone else means another tab signed out and in, so this tab sends nothing more.
 * Every write of the contract is in the table, so a new one cannot be sent without the header.
 */
import { afterEach, describe, expect, it, vi } from 'vitest';
import { ACTING_AS_HEADER, USER_HEADER } from '../../src/shared/api/common';
import type { EndpointSpec } from '../../src/shared/api/endpoint';
import {
  askOutcome,
  newTab,
  onAnotherPerson,
  request,
  showPerson,
  type AnotherPerson,
} from '../../src/web/api/client';

const modules = import.meta.glob<Record<string, unknown>>('../../src/shared/api/*.ts', {
  eager: true,
});
const isEndpoint = (value: unknown): value is EndpointSpec =>
  typeof value === 'object' &&
  value !== null &&
  'method' in value &&
  'path' in value &&
  typeof (value as { path: unknown }).path === 'string';
const ENDPOINTS = Object.values(modules)
  .flatMap((module) => Object.entries(module))
  .filter((entry): entry is [string, EndpointSpec] => isEndpoint(entry[1]))
  .map(([name, spec]) => ({
    name,
    method: spec.method,
    path: spec.path.replace(/:[a-zA-Z]+/g, '5'),
  }));
const WRITES = ENDPOINTS.filter((e) => e.method !== 'GET');
const READS = ENDPOINTS.filter((e) => e.method === 'GET');

const PRIYA = { id: 'priya', name: 'Priya Shah' };

/** Answers every request as `for`, and keeps the headers each was sent with. */
function serve(forId: string | null): Record<string, string>[] {
  const sent: Record<string, string>[] = [];
  vi.stubGlobal(
    'fetch',
    vi.fn((_input: string, init?: RequestInit) => {
      sent.push(Object.fromEntries(new Headers(init?.headers).entries()));
      const headers = forId ? { [USER_HEADER]: forId } : undefined;
      return Promise.resolve(Response.json({ ok: true }, { headers }));
    }),
  );
  return sent;
}

afterEach(() => {
  vi.unstubAllGlobals();
  newTab();
});

it('finds the writes of the contract', () => {
  expect(WRITES.length).toBeGreaterThan(30);
});

describe.each(WRITES)('$name ($method $path)', ({ method, path }) => {
  it('says which person the tab acts as', async () => {
    newTab();
    showPerson(PRIYA);
    const sent = serve(PRIYA.id);
    await request(path, { method, body: {} });
    expect(sent[0][ACTING_AS_HEADER.toLowerCase()]).toBe(PRIYA.id);
  });
});

it('sends no person with a read, or before the tab shows anyone', async () => {
  newTab();
  showPerson(PRIYA);
  const sent = serve(PRIYA.id);
  await request(READS[0].path);
  newTab();
  await request(WRITES[0].path, { method: WRITES[0].method, body: {} });
  expect(sent.map((h) => h[ACTING_AS_HEADER.toLowerCase()])).toEqual([undefined, undefined]);
});

describe('an answer for someone else', () => {
  it('stops the tab: said once, and nothing more is sent', async () => {
    newTab();
    showPerson(PRIYA);
    const found: AnotherPerson[] = [];
    const stop = onAnotherPerson((f) => found.push(f));
    const sent = serve('sarah');
    await expect(request(READS[0].path)).rejects.toMatchObject({ reason: 'another-person' });
    await expect(
      request(WRITES[0].path, { method: WRITES[0].method, body: {} }),
    ).rejects.toMatchObject({ reason: 'another-person' });
    expect(sent).toHaveLength(1);
    expect(found).toEqual([{ was: PRIYA, nowId: 'sarah' }]);
    stop();
  });

  it('stops the tab on the server’s refusal of the person it acts as', async () => {
    newTab();
    showPerson(PRIYA);
    const found: AnotherPerson[] = [];
    const stop = onAnotherPerson((f) => found.push(f));
    vi.stubGlobal(
      'fetch',
      vi.fn(() =>
        Promise.resolve(
          Response.json(
            { error: 'Signed in as another.', code: 'signed_in_as_another', requestId: 'r' },
            { status: 409 },
          ),
        ),
      ),
    );
    await expect(
      request(WRITES[0].path, { method: WRITES[0].method, body: {} }),
    ).rejects.toMatchObject({ reason: 'another-person' });
    expect(found).toEqual([{ was: PRIYA, nowId: null }]);
    stop();
  });

  it('is nothing when the answer names nobody, or the tab shows nobody', async () => {
    newTab();
    showPerson(PRIYA);
    serve(null);
    await expect(request(READS[0].path)).resolves.toEqual({ ok: true });
    newTab();
    serve('sarah');
    await expect(request(READS[0].path)).resolves.toEqual({ ok: true });
  });
});

it('says which person when asking what became of a write: another person’s keys are refused, not “none”', async () => {
  newTab();
  showPerson(PRIYA);
  const sent = serve(PRIYA.id);
  await askOutcome('attempt-0001-of-the-test');
  expect(sent[0][ACTING_AS_HEADER.toLowerCase()]).toBe(PRIYA.id);
});
