/**
 * Calls to the app's HTTP API, made as a given person, and the parts of each
 * response the end-to-end checks read. The types describe only those parts.
 *
 * The suite's server runs the demo, where becoming a sample person needs no
 * password: `POST /api/demo/sign-in` sets a session cookie, which is kept per
 * person and sent with each of that person's requests.
 */
import { createHash } from 'node:crypto';
import JSZip from 'jszip';
import type { MergeConflict } from '../../src/engine';
import { ACTING_AS_HEADER } from '../../src/shared/api/common';
import { BASE } from './harness';

export interface OutputRow {
  label: string;
  before: { text: string };
  after: { text: string };
  deltaText: string;
  drivers: Array<{ label: string; kind: string; count: number }>;
}

export interface ChangeRequestJson {
  /** the version of Main the draft started from */
  base: { id: number };
  head: { id: number };
  /** the version of Main the page compares against, which a merge names */
  main: { id: number };
  impact?: { rows?: OutputRow[] };
  rule?: {
    triggered?: Array<{ label: string; deltaText: string }>;
    bps: number;
    approverName: string;
  };
  interactions?: { sharedOutputs?: string[] };
  mergeRecord: {
    selfCheck: { ok: boolean; confirmed: { fromDraft: number; fromMain: number } };
  };
}

export interface MergePreviewJson {
  conflicts: MergeConflict[];
  impact?: { mode: string; rows: OutputRow[] };
  blockers: string[];
}

export interface FileJson {
  main: { id: number };
  versions: Array<{
    id: number;
    number: number;
    cr?: { id: number; number: number } | null;
    writeMode: string;
    tag: string | null;
    locked: boolean;
  }>;
}

export interface DraftJson {
  base: { number: number };
  head: { id: number };
  mainMoved: boolean;
  mainVersion: { number: number };
  versions: Array<{ writeMode: string }>;
}

export interface EvidenceJson {
  fileHashes: { mergedMain: { sha256: string }; finalDraftVersion: { sha256: string } };
  reviews: Array<{ reviewer: { id: string }; sha256: string; matchesFinalDraft: boolean }>;
  conflicts: Array<{ kind: string; decision: string; decidedBy: { id: string } }>;
  merge: { selfCheck: { ok: boolean } };
  checks: unknown[];
  keyOutputImpact?: { outputs?: unknown[] };
  whatChanged: { cells: Array<{ cell: string; after: { value: string } }> };
}

export interface PlacedCopyJson {
  how: 'stamp' | 'guess';
  stamp: { verified: boolean } | null;
}

export interface SinceJson {
  crs: unknown[];
  impact: { rows: unknown[] };
  diff: { summary: string };
}

export interface WorkspaceJson {
  requests: Array<{ id: number; title: string }>;
  files: Array<{ id: number; kind: string; name: string }>;
}

interface BootstrapJson {
  workspaces: Array<{ id: number; name: string }>;
}

/** A change request's diff: for a workbook the diff alone, its versions drawn a window at a time. */
export interface DiffJson {
  kind: string;
  diff: { sheets: Array<{ changes: unknown[] }> };
  /** a document's only: a workbook's are not sent */
  before?: unknown;
  after?: unknown;
}

/** A version read whole (`/versions/:id/view`), as far as a count of its formulas needs it. */
export interface VersionModelJson {
  model: { sheets: Array<{ cells: Record<string, { formula?: string }> }> };
}

/** The session cookie's name over plain HTTP (over HTTPS it takes the `__Host-` prefix). */
export const SESSION_COOKIE = 'countersign_session';

/** `name=value` of the session cookie a response sets, or null when it sets none. */
export function sessionFrom(response: Response): string | null {
  const set = response.headers.getSetCookie().map((cookie) => cookie.split(';')[0]);
  return set.find((pair) => pair.startsWith(`${SESSION_COOKIE}=`)) ?? null;
}

const sessions = new Map<string, string>();

/**
 * A new session of sample person `user` (`name=value`). The browser gets one of its own: switching
 * person from its top bar changes who its session is, which must not change who the API calls
 * made "as Marcus" are.
 */
export async function signIn(user: string): Promise<string> {
  const response = await fetch(`${BASE}/api/demo/sign-in`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ userId: user }),
  });
  const session = response.ok ? sessionFrom(response) : null;
  if (!session)
    throw new Error(`demo sign-in as ${user}: ${response.status} ${await response.text()}`);
  return session;
}

/** The session of sample person `user`, signed in once and then kept, for API calls. */
export async function sessionOf(user: string): Promise<string> {
  const kept = sessions.get(user) ?? (await signIn(user));
  sessions.set(user, kept);
  return kept;
}

/** A request to the API as `user`, whatever its answer. */
export async function attempt(
  apiPath: string,
  user = 'elena',
  init: RequestInit = {},
): Promise<Response> {
  return fetch(`${BASE}/api${apiPath}`, {
    ...init,
    // the person the call acts as, as a tab says it: downloads and exports need it
    headers: { cookie: await sessionOf(user), [ACTING_AS_HEADER]: user, ...init.headers },
  });
}

/** A request to the API as `user`; any status other than 2xx fails the run. */
export async function api(
  apiPath: string,
  user = 'elena',
  init: RequestInit = {},
): Promise<Response> {
  const response = await attempt(apiPath, user, init);
  if (!response.ok) throw new Error(`${apiPath}: ${response.status} ${await response.text()}`);
  return response;
}

/** A response body, typed as the caller expects it. */
export async function json<T>(apiPath: string, user = 'elena'): Promise<T> {
  const response = await api(apiPath, user);
  return (await response.json()) as T;
}

export async function post<T>(apiPath: string, body: unknown, user = 'elena'): Promise<T> {
  const response = await api(apiPath, user, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });
  return (await response.json()) as T;
}

/** The stored bytes of a version, without a download stamp. */
export async function rawVersion(versionId: number): Promise<Buffer> {
  const response = await api(`/versions/${versionId}/download?raw=1`);
  return Buffer.from(await response.arrayBuffer());
}

export async function hasChart(workbook: Buffer): Promise<boolean> {
  const zip = await JSZip.loadAsync(workbook);
  return Object.keys(zip.files).includes('xl/charts/chart1.xml');
}

export function sha256(bytes: Buffer): string {
  return createHash('sha256').update(bytes).digest('hex');
}

/** The workspace called `name`, with its files and change requests. */
export async function workspaceNamed(name: string): Promise<WorkspaceJson & { id: number }> {
  const bootstrap = await json<BootstrapJson>('/bootstrap');
  const workspace = bootstrap.workspaces.find((candidate) => candidate.name === name);
  if (!workspace) throw new Error(`No workspace “${name}”`);
  return { id: workspace.id, ...(await json<WorkspaceJson>(`/workspaces/${workspace.id}`)) };
}

/** The first of `requests` whose title starts with `start`. */
export function requestTitled<R extends { title: string }>(requests: R[], start: string): R {
  const request = requests.find((candidate) => candidate.title.startsWith(start));
  if (!request) throw new Error(`No change request “${start}”`);
  return request;
}
