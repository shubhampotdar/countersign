/**
 * The steps of the workflow done through the API, for setting up what a flow then checks on
 * screen: adding a file, a draft and its versions, a change request, an approval, a merge. Each
 * takes a `Caller`: a person on the demo server, or a signed-in browser's session on a real one.
 */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { api, SESSION_COOKIE } from './api';
import type { Ui } from './ui';

export type Caller = (apiPath: string, init?: RequestInit) => Promise<Response>;

/** Sample person `user` on the demo server. */
export const asPerson =
  (user: string): Caller =>
  async (apiPath, init) =>
    api(apiPath, user, init);

/** The person signed in on `ui`'s page, on its server; any status other than 2xx fails the run. */
export async function asSignedIn(ui: Ui): Promise<Caller> {
  const cookie = (await ui.page.browserContext().cookies()).find((c) => c.name === SESSION_COOKIE);
  if (!cookie) throw new Error('the page is not signed in');
  return async (apiPath, init = {}) => {
    const response = await fetch(`${ui.base}/api${apiPath}`, {
      ...init,
      headers: { cookie: `${cookie.name}=${cookie.value}`, ...init.headers },
    });
    if (!response.ok) throw new Error(`${apiPath}: ${response.status} ${await response.text()}`);
    return response;
  };
}

async function sendJson<T>(
  call: Caller,
  apiPath: string,
  body: unknown,
  method = 'POST',
): Promise<T> {
  const response = await call(apiPath, {
    method,
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });
  return (await response.json()) as T;
}

async function getJson<T>(call: Caller, apiPath: string): Promise<T> {
  return (await (await call(apiPath)).json()) as T;
}

function fileForm(file: string, fields: Record<string, string>): FormData {
  const form = new FormData();
  form.append('file', new Blob([readFileSync(file)]), path.basename(file));
  for (const [name, value] of Object.entries(fields)) form.append(name, value);
  return form;
}

export async function addFile(
  call: Caller,
  workspaceId: number,
  file: string,
): Promise<{ id: number; notices: string[] }> {
  const response = await call(`/workspaces/${workspaceId}/files`, {
    method: 'POST',
    body: fileForm(file, {}),
  });
  return (await response.json()) as { id: number; notices: string[] };
}

export async function startDraft(call: Caller, fileId: number, name: string): Promise<number> {
  return (await sendJson<{ id: number }>(call, `/files/${fileId}/drafts`, { name })).id;
}

async function headOf(call: Caller, draftId: number): Promise<number> {
  return (await getJson<{ head: { id: number } }>(call, `/drafts/${draftId}`)).head.id;
}

/** A new version of the draft from `file`. */
export async function upload(call: Caller, draftId: number, file: string): Promise<void> {
  const headVersionId = String(await headOf(call, draftId));
  await call(`/drafts/${draftId}/versions`, {
    method: 'POST',
    body: fileForm(file, { message: path.basename(file), headVersionId }),
  });
}

/** A new version of a workbook draft, with `cell` on sheet `sheet` set to `input` in the app. */
export async function editCell(
  call: Caller,
  draftId: number,
  sheet: string,
  addr: string,
  input: string,
): Promise<void> {
  const headVersionId = await headOf(call, draftId);
  await sendJson(call, `/drafts/${draftId}/edits`, {
    edits: [{ kind: 'set', sheet, addr, input }],
    message: `${addr} set to ${input}`,
    headVersionId,
  });
}

/** A new version of a workbook draft with a row inserted above `row` on sheet `sheet`, in the app. */
export async function insertRowAbove(
  call: Caller,
  draftId: number,
  sheet: string,
  row: number,
): Promise<void> {
  const headVersionId = await headOf(call, draftId);
  await sendJson(call, `/drafts/${draftId}/edits`, {
    edits: [{ kind: 'insertRow', sheet, row }],
    message: `A row inserted above row ${row}`,
    headVersionId,
  });
}

export async function openRequest(
  call: Caller,
  draftId: number,
  title: string,
  reviewers: string[],
): Promise<number> {
  const opened = await sendJson<{ id: number }>(call, `/drafts/${draftId}/change-request`, {
    title,
    reviewers,
  });
  return opened.id;
}

/** Approves the change request's latest version. */
export async function approve(call: Caller, crId: number): Promise<void> {
  const cr = await getJson<{ head: { id: number } }>(call, `/change-requests/${crId}`);
  await sendJson(call, `/change-requests/${crId}/reviews`, {
    state: 'approved',
    versionId: cr.head.id,
  });
}

/** Merges with nothing to decide, naming the versions of Main and the draft as they are now. */
export async function mergeNow(call: Caller, crId: number): Promise<void> {
  const cr = await getJson<{ head: { id: number }; main: { id: number } }>(
    call,
    `/change-requests/${crId}`,
  );
  await sendJson(call, `/change-requests/${crId}/merge`, {
    resolutions: {},
    mainVersionId: cr.main.id,
    draftVersionId: cr.head.id,
  });
}

/** A draft from `fileId`'s Main with `file` as its version, opened, approved and merged. */
export async function changeMain(
  author: Caller,
  approver: Caller,
  fileId: number,
  file: string,
  title: string,
): Promise<void> {
  const draftId = await startDraft(author, fileId, title);
  await upload(author, draftId, file);
  const crId = await openRequest(author, draftId, title, []);
  await approve(approver, crId);
  await mergeNow(author, crId);
}

export { getJson, sendJson };
