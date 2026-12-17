/**
 * Calls to the private copy's API as one of the demo's sample people (lib/demo.mjs), for what the
 * recordings set up off camera: drafts, edits, approvals and merges. Never filmed.
 */
import { BASE } from './config.mjs';
import { cookieFor } from './demo.mjs';

const MERGE_TRIES = 20; // checks run after a version is saved; a merge waits for them
const MERGE_RETRY_MS = 1500;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

export async function call(p, user, init = {}) {
  const r = await fetch(`${BASE}/api${p}`, {
    ...init,
    headers: { cookie: await cookieFor(user), ...(init.headers ?? {}) },
  });
  if (!r.ok) throw new Error(`${init.method ?? 'GET'} ${p}: ${r.status} ${await r.text()}`);
  return r.json();
}
export const get = (p, user = 'marcus') => call(p, user);
export const post = (p, body, user = 'marcus') =>
  call(p, user, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });

/** Approve a change request's newest version as each of `users`, as its reviewers would. */
export async function approve(crId, users) {
  for (const user of users) {
    const cr = await get(`/change-requests/${crId}`, user);
    await post(
      `/change-requests/${crId}/reviews`,
      { state: 'approved', body: '', versionId: cr.head.id },
      user,
    );
  }
}

/**
 * Merge with nothing to decide, naming Main and the draft as the merge preview found them. A merge
 * refused only because checks are still running is tried again.
 */
export async function mergeNow(crId, user) {
  for (let tries = 1; ; tries++) {
    const preview = await post(`/change-requests/${crId}/merge-preview`, {}, user);
    try {
      return await post(
        `/change-requests/${crId}/merge`,
        {
          resolutions: {},
          mainVersionId: preview.mainVersionId,
          draftVersionId: preview.draftVersionId,
          combineWords: preview.combineWords ?? null,
        },
        user,
      );
    } catch (e) {
      if (tries >= MERGE_TRIES || !/: 409 /.test(e.message)) throw e;
      await sleep(MERGE_RETRY_MS);
    }
  }
}

/** A draft's newest version and its paragraphs, as its document editor shows them. */
export async function draftParagraphs(draftId) {
  const draft = await get(`/drafts/${draftId}`);
  const view = await get(`/versions/${draft.head.id}/view`);
  return { headId: draft.head.id, blocks: (view.model?.blocks ?? view.blocks).map((b) => b.text) };
}

/** A new draft of a file from its Main; its id. */
export async function newDraft(fileId, name) {
  const made = await post(`/files/${fileId}/drafts`, { name });
  return made.draft?.id ?? made.id;
}

/**
 * Save a version of a document draft that replaces words in paragraphs, each found by how it starts:
 * [{ starts, from, to }]. Fails if a paragraph or its words are not there, so a changed seed shows.
 */
export async function replaceWords(draftId, edits, message) {
  // the version edited, so a version saved meanwhile is refused (409), not overwritten
  const { headId, blocks } = await draftParagraphs(draftId);
  const changed = edits.map(({ starts, from, to }) => {
    const index = blocks.findIndex((t) => t.startsWith(starts));
    if (index < 0) throw new Error(`no paragraph starting "${starts}"`);
    if (!blocks[index].includes(from)) throw new Error(`"${from}" not in "${starts}…"`);
    return { index, text: blocks[index].replace(from, to) };
  });
  await post(`/drafts/${draftId}/doc-edits`, { blocks: changed, headVersionId: headId, message });
}

/** Open a change request from a draft; its id. */
export async function openRequest(draftId, title, description, reviewers) {
  const made = await post(`/drafts/${draftId}/change-request`, { title, description, reviewers });
  return made.id ?? made.cr?.id;
}
