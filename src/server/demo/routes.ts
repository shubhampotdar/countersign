/**
 * Routes of the demo (D9), mounted only when COUNTERSIGN_DEMO is true:
 * becoming one of the sample people, the sample files a visitor can download,
 * edit and upload again (the committed examples/ folder), and a draft's latest
 * version edited as if in Office, so the download, edit and upload story can
 * be shown without Office installed.
 */
import { readdir, readFile } from 'node:fs/promises';
import path from 'node:path';
import * as api from '../../shared/api/demo';
import { me } from '../auth/accounts';
import type { IdentityCore } from '../auth/core';
import { FileReply, type Route, route } from '../api/route';
import { HttpError } from '../errors';
import { extensionFor, kindFromName, mimeOf } from '../file-kinds';
import { addressKey } from '../auth/rate-limit';
import { stem } from '../text';
import type { Workflow } from '../workflow';
import { draftAt, inWorkspace, PUBLIC, SIGNED_IN } from '../api/access';

async function demoFiles(dir: string): Promise<string[]> {
  try {
    const names = (await readdir(dir)).filter((name) => kindFromName(name) !== null);
    names.sort();
    return names;
  } catch {
    // no examples folder: no sample files
    return [];
  }
}

/** `examplesDir` holds the sample files. */
export function demoRoutes(wf: Workflow, identity: IdentityCore, examplesDir: string): Route[] {
  const { db } = identity;
  return [
    route(api.demoSignIn, PUBLIC, (ctx) => {
      identity.limits.demoSignIn.take(addressKey(ctx.client.address));
      // only the people the demo's seed made, never anyone just because they have no password
      const user =
        ctx.body.userId === undefined ? db.users.firstSample() : db.users.sample(ctx.body.userId);
      if (!user) throw new HttpError('not_found', 'There is no sample person with this id.');
      ctx.signIn(user.id);
      return me(identity, user.id);
    }),

    route(api.listDemoFiles, SIGNED_IN, () => demoFiles(examplesDir)),

    route(api.downloadDemoFile, SIGNED_IN, async ({ params }) => {
      // only names from the listing, so the path cannot leave the folder
      if (!(await demoFiles(examplesDir)).includes(params.name))
        throw new HttpError('not_found', 'No such sample file.');
      // listed, so of a kind kept
      const kind = kindFromName(params.name) ?? 'xlsx';
      const bytes = await readFile(path.join(examplesDir, params.name));
      return new FileReply(bytes, params.name, mimeOf(params.name, kind));
    }),

    route(api.sampleEdit, inWorkspace('read', draftAt()), async ({ params, query, actor }) => {
      const draft = wf.draft(params.id);
      const file = wf.file(draft.fileId);
      const downloaded = await wf.stampedDownload(draft.headVersionId, actor());
      const edited = await wf.engine.run('sampleEdit', {
        kind: file.kind,
        bytes: downloaded,
        mistake: query.mistake === '1',
      });
      return new FileReply(
        Buffer.from(edited.buffer, edited.byteOffset, edited.byteLength),
        `${stem(file.name)} - edited.${extensionFor(file.name, file.kind)}`,
        mimeOf(file.name, file.kind),
      );
    }),
  ];
}
