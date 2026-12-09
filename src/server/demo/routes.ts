/**
 * Routes of the demo: the sample files a visitor can download, edit and
 * upload again (the committed examples/ folder), and a draft's latest version
 * edited as if in Office, so the download, edit and upload story can be
 * shown without Office installed.
 */
import { readdir, readFile } from 'node:fs/promises';
import path from 'node:path';
import { engineFor } from '../../engine';
import * as api from '../../shared/api/demo';
import { FileReply, type Route, route } from '../api/route';
import { HttpError, messageOf } from '../errors';
import { stem } from '../text';
import type { Workflow } from '../workflow';
import { sampleEditDocx, sampleEditXlsx } from './sample-edits';

const DEMO_FILE = /\.(xlsx|docx)$/;

async function demoFiles(dir: string): Promise<string[]> {
  try {
    const names = (await readdir(dir)).filter((name) => DEMO_FILE.test(name));
    names.sort();
    return names;
  } catch {
    // no examples folder: no sample files
    return [];
  }
}

/** `examplesDir` holds the sample files. */
export function demoRoutes(wf: Workflow, examplesDir: string): Route[] {
  return [
    route(api.listDemoFiles, () => demoFiles(examplesDir)),

    route(api.downloadDemoFile, async ({ params }) => {
      // only names from the listing, so the path cannot leave the folder
      if (!(await demoFiles(examplesDir)).includes(params.name))
        throw new HttpError('not_found', 'No such sample file.');
      const kind = params.name.endsWith('.xlsx') ? 'xlsx' : 'docx';
      const bytes = await readFile(path.join(examplesDir, params.name));
      return new FileReply(bytes, params.name, engineFor(kind).mime);
    }),

    route(api.sampleEdit, async ({ params, query, actor }) => {
      const draft = wf.draft(params.id);
      const file = wf.file(draft.file_id);
      const downloaded = await wf.stampedDownload(draft.head_version_id, actor());
      let edited: Buffer;
      try {
        edited =
          file.kind === 'xlsx'
            ? await sampleEditXlsx(downloaded, { mistake: query.mistake === '1' })
            : await sampleEditDocx(downloaded);
      } catch (e) {
        // the sample edit only knows the layout of the sample files
        throw new HttpError('invalid_request', messageOf(e));
      }
      return new FileReply(
        edited,
        `${stem(file.name)} - edited.${file.kind}`,
        engineFor(file.kind).mime,
      );
    }),
  ];
}
