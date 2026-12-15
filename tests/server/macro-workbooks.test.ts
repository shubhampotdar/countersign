/**
 * A macro workbook (.xlsm) is a workbook (src/engine/common/file-kinds.ts):
 * the server takes it as one wherever it decides a kind from a name, and
 * gives it back under its own extension and media type, so Excel opens it
 * (Excel refuses a macro workbook named .xlsx).
 */
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { FILE_KINDS } from '../../src/engine/common/file-kinds';
import { stem } from '../../src/server/text';
import { checkName } from '../../src/server/workflow/files';
import { makeXlsx } from '../helpers';
import {
  addPeople,
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
} from './harness';

/** A real macro workbook: a VBA project, and the workbook content type that makes Excel load it. */
const MACRO_BOOK = readFileSync(path.resolve('tests/fixtures/real/xlsx/SimpleMacro.xlsm'));

const MACRO_TYPE = FILE_KINDS.xlsx.mime.xlsm;
const BOOK_TYPE = FILE_KINDS.xlsx.mime.xlsx;

let s: TestServices | undefined;
let server: TestServer | undefined;
afterEach(async () => {
  await server?.close();
  await s?.close();
  server = undefined;
  s = undefined;
});

/** A download's file name and media type. */
function fileOf(reply: { status: number; headers: Headers }) {
  expect(reply.status).toBe(200);
  const disposition = reply.headers.get('content-disposition') ?? '';
  const name = decodeURIComponent(/filename\*=UTF-8''([^;]+)/.exec(disposition)?.[1] ?? '');
  return { name, type: reply.headers.get('content-type')?.split(';')[0] };
}

describe('a macro workbook', () => {
  it('downloads under its own extension and media type, as a plain workbook does under its own', async () => {
    s = openTestServices({ demo: true });
    server = await startTestServer(s);
    addPeople(s, [['ana', 'Ana', 'Analyst']]);
    const ws = s.wf.createWorkspace('M', '', { members: { ana: 'owner' } }).id;
    const ana = await new ApiClient(server).demoSignIn('ana');
    for (const [name, type, bytes] of [
      ['Model.xlsm', MACRO_TYPE, MACRO_BOOK],
      ['Plain.xlsx', BOOK_TYPE, await makeXlsx({ S: [['Plain']] })],
    ] as const) {
      const file = await s.wf.addFile(ws, name, bytes, 'ana');
      expect(file.kind).toBe('xlsx');
      const version = s.wf.file(file.id).mainVersionId;
      const got = fileOf(await ana.call('GET', `/versions/${version}/download`));
      expect(got.type, name).toBe(type);
      // the stem without its extension: "Model (v1).xlsm", never "Model.xlsm (v1).xlsm"
      expect(got.name, name).toBe(
        `${path.basename(name, path.extname(name))} (v1)${path.extname(name)}`,
      );
    }
  });

  it('is taken as a workbook, and a refusal names both workbook extensions', () => {
    expect(() => checkName('xlsx', 'Model.xlsm')).not.toThrow();
    expect(() => checkName('xlsx', 'Memo.docx')).toThrow('This file is a workbook (.xlsx, .xlsm)');
    expect(() => checkName('docx', 'Model.xlsm')).toThrow('This file is a document (.docx)');
  });

  it('is a sample file in the demo, listed and downloaded as a workbook', async () => {
    s = openTestServices({ demo: true });
    const examples = path.join(s.root, 'examples');
    mkdirSync(examples);
    writeFileSync(path.join(examples, 'Macros.xlsm'), await makeXlsx({ S: [[1]] }));
    writeFileSync(path.join(examples, 'Plain.xlsx'), await makeXlsx({ S: [[1]] }));
    addPeople(s, [['ana', 'Ana', 'Analyst']]);
    server = await startTestServer(s, { examplesDir: examples });
    const visitor = await new ApiClient(server).demoSignIn('ana');
    expect((await visitor.call('GET', '/demo-files')).json).toEqual(['Macros.xlsm', 'Plain.xlsx']);
    expect(fileOf(await visitor.call('GET', '/demo-files/Macros.xlsm')).type).toBe(MACRO_TYPE);
  });
});

describe('a file name’s stem', () => {
  it('drops the extension of every kind kept, and nothing else', () => {
    expect(stem('Model.xlsm')).toBe('Model');
    expect(stem('Model.XLSX')).toBe('Model');
    expect(stem('Memo.docx')).toBe('Memo');
    expect(stem('notes.v2.txt')).toBe('notes.v2.txt');
    expect(stem('Q3.final')).toBe('Q3.final');
  });
});

/** A multipart body with one file. */
function upload(bytes: Uint8Array, name: string, fields: Record<string, string> = {}): FormData {
  const data = new FormData();
  data.append('file', new Blob([new Uint8Array(bytes)]), name);
  for (const [field, value] of Object.entries(fields)) data.append(field, value);
  return data;
}

/** A workspace with a macro workbook and a plain one, and Ana, its owner, signed in. */
async function workspace() {
  const services = openTestServices({ demo: true });
  s = services;
  server = await startTestServer(services);
  addPeople(services, [['ana', 'Ana', 'Analyst']]);
  const ws = services.wf.createWorkspace('M', '', { members: { ana: 'owner' } }).id;
  const ana = await new ApiClient(server).demoSignIn('ana');
  const plain = await makeXlsx({ Sheet1: [['plain']] });
  const macro = await services.wf.addFile(ws, 'Model.xlsm', MACRO_BOOK, 'ana');
  const book = await services.wf.addFile(ws, 'Plain.xlsx', plain, 'ana');
  return { services, ws, ana, plain, macro, book };
}

/** Refused as the other kind of workbook, naming both, with nothing left in the staging folder. */
function refused(
  services: TestServices,
  reply: { status: number; json?: unknown },
  file: 'xlsx' | 'xlsm',
  uploaded: 'xlsx' | 'xlsm',
) {
  expect(reply.status).toBe(422);
  const body = reply.json as { code: string; error: string; extensions?: unknown };
  expect(body.code).toBe('file_kind_mismatch');
  expect(body.extensions).toEqual({ file, upload: uploaded });
  expect(body.error).toContain(`.${file}`);
  expect(body.error).toContain(`.${uploaded}`);
  const dir = path.join(services.root, 'blobs', 'staging');
  expect(existsSync(dir) ? readdirSync(dir) : []).toEqual([]);
}

describe('an upload of the other workbook kind', () => {
  // Excel opens neither a macro workbook named .xlsx nor a plain one named .xlsm, so a file's
  // content keeps to its extension: an upload of the other kind is refused, and nothing is stored

  it('is refused as a new version of a draft, either way round', async () => {
    const { services, ana, plain, macro, book } = await workspace();
    for (const [file, bytes, name, fileExt, uploadExt] of [
      [macro, plain, 'Plain.xlsx', 'xlsm', 'xlsx'],
      // named as the file is, but with no macros in it
      [macro, plain, 'Renamed.xlsm', 'xlsm', 'xlsx'],
      [book, MACRO_BOOK, 'SimpleMacro.xlsm', 'xlsx', 'xlsm'],
    ] as const) {
      const draft = services.wf.startDraft(file.id, `onto ${file.name}`, 'ana');
      const reply = await ana.call('POST', `/drafts/${draft.id}/versions`, {
        form: upload(bytes, name, {
          message: 'other kind',
          headVersionId: String(draft.headVersionId),
        }),
      });
      refused(services, reply, fileExt, uploadExt);
      expect(services.wf.draft(draft.id).headVersionId, name).toBe(draft.headVersionId);
    }
  });

  it('is taken when its content is the file’s kind, whatever its own name', async () => {
    const { services, ana, macro } = await workspace();
    const draft = services.wf.startDraft(macro.id, 'same kind', 'ana');
    // the same macro workbook under another name is the file's kind
    const reply = await ana.call('POST', `/drafts/${draft.id}/versions`, {
      form: upload(MACRO_BOOK, 'Copy of Model.xlsx', {
        message: 'same kind',
        headVersionId: String(draft.headVersionId),
      }),
    });
    // identical bytes to the head: refused as unchanged, never as the other kind
    expect(reply.status).toBe(409);
    expect((reply.json as { reason: string }).reason).toBe('unchanged');
  });

  it('is refused as a returned copy, either way round', async () => {
    const { services, ana, plain, macro, book } = await workspace();
    refused(
      services,
      await ana.call('POST', `/files/${macro.id}/place`, { form: upload(plain, 'Model.xlsx') }),
      'xlsm',
      'xlsx',
    );
    refused(
      services,
      await ana.call('POST', `/files/${book.id}/place`, { form: upload(MACRO_BOOK, 'Plain.xlsm') }),
      'xlsx',
      'xlsm',
    );
  });

  it('is refused as a new file whose name says the other kind', async () => {
    const { services, ws, ana, plain } = await workspace();
    refused(
      services,
      await ana.call('POST', `/workspaces/${ws}/files`, {
        form: upload(MACRO_BOOK, 'Hidden.xlsx'),
      }),
      'xlsx',
      'xlsm',
    );
    refused(
      services,
      await ana.call('POST', `/workspaces/${ws}/files`, { form: upload(plain, 'Empty.xlsm') }),
      'xlsm',
      'xlsx',
    );
    const names = services.db.files.inWorkspace(ws).map((file) => file.name);
    expect(names.toSorted()).toEqual(['Model.xlsm', 'Plain.xlsx']);
  });
});
