/**
 * A macro workbook (.xlsm) is a workbook (src/engine/common/file-kinds.ts):
 * the server takes it as one wherever it decides a kind from a name, and
 * gives it back under its own extension and media type, so Excel opens it
 * (Excel refuses a macro workbook named .xlsx).
 */
import { mkdirSync, writeFileSync } from 'node:fs';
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
    for (const [name, type] of [
      ['Model.xlsm', MACRO_TYPE],
      ['Plain.xlsx', BOOK_TYPE],
    ] as const) {
      const file = await s.wf.addFile(ws, name, await makeXlsx({ S: [[name]] }), 'ana');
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
