/**
 * Endpoints of the demo (COUNTERSIGN_DEMO): the sample files a visitor can
 * download, edit and upload again, and a draft's latest version edited as
 * if in Office. Outside demo mode these routes do not exist.
 */
import { z } from 'zod';
import { IdParam } from './common';
import { endpoint } from './endpoint';

/** File names of the sample workbooks and documents. */
export const listDemoFiles = endpoint({
  method: 'GET',
  path: '/demo-files',
  summary: 'The sample files',
  access: 'user',
  response: z.array(z.string()),
});

export const downloadDemoFile = endpoint({
  method: 'GET',
  path: '/demo-files/:name',
  summary: 'Download a sample file',
  access: 'user',
  params: z.object({ name: z.string().min(1).max(255) }),
  response: 'file',
});

/**
 * The draft's latest version, downloaded (stamped) and changed as a person
 * editing it in Excel or Word might; `?mistake=1` adds a slip that a check
 * catches. Works on the sample files only.
 */
export const sampleEdit = endpoint({
  method: 'GET',
  path: '/drafts/:id/sample-edit',
  summary: "A draft's latest version, edited as if in Office",
  access: 'user',
  params: z.object({ id: IdParam }),
  query: z.object({ mistake: z.string().optional() }),
  response: 'file',
});
