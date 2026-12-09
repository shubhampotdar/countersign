/**
 * Endpoints of the demo (COUNTERSIGN_DEMO): becoming one of the sample
 * people, the sample files a visitor can download, edit and upload again, and
 * a draft's latest version edited as if in Office. Outside demo mode these
 * routes do not exist.
 *
 * In the demo, a request without a session acts as the first sample person,
 * so a visitor sees the app without doing anything. `demoSignIn` makes the
 * browser (or script) one of the others, with an ordinary session cookie.
 */
import { z } from 'zod';
import { IdParam, QueryFlag, UserId } from './common';
import { endpoint } from './endpoint';
import { Me } from './identity';

export const DemoSignInBody = z.strictObject({
  /** one of the sample people (`users` in the bootstrap); omitted: the first */
  userId: UserId.optional(),
});
export type DemoSignInBody = z.infer<typeof DemoSignInBody>;

/** No password: this is the demo's "act as" menu, and how scripts become a sample person. */
export const demoSignIn = endpoint({
  method: 'POST',
  path: '/demo/sign-in',
  summary: 'Sign in as one of the sample people',
  access: 'public',
  body: DemoSignInBody,
  response: Me,
});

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
  query: z.object({ mistake: QueryFlag }),
  response: 'file',
});
