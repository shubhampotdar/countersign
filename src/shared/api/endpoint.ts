/**
 * An endpoint of the API as data: its route, who may call it, and the
 * schemas of its request and response. The server mounts its routes from
 * these, the OpenAPI document is generated from them, and the web app takes
 * its request and response types from them.
 */
import type { z } from 'zod';

export type Method = 'GET' | 'POST' | 'PUT' | 'PATCH' | 'DELETE';

/**
 * Who may call an endpoint. `user`: a signed-in person, or an API token whose
 * scope covers the method (`read` for GET, `write` otherwise). `session`: a
 * signed-in person in the browser only; API tokens are refused.
 *
 * D7: an API token works within the workflow (files, drafts, change requests,
 * reviews, merges, checks) as far as its owner's role and its scope allow,
 * and never changes who has access or what the rules are. So members,
 * invitations, tokens, sessions, passwords and the account, workspace
 * settings and review rules, creating a workspace, webhooks and instance
 * administration are `session`. identity.test.ts holds every endpoint to this.
 */
export type Access = 'public' | 'user' | 'session';

export interface EndpointSpec {
  method: Method;
  /** relative to /api, with `:name` for each path parameter */
  path: string;
  /** one line for the OpenAPI document */
  summary: string;
  access: Access;
  params?: z.ZodType;
  query?: z.ZodType;
  /** the JSON body, or the text fields of a multipart upload */
  body?: z.ZodType;
  /** the multipart file fields of an upload */
  files?: readonly string[];
  /** the JSON of a successful call, or 'file' for a download */
  response: z.ZodType | 'file';
  /** it stores a version or merges: an `Idempotency-Key` header makes asking again safe (common.ts) */
  idempotent?: true;
}

/** Declare an endpoint; the literal types of its fields are kept. */
export function endpoint<const S extends EndpointSpec>(spec: S): S {
  return spec;
}

type Out<S> = S extends z.ZodType ? z.output<S> : undefined;
type In<S> = S extends z.ZodType ? z.input<S> : undefined;

/** The path parameters, query and body after validation, as a handler receives them. */
export type Params<E extends EndpointSpec> = Out<E['params']>;
export type Query<E extends EndpointSpec> = Out<E['query']>;
export type Body<E extends EndpointSpec> = Out<E['body']>;

/** What a client sends as the body. */
export type RequestBody<E extends EndpointSpec> = In<E['body']>;

/** What a successful call returns. */
export type ResponseBody<E extends EndpointSpec> = E['response'] extends z.ZodType
  ? z.output<E['response']>
  : Blob;
