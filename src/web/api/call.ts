/**
 * The typed way to call the server: name an endpoint of the contract (src/shared/api) and give
 * its path parameters, query and body. Method, path, and the types of what is sent and returned
 * all come from the endpoint, so a page cannot ask for a path the server does not have, or send
 * a body it would refuse to compile against.
 */
import type { z } from 'zod';
import type { EndpointSpec, RequestBody, ResponseBody } from '../../shared/api';
import { request, requestBlob, requestFile, type RequestOptions } from './client';

/** A path parameter as a page holds it: an id as a number, or text. */
type ParamValue = string | number;

type ParamsInput<E extends EndpointSpec> =
  E['params'] extends z.ZodObject<infer Shape>
    ? { params: { [K in keyof Shape]: ParamValue } }
    : { params?: never };

type QueryInput<E extends EndpointSpec> = E['query'] extends z.ZodType
  ? { query?: z.input<E['query']> }
  : { query?: never };

/** An upload is a form (its files and text fields); any other body is JSON. */
type BodyInput<E extends EndpointSpec> = E['files'] extends readonly string[]
  ? { form: FormData; body?: never }
  : E['body'] extends z.ZodType
    ? { body: RequestBody<E>; form?: never }
    : { body?: never; form?: never };

export type CallInput<E extends EndpointSpec> = ParamsInput<E> &
  QueryInput<E> &
  BodyInput<E> &
  Pick<RequestOptions, 'signal' | 'timeLimitMs' | 'onStillWorking' | 'onlyAsks'> & {
    /**
     * the key of this attempt, for a page that keeps it (to ask what became of it after a
     * reload); a new one for each call otherwise
     */
    idempotencyKey?: string;
  };

/** The input is optional for an endpoint that needs none. */
type InputArgs<E extends EndpointSpec> =
  Record<string, never> extends CallInput<E> ? [input?: CallInput<E>] : [input: CallInput<E>];

/** The parts of an input `urlOf` reads, whatever the endpoint. */
interface AnyInput {
  params?: Record<string, ParamValue>;
  /** the query schema's input: an object of strings, or nothing */
  query?: unknown;
}

/** The endpoint's path with its parameters filled in, and its query, as `request` takes it. */
export function urlOf<E extends EndpointSpec>(endpoint: E, input: CallInput<E>): string {
  const { params = {}, query }: AnyInput = input;
  const path = endpoint.path.replace(/:([A-Za-z]+)/g, (_, name: string) => {
    const value = params[name];
    if (value === undefined) throw new Error(`${endpoint.path} needs :${name}`);
    return encodeURIComponent(String(value));
  });
  const search = new URLSearchParams();
  const entries = typeof query === 'object' && query !== null ? Object.entries(query) : [];
  for (const [key, value] of entries) {
    if (value !== undefined && value !== null) search.set(key, String(value));
  }
  const text = search.toString();
  return text ? `${path}?${text}` : path;
}

/** Call an endpoint; a download (`response: 'file'`) comes back as a Blob. */
export function call<E extends EndpointSpec>(
  endpoint: E,
  ...[input]: InputArgs<E>
): Promise<ResponseBody<E>> {
  // an endpoint that needs no input takes none
  return callWith(endpoint, input ?? ({} as CallInput<E>));
}

/** `call` for code that holds the input as a value of any endpoint (a list's next page). */
export async function callWith<E extends EndpointSpec>(
  endpoint: E,
  input: CallInput<E>,
): Promise<ResponseBody<E>> {
  const {
    body,
    form,
    signal,
    timeLimitMs,
    onStillWorking,
    idempotencyKey,
    onlyAsks,
  }: RequestOptions = input;
  const url = urlOf(endpoint, input);
  const options: RequestOptions = {
    method: endpoint.method,
    body,
    form,
    signal,
    timeLimitMs,
    // each call is one attempt the person started: asking again within it keeps the key
    idempotencyKey: endpoint.idempotent ? (idempotencyKey ?? crypto.randomUUID()) : undefined,
    onStillWorking,
    onlyAsks,
  };
  if (endpoint.response === 'file') return (await requestBlob(url, options)) as ResponseBody<E>;
  return checkedResponse(endpoint, await request<unknown>(url, options));
}

/**
 * An answer as its endpoint's type. In development and in tests it is first checked against the
 * endpoint's response schema, and an answer outside the contract fails loudly: a field the server
 * renamed or added unread shows at once. The production build trusts the server and skips this.
 */
export function checkedResponse<E extends EndpointSpec>(
  endpoint: E,
  value: unknown,
): ResponseBody<E> {
  if (import.meta.env.DEV && endpoint.response !== 'file') {
    const parsed = endpoint.response.safeParse(value);
    if (!parsed.success) {
      const issues = parsed.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`);
      const text = `${endpoint.method} ${endpoint.path} answered outside the contract (${issues.join('; ')})`;
      // the thrown error may be shown as a plain failure: the console keeps what broke the contract
      // oxlint-disable-next-line no-console
      console.error(text);
      throw new Error(text);
    }
  }
  return value as ResponseBody<E>;
}

/**
 * What an endpoint serves, as a file to save: fetched like any other call (as the tab's person,
 * the answer checked against it), never by a plain link the browser follows on its own.
 */
export function download<E extends EndpointSpec>(
  endpoint: E,
  input: CallInput<E>,
  fallbackName: string,
): Promise<File> {
  return requestFile(urlOf(endpoint, input), fallbackName, { signal: input.signal });
}
