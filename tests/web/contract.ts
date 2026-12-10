/**
 * The API contract as the fake server's referee: every call a component test makes must be an
 * endpoint of `src/shared/api`, and every JSON body must pass that endpoint's own strict request
 * schema, as the real server would check it. A field the server does not know is a 400 there, so
 * it fails the test here.
 */
import * as contract from '../../src/shared/api';
import type { EndpointSpec } from '../../src/shared/api';

function isEndpoint(value: unknown): value is EndpointSpec {
  return (
    typeof value === 'object' &&
    value !== null &&
    'method' in value &&
    'path' in value &&
    'response' in value
  );
}

/** Every endpoint of the contract, each with a pattern for its path. */
const ENDPOINTS = Object.values(contract)
  .flatMap((group) => (typeof group === 'object' && group !== null ? Object.values(group) : []))
  .filter(isEndpoint)
  .map((spec) => ({
    spec,
    pattern: new RegExp(`^${spec.path.replace(/:[A-Za-z]+/g, '[^/]+')}$`),
  }));

export function endpointFor(method: string, path: string): EndpointSpec | null {
  const bare = path.split('?')[0];
  return (
    ENDPOINTS.find(({ spec, pattern }) => spec.method === method && pattern.test(bare))?.spec ??
    null
  );
}

/** What is wrong with a call by the contract, or null when nothing is. */
export function contractBreak(method: string, path: string, body: unknown): string | null {
  const spec = endpointFor(method, path);
  if (!spec) return `${method} ${path} is not an endpoint of the contract`;
  if (body === undefined) return null;
  if (!spec.body) return `${method} ${path} takes no body, but was sent one`;
  const parsed = spec.body.safeParse(body);
  if (parsed.success) return null;
  const issues = parsed.error.issues.map((issue) => `${issue.path.join('.')}: ${issue.message}`);
  return `${method} ${path} sent a body the server refuses (${issues.join('; ')})`;
}
