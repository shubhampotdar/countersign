/**
 * The OpenAPI 3.1 document (D10), generated from the contract: every
 * endpoint in src/shared/api, with its schemas as JSON Schema. Served at
 * `/api/openapi.json` and kept in docs/api/openapi.json by
 * `npm run openapi` (scripts/docs/openapi-file.ts); a test fails when the copy
 * there is stale.
 */
import { createHash } from 'node:crypto';
import { z } from 'zod';
import * as contract from '../../shared/api';
import { APP_NAME } from '../../shared/glossary';
import type { EndpointSpec } from '../../shared/api/endpoint';
import type { OpenApiDocument } from '../../shared/api/instance';
import { sessionCookieName } from '../auth/cookies';

type Json = Record<string, unknown>;

/** Every endpoint of the contract, with the name it is exported as. */
export function contractEndpoints(): Array<{ name: string; endpoint: EndpointSpec }> {
  const found: Array<{ name: string; endpoint: EndpointSpec }> = [];
  for (const group of Object.values(contract))
    if (group && typeof group === 'object' && !(group instanceof z.ZodType))
      for (const [name, value] of Object.entries(group))
        if (isEndpoint(value)) found.push({ name, endpoint: value });
  // by path, then method: the order a module's exports are listed in depends on how it is loaded
  return found.toSorted(
    (a, b) =>
      a.endpoint.path.localeCompare(b.endpoint.path) ||
      METHODS.indexOf(a.endpoint.method) - METHODS.indexOf(b.endpoint.method),
  );
}

const METHODS: readonly EndpointSpec['method'][] = ['GET', 'POST', 'PUT', 'PATCH', 'DELETE'];

function isEndpoint(value: unknown): value is EndpointSpec {
  return (
    typeof value === 'object' &&
    value !== null &&
    'method' in value &&
    'path' in value &&
    'access' in value &&
    'response' in value
  );
}

/** A schema as JSON Schema, inline, without the `$schema` line. */
function jsonSchema(schema: z.ZodType, io: 'input' | 'output'): Json {
  const { $schema: _, ...rest } = z.toJSONSchema(schema, {
    target: 'draft-2020-12',
    io,
    reused: 'inline',
    cycles: 'throw',
    unrepresentable: 'any',
  }) as Json;
  return rest;
}

/** The path or query parameters an object schema declares. */
function parameters(schema: z.ZodType | undefined, where: 'path' | 'query'): Json[] {
  if (!schema) return [];
  const object = jsonSchema(schema, 'input');
  const properties = (object.properties ?? {}) as Record<string, Json>;
  const required = new Set((object.required ?? []) as string[]);
  return Object.entries(properties).map(([name, property]) => {
    const { description, ...rest } = property;
    return {
      name,
      in: where,
      required: where === 'path' || required.has(name),
      ...(typeof description === 'string' ? { description } : {}),
      schema: rest,
    };
  });
}

function requestBody(endpoint: EndpointSpec): Json | undefined {
  if (endpoint.files?.length) {
    const fields = endpoint.body ? jsonSchema(endpoint.body, 'input') : { properties: {} };
    const properties = { ...(fields.properties as Json) };
    for (const file of endpoint.files) properties[file] = { type: 'string', format: 'binary' };
    return {
      required: true,
      content: {
        'multipart/form-data': {
          schema: {
            type: 'object',
            properties,
            required: [...((fields.required ?? []) as string[]), ...endpoint.files],
          },
        },
      },
    };
  }
  if (!endpoint.body) return undefined;
  return {
    required: true,
    content: { 'application/json': { schema: jsonSchema(endpoint.body, 'input') } },
  };
}

const SECURITY: Record<EndpointSpec['access'], Json[]> = {
  public: [],
  // an API token's scope must cover the method: read for GET, write otherwise
  user: [{ session: [] }, { token: [] }],
  session: [{ session: [] }],
};

/** A schema written out this long or longer, and used more than once, is written once. */
const SHARED_MIN_LENGTH = 300;

function isSchema(value: Json): boolean {
  return (
    typeof value.type === 'string' ||
    Array.isArray(value.type) ||
    Array.isArray(value.anyOf) ||
    Array.isArray(value.oneOf) ||
    Array.isArray(value.allOf)
  );
}

/** Each operation's schemas: of its parameters, its request body and its responses. */
function schemaSlots(paths: Record<string, Record<string, unknown>>): Json[] {
  const slots: Json[] = [];
  const contents = (holder: unknown): void => {
    const content = (holder as { content?: Record<string, Json> } | undefined)?.content;
    for (const media of Object.values(content ?? {})) slots.push(media);
  };
  for (const operations of Object.values(paths))
    for (const operation of Object.values(operations) as Json[]) {
      for (const parameter of operation.parameters as Json[]) slots.push(parameter);
      contents(operation.requestBody);
      for (const response of Object.values(operation.responses as Json)) contents(response);
    }
  return slots;
}

/**
 * Write each long schema used more than once in `components.schemas`, named
 * by its content, and refer to it there: the same shapes (a user, a version,
 * a page) appear in many responses.
 */
function shareRepeated(paths: Record<string, Record<string, unknown>>, shared: Json): void {
  const uses = new Map<string, number>();
  const count = (value: unknown): void => {
    if (value === null || typeof value !== 'object') return;
    if (!Array.isArray(value) && isSchema(value as Json)) {
      const text = JSON.stringify(value);
      if (text.length >= SHARED_MIN_LENGTH) uses.set(text, (uses.get(text) ?? 0) + 1);
    }
    for (const child of Object.values(value)) count(child);
  };
  const replace = (value: unknown): unknown => {
    if (value === null || typeof value !== 'object') return value;
    if (Array.isArray(value)) return value.map(replace);
    const text = JSON.stringify(value);
    if ((uses.get(text) ?? 0) > 1) {
      const name = `Shape${createHash('sha256').update(text).digest('hex').slice(0, 10)}`;
      shared[name] ??= Object.fromEntries(Object.entries(value).map(([k, v]) => [k, replace(v)]));
      return { $ref: `#/components/schemas/${name}` };
    }
    return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, replace(v)]));
  };
  const slots = schemaSlots(paths);
  for (const slot of slots) count(slot.schema);
  for (const slot of slots) slot.schema = replace(slot.schema);
}

/** On a route that stores a version or merges: asking again with the same key is safe (docs/api.md). */
const IDEMPOTENCY_PARAMETER: Json = {
  name: contract.IDEMPOTENCY_HEADER,
  in: 'header',
  required: false,
  description: `A key for this change, new for each (a UUID will do). A success is kept for ${contract.IDEMPOTENCY_HOURS} hours: asking again with the same key gets that answer again, with \`Idempotent-Replay: true\`, and the change is made once. While the first request is still running, 409 \`in_progress\`; the same key on another request, 422 \`key_reused\`. A refusal changes nothing and is not kept, so the same key runs the request again. Kept apart for each person.`,

  schema: {
    type: 'string',
    minLength: contract.IDEMPOTENCY_KEY.min,
    maxLength: contract.IDEMPOTENCY_KEY.max,
    pattern: '^[!-~]+$',
  },
};

/** On every request, optionally: who the client shows (docs/api.md, "Who a tab acts as"). */
const ACTING_AS_PARAMETER: Json = {
  name: contract.ACTING_AS_HEADER,
  in: 'header',
  required: false,
  description: `The id of the person the client shows, as a browser tab sends it. When someone else is signed in (another tab signed out and someone else in), the request is refused before anything else with 409 \`signed_in_as_another\`, and nothing is done. Signed in as nobody, it changes nothing: the answer is the signed-out one. An API token is held to its owner the same way. Leave it out to act as whoever is signed in.`,
  schema: { type: 'string' },
};

/** On every answer to a signed-in request: who it was for. */
const USER_RESPONSE_HEADER: Json = {
  description:
    'The id of the person this answer was for; absent when nobody is signed in. A sign-in answer names the new person, a sign-out answer nobody.',
  schema: { type: 'string' },
};
const headers = {
  [contract.USER_HEADER]: { $ref: `#/components/headers/${contract.USER_HEADER}` },
};

export function openApiDocument(version: string): OpenApiDocument {
  const paths: Record<string, Record<string, unknown>> = {};
  for (const { name, endpoint } of contractEndpoints()) {
    const path = endpoint.path.replace(/:(\w+)/g, '{$1}');
    const body = requestBody(endpoint);
    paths[path] ??= {};
    paths[path][endpoint.method.toLowerCase()] = {
      operationId: name,
      summary: endpoint.summary,
      security: SECURITY[endpoint.access],
      parameters: [
        ...parameters(endpoint.params, 'path'),
        ...parameters(endpoint.query, 'query'),
        ...(endpoint.idempotent ? [IDEMPOTENCY_PARAMETER] : []),
        { $ref: `#/components/parameters/${contract.ACTING_AS_HEADER}` },
      ],
      ...(body ? { requestBody: body } : {}),
      responses: {
        200: {
          description: 'Done',
          headers,
          content:
            endpoint.response === 'file'
              ? { 'application/octet-stream': { schema: { type: 'string', format: 'binary' } } }
              : { 'application/json': { schema: jsonSchema(endpoint.response, 'output') } },
        },
        default: {
          description: 'Refused, with the reason in plain words and a code',
          headers,
          content: { 'application/json': { schema: { $ref: '#/components/schemas/ErrorBody' } } },
        },
      },
    };
  }
  const shared: Json = {};
  shareRepeated(paths, shared);
  return {
    openapi: '3.1.0',
    info: {
      title: `${APP_NAME} API`,
      version,
      description:
        'Generated from the contract in src/shared/api. A browser session is refused a change sent from another site; an API token is sent as a Bearer token. See docs/security.md.',
    },
    servers: [{ url: '/api' }],
    components: {
      securitySchemes: {
        // over HTTPS the cookie is named __Host-countersign_session
        session: { type: 'apiKey', in: 'cookie', name: sessionCookieName(false) },
        token: { type: 'http', scheme: 'bearer' },
      },
      parameters: { [contract.ACTING_AS_HEADER]: ACTING_AS_PARAMETER },
      headers: { [contract.USER_HEADER]: USER_RESPONSE_HEADER },
      schemas: {
        ErrorBody: jsonSchema(contract.ErrorBody, 'output'),
        ...Object.fromEntries(Object.entries(shared).toSorted(([a], [b]) => a.localeCompare(b))),
      },
    },
    paths,
  };
}
