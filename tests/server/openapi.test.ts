/** The OpenAPI document (D10): generated from the contract, served, and the checked-in copy current. */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { afterAll, beforeAll, expect, it } from 'vitest';
import { apiRoutes } from '../../src/server/api';
import { contractEndpoints, openApiDocument } from '../../src/server/api/openapi';
import { OPENAPI_PATH, openApiText, root } from '../../scripts/docs/openapi-file';
import {
  ApiClient,
  openTestServices,
  startTestServer,
  type TestServer,
  type TestServices,
  PATIENT_TEST_MS,
} from './harness';

let services: TestServices;
let server: TestServer;

beforeAll(async () => {
  services = openTestServices();
  server = await startTestServer(services);
}, PATIENT_TEST_MS);

afterAll(async () => {
  await server.close();
  services.close();
}, PATIENT_TEST_MS);

it('is current in the repository: run npm run openapi after changing the contract', async () => {
  expect(readFileSync(path.join(root(), OPENAPI_PATH), 'utf8') === (await openApiText())).toBe(
    true,
  );
});

it('describes every endpoint of the contract, and each route the server mounts', () => {
  const document = openApiDocument('0');
  const described = Object.entries(document.paths).flatMap(([p, operations]) =>
    Object.keys(operations).map((method) => `${method.toUpperCase()} ${p}`),
  );
  const endpoints = contractEndpoints();
  expect(new Set(endpoints.map((e) => e.name)).size).toBe(endpoints.length);
  expect(described.toSorted()).toEqual(
    endpoints
      .map(({ endpoint: e }) => `${e.method} ${e.path.replace(/:(\w+)/g, '{$1}')}`)
      .toSorted(),
  );
  const mounted = [services, openTestServices({ demo: true })].flatMap((s) =>
    apiRoutes({ ...s, examplesDir: 'examples', maxUploadBytes: 1, version: '0' }),
  );
  const contract = new Set(endpoints.map((e) => e.endpoint));
  expect(mounted.filter((r) => !contract.has(r.endpoint)).map((r) => r.endpoint.path)).toEqual([]);
});

it('declares each path parameter, and refers only to schemas it holds', () => {
  const document = openApiDocument('0');
  const schemas = (document.components as { schemas: Record<string, unknown> }).schemas;
  const text = JSON.stringify(document);
  for (const [, name] of text.matchAll(/"\$ref":"#\/components\/schemas\/(\w+)"/g))
    expect(schemas[name], name).toBeDefined();
  expect(text).not.toContain('"#/$defs');
  for (const [p, operations] of Object.entries(document.paths))
    for (const operation of Object.values(operations) as Array<{
      parameters: Array<{ name: string; in: string }>;
    }>) {
      const declared = operation.parameters.filter((x) => x.in === 'path').map((x) => x.name);
      expect(declared.toSorted(), p).toEqual(
        [...p.matchAll(/\{(\w+)\}/g)].map((m) => m[1]).toSorted(),
      );
    }
});

it('is served to anyone at /api/openapi.json', async () => {
  const reply = await new ApiClient(server).call('GET', '/openapi.json');
  expect(reply.status).toBe(200);
  expect(reply.json).toMatchObject({ openapi: '3.1.0', info: { title: 'Countersign API' } });
});
