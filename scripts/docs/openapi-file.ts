/** The checked-in copy of the OpenAPI document: where it is and what it should say. */
import { readFileSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { format, resolveConfig } from 'prettier';
import { openApiDocument } from '../../src/server/api/openapi';

export const OPENAPI_PATH = 'docs/api/openapi.json';

/** The repository's root. */
export function root(): string {
  return path.resolve(path.dirname(fileURLToPath(import.meta.url)), '../..');
}

/** The package's version: the document's version, so it does not change with each run. */
function packageVersion(): string {
  const pkg = JSON.parse(readFileSync(path.join(root(), 'package.json'), 'utf8')) as {
    version: string;
  };
  return pkg.version;
}

/** The document as the file holds it: JSON as Prettier writes it, so `format:check` agrees. */
export async function openApiText(): Promise<string> {
  const file = path.join(root(), OPENAPI_PATH);
  const options = await resolveConfig(file);
  return format(JSON.stringify(openApiDocument(packageVersion())), { ...options, filepath: file });
}
