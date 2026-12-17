/**
 * JSON answers of some size, compressed for a client that accepts gzip. A document's answers
 * are as long as its paragraphs, not its file: a .docx is a zip, and thousands of paragraphs of
 * like wording pack into a few tens of kilobytes that read out to megabytes of JSON. Compressed,
 * they are about the size of the file again. Small answers go as they are, so an answer that
 * holds a secret (a new API token, a session's details) is never compressed beside text a
 * visitor chose (BREACH needs both in one compressed body).
 */
import { promisify } from 'node:util';
import { constants, gzip } from 'node:zlib';
import type { Request, Response } from 'express';

/** Answers shorter than this, in bytes, go as they are. */
export const COMPRESS_FROM = 16 * 1024;

const gzipped = promisify(gzip);

/** Whether `header` (Accept-Encoding) accepts gzip: named, or `*`, with a weight above 0. */
export function acceptsGzip(header: string | undefined): boolean {
  if (!header) return false;
  const weights = new Map<string, number>();
  for (const part of header.split(',')) {
    const [name, ...params] = part.trim().toLowerCase().split(';');
    if (!name) continue;
    const q = params.map((p) => p.trim()).find((p) => p.startsWith('q='));
    const weight = q === undefined ? 1 : Number(q.slice(2));
    weights.set(name, Number.isFinite(weight) ? weight : 0);
  }
  const weight = weights.get('gzip') ?? weights.get('x-gzip') ?? weights.get('*') ?? 0;
  return weight > 0;
}

/** Send `body`, JSON, compressed when it is long and the client accepts gzip. */
export async function sendJson(
  req: Request,
  res: Response,
  body: Buffer | Uint8Array | string,
): Promise<void> {
  const bytes = typeof body === 'string' ? Buffer.from(body, 'utf8') : Buffer.from(body);
  res.type('application/json');
  res.vary('Accept-Encoding');
  if (bytes.length < COMPRESS_FROM || !acceptsGzip(req.headers['accept-encoding'])) {
    res.send(bytes);
    return;
  }
  // zlib works off the event loop; a middling level keeps a large answer quick to pack
  const packed = await gzipped(bytes, { level: 5, memLevel: constants.Z_DEFAULT_MEMLEVEL });
  res.setHeader('Content-Encoding', 'gzip');
  res.send(packed);
}
