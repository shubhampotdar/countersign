/**
 * `countersign verify-evidence <pack.json> --key <public-key.pem>`: whether an
 * evidence pack downloaded from an instance is as that instance signed it,
 * checked offline. The instance's key is the one it shows at GET /instance
 * (`evidenceKey`) and on its About page; --key-id takes its fingerprint
 * instead, and the pack's own copy of the key is used once it matches.
 */
import type { Command } from './main';
import { CliError, EXIT, guarded, helped, parse, readInput, usageError, type Output } from './io';
import { publicKeyId, verifyEvidence, type EvidenceVerdict } from '../engine';

const USAGE = `Usage: countersign verify-evidence <pack.json> (--key <public-key.pem> | --key-id <sha256:…>) [--json]`;

const HELP = `${USAGE}

Checks the Ed25519 signature of an evidence pack, offline, against the key
of the instance that should have signed it: its public key (PEM) as the
instance shows it at GET /instance and on its About page, or that key's
fingerprint, "sha256:" and 64 hex digits.

  --key <file>     the instance's public key, a PEM file
  --key-id <id>    the key's fingerprint instead of the key
  --json           print the verdict as JSON

Exit code: 0 the signature checks, 1 it does not (unsigned, altered, or
signed by another key), 2 wrong arguments, 3 a file cannot be read.`;

/** An evidence pack is JSON of at most a few megabytes; this leaves room. */
const PACK_BYTES = 64 * 1024 * 1024;
const KEY_BYTES = 64 * 1024;
const KEY_ID = /^sha256:[0-9a-f]{64}$/;

function embeddedKey(pack: unknown): string | null {
  const signature = (pack as { signature?: { publicKey?: unknown } } | null)?.signature;
  return typeof signature?.publicKey === 'string' ? signature.publicKey : null;
}

/** The verdict on a pack that carries no usable key of its own. */
function withoutKey(pack: unknown): EvidenceVerdict {
  if (typeof pack !== 'object' || pack === null || Array.isArray(pack))
    return { ok: false, problem: 'malformed', message: 'This is not an evidence pack.' };
  if (!('signature' in pack))
    return { ok: false, problem: 'unsigned', message: 'The evidence pack is not signed.' };
  return {
    ok: false,
    problem: 'malformed',
    message: 'The evidence pack’s signature is not in a form this version understands.',
  };
}

/** A line about what the pack is of, when it says. */
function subject(pack: unknown): string | null {
  const request = (
    pack as { changeRequest?: { number?: unknown; title?: unknown; file?: unknown } } | null
  )?.changeRequest;
  if (!request || typeof request.number !== 'number') return null;
  const title = typeof request.title === 'string' ? ` “${request.title}”` : '';
  const file = typeof request.file === 'string' ? `, ${request.file}` : '';
  return `Change request #${request.number}${title}${file}`;
}

async function run(io: Output, argv: string[]): Promise<number> {
  const { values, positionals } = parse(
    argv,
    { key: { type: 'string' }, 'key-id': { type: 'string' }, json: { type: 'boolean' } },
    USAGE,
  );
  if (positionals.length !== 1) throw usageError('verify-evidence takes one evidence pack.', USAGE);
  if ((values.key === undefined) === (values['key-id'] === undefined))
    throw usageError(
      'Give the instance’s key with --key, or its fingerprint with --key-id (one of the two).',
      USAGE,
    );
  const keyId = values['key-id']?.toLowerCase();
  if (keyId !== undefined && !KEY_ID.test(keyId))
    throw usageError('--key-id is "sha256:" and 64 hex digits, as the instance shows it.', USAGE);

  const [path] = positionals;
  let pack: unknown;
  try {
    pack = JSON.parse((await readInput(io, path, PACK_BYTES)).toString('utf8'));
  } catch (error) {
    if (error instanceof CliError) throw error;
    pack = undefined;
  }

  let verdict: EvidenceVerdict;
  if (pack === undefined)
    verdict = {
      ok: false,
      problem: 'malformed',
      message: 'This is not an evidence pack: it is not JSON.',
    };
  else if (values.key !== undefined) {
    const pem = (await readInput(io, values.key, KEY_BYTES)).toString('utf8');
    try {
      verdict = verifyEvidence(pack, pem);
    } catch (error) {
      throw new CliError(
        `“${values.key}” is not an Ed25519 public key: ${error instanceof Error ? error.message : String(error)}`,
        EXIT.FILE,
      );
    }
  } else {
    const pem = embeddedKey(pack);
    let embeddedId: string | null = null;
    try {
      embeddedId = pem === null ? null : publicKeyId(pem);
    } catch {
      embeddedId = null;
    }
    verdict =
      pem === null || embeddedId === null
        ? withoutKey(pack)
        : embeddedId !== keyId
          ? {
              ok: false,
              problem: 'other-key',
              message: `The evidence pack was signed by key ${embeddedId}, not ${keyId}.`,
            }
          : verifyEvidence(pack, pem);
  }

  if (values.json) io.out(JSON.stringify(verdict, null, 2));
  else {
    const about = subject(pack);
    if (verdict.ok)
      io.out(
        `The signature checks: signed by ${verdict.keyId}, and unchanged since.${about ? `\n${about}.` : ''}`,
      );
    else io.out(`The signature does not check. ${verdict.message}`);
  }
  return verdict.ok ? EXIT.OK : EXIT.FOUND;
}

export function verifyEvidenceCommand(io: Output): Command {
  return {
    summary: 'check an evidence pack’s signature, offline',
    run: (argv) => guarded(io, async () => (helped(io, argv, HELP) ? EXIT.OK : run(io, argv))),
  };
}
