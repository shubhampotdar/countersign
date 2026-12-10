/**
 * `countersign stamp <file>`: the version stamp in a copy downloaded from an
 * instance (which file, which version, who downloaded it and when). With the
 * instance's stamp key it also says whether the stamp is as the instance
 * wrote it; without it, the stamp is shown and not checked.
 */
import type { Command } from './main';
import {
  CliError,
  EXIT,
  guarded,
  helped,
  kindOf,
  parse,
  readInput,
  usageError,
  type Output,
} from './io';
import { readStamp } from '../engine';

const USAGE = 'Usage: countersign stamp <file> [--key-file <file>] [--json]';

const HELP = `${USAGE}

Shows the version stamp an instance puts in every workbook and document it
lets someone download: the file, the version and its SHA-256, who downloaded
it and when. A copy that comes back is matched to its version by this stamp.

  --key-file <file>  the instance's stamp key, to check the stamp was written
                     by that instance and not edited since
  --json             print the stamp as JSON

Exit code: 0 a stamp (that checks, when a key is given), 1 no stamp, or one
that does not check, 2 wrong arguments, 3 a file cannot be read.`;

const KEY_BYTES = 64 * 1024;

async function run(io: Output, argv: string[]): Promise<number> {
  const { values, positionals } = parse(
    argv,
    { 'key-file': { type: 'string' }, json: { type: 'boolean' } },
    USAGE,
  );
  if (positionals.length !== 1) throw usageError('stamp takes one file.', USAGE);
  const [path] = positionals;
  const bytes = await readInput(io, path);
  if (!kindOf(path, bytes))
    throw new CliError(
      `“${path}” is neither a workbook (.xlsx, .xlsm) nor a document (.docx).`,
      EXIT.FILE,
    );
  const secret =
    values['key-file'] === undefined
      ? undefined
      : (await readInput(io, values['key-file'], KEY_BYTES)).toString('utf8').trim();
  if (secret === '') throw usageError(`“${values['key-file']}” is empty.`, USAGE);
  const reading = await readStamp(bytes, secret === undefined ? {} : { secret });
  const checked = secret !== undefined;

  if (values.json) {
    io.out(
      JSON.stringify(
        reading
          ? { ...reading.stamp, verified: checked ? reading.verified : null }
          : { stamp: null },
        null,
        2,
      ),
    );
  } else if (!reading) {
    io.out(
      `“${path}” has no version stamp: it was not downloaded from an instance, or the stamp was removed.`,
    );
  } else {
    const { stamp } = reading;
    io.out(`File:        ${stamp.fileName} (file ${stamp.fileId})`);
    io.out(`Version:     ${stamp.label} (version ${stamp.versionId})`);
    io.out(`SHA-256:     ${stamp.sha256}`);
    io.out(
      `Downloaded:  ${stamp.downloadedAt}${stamp.downloadedBy ? ` by ${stamp.downloadedBy}` : ''}`,
    );
    io.out(
      `Stamp:       ${
        !checked
          ? 'not checked (give the instance’s stamp key with --key-file to check it)'
          : reading.verified
            ? 'checks: written by the instance with this key, unchanged since'
            : 'does not check: written with another key, or edited since'
      }`,
    );
  }
  if (!reading) return EXIT.FOUND;
  return checked && !reading.verified ? EXIT.FOUND : EXIT.OK;
}

export function stampCommand(io: Output): Command {
  return {
    summary: 'show the version stamp in a downloaded copy',
    run: (argv) => guarded(io, async () => (helped(io, argv, HELP) ? EXIT.OK : run(io, argv))),
  };
}
