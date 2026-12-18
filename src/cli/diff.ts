/**
 * `countersign diff <before> <after>`: what changed between two versions of a
 * workbook or document, as text or (with --json) as the engine's diff.
 *
 * As Git's diff driver it is `countersign diff --git`, to which Git appends
 * seven arguments: the path, then the old file, its hash and mode, then the
 * new file, its hash and mode. A file that does not exist on one side is
 * /dev/null. A renamed file has two more, its new path and what Git says of
 * the rename; an unmerged file has only its path. It then exits 0 whatever it
 * finds, since Git stops at a driver that does not.
 */
import type { Command } from './main';
import {
  CliError,
  EXIT,
  guarded,
  helped,
  kindOf,
  parse,
  parseRowKeys,
  readInput,
  usageError,
  type Output,
} from './io';
import {
  engineFor,
  type AnyDiff,
  type AnyModel,
  type DocDiff,
  type FileKind,
  type ReadOptions,
  type WorkbookDiff,
} from '../engine';
import { DEFAULT_RENDER, renderDocDiff, renderWorkbookDiff, type RenderOptions } from './render';

const USAGE = `Usage: countersign diff <before> <after> [--json] [--all] [--limit <n>] [--key <sheet>!<column>]...
       countersign diff --git <path> <old-file> <old-hash> <old-mode> <new-file> <new-hash> <new-mode> [<new-path> <rename-info>]`;

const HELP = `${USAGE}

Compares two versions of a workbook (.xlsx, .xlsm) or a document (.docx) and
prints what changed: cells by sheet, rows and columns inserted or deleted,
paragraphs word by word, and defined names, notes, validation, conditional
formats, headers, footers and footnotes.

  --json        print the engine's diff as JSON instead
  --all         list every change (the default stops at 50 per sheet or list)
  --limit <n>   list this many per sheet or list
  --key <sheet>!<column>
                match a sheet's rows by this column of the earlier version
                (Sheet!B, 'My sheet'!B), one per sheet; a column that cannot
                key them is named and the rows matched by what they hold
  --git         be Git's diff driver (see docs/git.md)

Exit code: 0 no differences, 1 differences, 2 wrong arguments, 3 a file
cannot be read. With --git it is always 0, and a file it cannot read is
named in place of its changes, so git diff goes on to the next file.`;

/** Git's name for a side that does not exist. */
const NO_FILE = '/dev/null';

function isWorkbookDiff(diff: AnyDiff): diff is WorkbookDiff {
  return 'sheets' in diff;
}

/** Whether a diff found anything at all. */
export function hasChanges(diff: AnyDiff): boolean {
  // the engine's one count of what the comparison lists
  if (diff.counts.changes !== undefined) return diff.counts.changes > 0;
  // a diff built by hand
  const items = Object.entries(diff).some(
    ([key, value]) =>
      !['sheets', 'blocks', 'counts', 'summary', 'notices', 'notRecalculated'].includes(key) &&
      Array.isArray(value) &&
      value.length > 0,
  );
  if (items) return true;
  if (isWorkbookDiff(diff)) return diff.sheets.some((sheet) => sheet.status !== 'unchanged');
  return (diff as DocDiff).blocks.some((block) => block.status !== 'same');
}

export function renderDiff(diff: AnyDiff, options: RenderOptions = DEFAULT_RENDER): string[] {
  return isWorkbookDiff(diff)
    ? renderWorkbookDiff(diff, options)
    : renderDocDiff(diff as DocDiff, options);
}

interface Side {
  name: string;
  bytes: Buffer | null;
}

async function side(io: Output, path: string): Promise<Side> {
  return { name: path, bytes: path === NO_FILE ? null : await readInput(io, path) };
}

function kindOfBoth(display: string, before: Side, after: Side): FileKind {
  const kinds = [before, after]
    .filter((one): one is Side & { bytes: Buffer } => one.bytes !== null)
    .map((one) => kindOf(display === '' ? one.name : display, one.bytes));
  const kind = kinds[0];
  if (!kind || kinds.some((other) => other !== kind))
    throw new CliError(
      kinds.length === 2 && kinds[0] && kinds[1]
        ? 'The two files are not the same kind: one is a workbook and the other a document.'
        : `“${display || before.name}” is neither a workbook (.xlsx, .xlsm) nor a document (.docx).`,
      EXIT.FILE,
    );
  return kind;
}

/** What a file holds, in a line: for a file added or deleted. */
function describe(model: AnyModel): string {
  if ('sheets' in model) {
    const cells = model.sheets.reduce((sum, sheet) => sum + Object.keys(sheet.cells).length, 0);
    return `a workbook of ${model.sheets.length} sheet${model.sheets.length === 1 ? '' : 's'} and ${cells.toLocaleString('en-US')} cell${cells === 1 ? '' : 's'}`;
  }
  const count = model.blocks.length;
  return `a document of ${count.toLocaleString('en-US')} paragraph${count === 1 ? '' : 's'}`;
}

function modelNotices(label: string, model: AnyModel): string[] {
  return ('notices' in model ? (model.notices ?? []) : []).map((notice) => `${label}: ${notice}`);
}

async function run(io: Output, argv: string[]): Promise<number> {
  const { values, positionals } = parse(
    argv,
    {
      json: { type: 'boolean' },
      all: { type: 'boolean' },
      limit: { type: 'string' },
      key: { type: 'string', multiple: true },
      git: { type: 'boolean' },
    },
    USAGE,
  );
  const options: RenderOptions = { ...DEFAULT_RENDER, all: values.all ?? false };
  if (values.limit !== undefined) {
    const limit = Number(values.limit);
    if (!Number.isInteger(limit) || limit < 1)
      throw usageError('--limit takes a whole number above 0.', USAGE);
    options.limit = limit;
  }
  let display = '';
  let beforePath: string;
  let afterPath: string;
  if (values.git) {
    if (positionals.length === 1) {
      // Git's call for a path left unmerged: there is nothing to compare yet
      io.out(`* Unmerged path ${positionals[0]}`);
      return EXIT.OK;
    }
    if (positionals.length !== 7 && positionals.length !== 9)
      throw usageError(
        `Git gives a diff driver 7 arguments (9 for a renamed file); this was given ${positionals.length}.`,
        USAGE,
      );
    [display, beforePath, , , afterPath] = positionals;
    const renamed = positionals[7];
    io.out(`diff --countersign a/${display} b/${renamed ?? display}`);
    if (renamed !== undefined) {
      io.out(`renamed from ${display} to ${renamed}`);
      display = renamed;
    }
  } else {
    if (positionals.length !== 2) throw usageError('diff takes two files.', USAGE);
    [beforePath, afterPath] = positionals;
  }
  const before = await side(io, beforePath);
  const after = await side(io, afterPath);
  if (!before.bytes && !after.bytes) throw usageError('Neither file exists.', USAGE);
  const kind = kindOfBoth(display, before, after);
  const engine = engineFor(kind);
  const [oldModel, newModel] = await Promise.all(
    [before, after].map((one) =>
      one.bytes ? (engine.parse(one.bytes) as Promise<AnyModel>) : null,
    ),
  );

  if (!oldModel || !newModel) {
    const model = (oldModel ?? newModel) as AnyModel;
    const what = oldModel ? 'Deleted' : 'Added';
    if (values.json)
      io.out(
        JSON.stringify({ kind, change: what.toLowerCase(), summary: describe(model) }, null, 2),
      );
    else io.out(`${what}: ${describe(model)}.`);
    return values.git ? EXIT.OK : EXIT.FOUND;
  }

  const rowKeys = parseRowKeys(values.key ?? [], USAGE);
  const diff = (engine.diff as (a: AnyModel, b: AnyModel, options?: ReadOptions) => AnyDiff)(
    oldModel,
    newModel,
    rowKeys.length ? { rowKeys } : undefined,
  );
  const changed = hasChanges(diff);
  if (values.json) {
    io.out(JSON.stringify({ kind, changed, diff }, null, 2));
  } else {
    for (const line of [
      ...modelNotices(`Reading ${display || beforePath}`, oldModel),
      ...modelNotices(`Reading ${display || afterPath}`, newModel),
    ])
      io.err(line);
    for (const line of renderDiff(diff, options)) io.out(line);
  }
  if (values.git) return EXIT.OK;
  return changed ? EXIT.FOUND : EXIT.OK;
}

export function diffCommand(io: Output): Command {
  return {
    summary: 'compare two versions of a workbook or document',
    run: async (argv) => {
      if (helped(io, argv, HELP)) return EXIT.OK;
      if (!argv.includes('--git')) return guarded(io, () => run(io, argv));
      // Git stops at a diff driver that exits with anything but 0: say what went wrong where the changes would be
      const said: Output = { ...io, err: (line) => io.out(line) };
      const code = await guarded(said, () => run(said, argv));
      return code === EXIT.USAGE ? code : EXIT.OK;
    },
  };
}
