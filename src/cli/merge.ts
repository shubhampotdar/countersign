/**
 * `countersign merge <base> <main> <draft> --out <file>`: a three-way merge
 * of a workbook or document, written only when every conflict is decided and
 * the written file, read back, holds both sides' changes (the self-check).
 *
 * As Git's merge driver it is `countersign merge --git %O %A %B %P`: Git's
 * common ancestor, the current branch's version (Main) and the other
 * branch's (the draft), and the path. The merged file replaces %A and the
 * exit code is 0; when the merge cannot be written, %A is left as it was, the
 * reason goes to the error stream and the exit code is 1, which Git reports
 * as a conflict in that file.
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
  writeOutput,
  type Output,
} from './io';
import {
  engineFor,
  type AnyModel,
  type EngineMergeResult,
  type FileKind,
  type MergeConflict,
  type ReadOptions,
  type Resolutions,
} from '../engine';
import { short } from './render';
import { MAX_NOT_CARRIED } from '../engine/xlsx/selfcheck';

const USAGE = `Usage: countersign merge <base> <main> <draft> --out <file> [--resolve <id>=<choice>]... [--resolutions <file.json>] [--key <sheet>!<column>]... [--accept-losses] [--json]
       countersign merge --git <base> <current> <other> <path>`;

const HELP = `${USAGE}

Merges what Main and the draft each changed since <base>, cell by cell or
paragraph by paragraph, and writes the result to --out. Nothing is written
while a conflict is undecided: the conflicts are listed, each with an id and
its choices, and are decided with --resolve or a --resolutions file. The file
written is read back and checked to hold both sides' changes before it is kept.

  --out <file>           where to write the merged file
  --resolve <id>=<choice>
                         decide one conflict: main, draft, base, keep, delete,
                         or custom:<text> where the conflict offers it
  --resolutions <file>   decide many: a JSON object of id to choice
  --key <sheet>!<column> match a sheet's rows by this column of <base>
                         (Sheet!B, 'My sheet'!B), one per sheet
  --accept-losses        write even when the merged file would not hold
                         everything: parts a rebuild loses (charts, tables,
                         ...), or a draft's change it cannot carry; listed
                         either way
  --json                 print the outcome as JSON
  --git                  be Git's merge driver (see docs/git.md)

Exit code: 0 merged and written, 1 not written (conflicts left, the check
failed, or parts would be lost), 2 wrong arguments, 3 a file cannot be read
or written.`;

interface Inputs {
  base: string;
  main: string;
  draft: string;
  out: string;
  /** the name to tell the kind and to show; Git's %P */
  display: string;
}

const CHOICES: Record<string, string> = {
  main: 'main',
  draft: 'branch',
  branch: 'branch',
  base: 'base',
  keep: 'keep',
  delete: 'delete',
};

/**
 * `<id>=<choice>` pairs against the merge's conflicts. An id may itself hold
 * "=" (a sheet's name can), so the split is at the "=" that ends a known id.
 */
function parsePairs(pairs: string[], conflicts: MergeConflict[]): Resolutions {
  const ids = new Set(conflicts.map((conflict) => conflict.id));
  const out: Resolutions = {};
  for (const pair of pairs) {
    let split = -1;
    for (let at = pair.indexOf('='); at >= 0; at = pair.indexOf('=', at + 1))
      if (ids.has(pair.slice(0, at))) {
        split = at;
        break;
      }
    if (split < 0) {
      const id = pair.includes('=') ? pair.slice(0, pair.indexOf('=')) : pair;
      throw new CliError(
        `--resolve ${pair}: there is no conflict “${id}” in this merge${ids.size ? '' : ' (it has none)'}.`,
        EXIT.USAGE,
      );
    }
    out[pair.slice(0, split)] = pair.slice(split + 1);
  }
  return out;
}

/** The engine's choice for one given on the command line: "draft" is the engine's "branch". */
function engineChoice(conflict: MergeConflict, choice: string): string {
  if (choice.startsWith('custom:')) {
    if (!conflict.allowCustom)
      throw new CliError(
        `Conflict “${conflict.id}” takes one of the offered choices, not custom text.`,
        EXIT.USAGE,
      );
    return choice;
  }
  const mapped = CHOICES[choice] ?? choice;
  if (!conflict.options.some((option) => option.key === mapped))
    throw new CliError(
      `Conflict “${conflict.id}” offers ${choicesOf(conflict).join(', ')}; “${choice}” is not one of them.`,
      EXIT.USAGE,
    );
  return mapped;
}

function choicesOf(conflict: MergeConflict): string[] {
  const keys = conflict.options.map((option) => (option.key === 'branch' ? 'draft' : option.key));
  return conflict.allowCustom ? [...keys, 'custom:<text>'] : keys;
}

function versionText(version: MergeConflict['base']): string {
  if (!version) return '(not there)';
  if (!version.exists) return '(deleted)';
  return short(version.formula !== undefined ? `=${version.formula}` : version.text || '(empty)');
}

function conflictLines(conflict: MergeConflict): string[] {
  return [
    `${conflict.id}`,
    `  ${conflict.label ?? conflict.location}${conflict.sheet ? ` on “${conflict.sheet}”` : ''}: ${conflict.description}`,
    `  base:  ${versionText(conflict.base)}`,
    `  main:  ${versionText(conflict.main)}`,
    `  draft: ${versionText(conflict.branch)}`,
    `  choices: ${choicesOf(conflict).join(', ')}`,
  ];
}

async function resolutionsFile(io: Output, path: string): Promise<Record<string, string>> {
  const bytes = await readInput(io, path, 16 * 1024 * 1024);
  let parsed: unknown;
  try {
    parsed = JSON.parse(bytes.toString('utf8'));
  } catch {
    throw new CliError(`“${path}” is not JSON.`, EXIT.USAGE);
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed))
    throw new CliError(`“${path}” must hold a JSON object of conflict id to choice.`, EXIT.USAGE);
  const out: Record<string, string> = {};
  for (const [id, choice] of Object.entries(parsed)) {
    if (typeof choice !== 'string')
      throw new CliError(`In “${path}”, the choice for “${id}” is not text.`, EXIT.USAGE);
    out[id] = choice;
  }
  return out;
}

interface Outcome {
  written: boolean;
  out?: string;
  writer?: 'patch' | 'rebuild';
  conflicts: Array<
    Pick<MergeConflict, 'id' | 'kind' | 'sheet' | 'location' | 'label' | 'description'> & {
      choices: string[];
      decided?: string;
    }
  >;
  confirmed?: { fromMain: number; fromDraft: number; decisions: number };
  residue?: string[];
  /** what to do instead, when a change Countersign cannot merge yet made the file one Excel repairs */
  wayThrough?: string;
  lost?: string[];
  /** what a side changed that the merged file, read back, does not have (named; it does not stop the merge) */
  notCarried?: string[];
  /** how many separate things were not carried: past its ceiling the list names only the first */
  notCarriedCount?: number;
  notices: string[];
  reason?: string;
}

async function run(io: Output, argv: string[]): Promise<number> {
  const { values, positionals } = parse(
    argv,
    {
      out: { type: 'string', short: 'o' },
      resolve: { type: 'string', multiple: true },
      resolutions: { type: 'string' },
      key: { type: 'string', multiple: true },
      'accept-losses': { type: 'boolean' },
      json: { type: 'boolean' },
      git: { type: 'boolean' },
    },
    USAGE,
  );
  let inputs: Inputs;
  if (values.git) {
    if (positionals.length < 3 || positionals.length > 4)
      throw usageError(
        `A Git merge driver is given %O %A %B and %P; this was given ${positionals.length} arguments.`,
        USAGE,
      );
    const [base, main, draft, path] = positionals;
    inputs = { base, main, draft, out: main, display: path ?? main };
  } else {
    if (positionals.length !== 3)
      throw usageError('merge takes three files: base, main and draft.', USAGE);
    if (values.out === undefined)
      throw usageError('Say where to write the merged file with --out.', USAGE);
    const [base, main, draft] = positionals;
    inputs = { base, main, draft, out: values.out, display: main };
  }

  const [base, main, draft] = await Promise.all(
    [inputs.base, inputs.main, inputs.draft].map((path) => readInput(io, path)),
  );
  const kinds = [base, main, draft].map((bytes, i) =>
    kindOf(
      i === 1 || values.git ? inputs.display : [inputs.base, inputs.main, inputs.draft][i],
      bytes,
    ),
  );
  const kind = kinds[1];
  if (!kind)
    throw new CliError(`“${inputs.display}” is neither a workbook nor a document.`, EXIT.FILE);
  if (kinds.some((other) => other !== null && other !== kind))
    throw new CliError('The three files are not the same kind.', EXIT.FILE);

  const engine = engineFor(kind as FileKind);
  const [baseModel, mainModel, draftModel] = (await Promise.all(
    [base, main, draft].map((bytes) => engine.parse(bytes)),
  )) as AnyModel[];
  const merge = engine.merge as (
    base: AnyModel,
    main: AnyModel,
    branch: AnyModel,
    resolutions: Resolutions,
    options?: ReadOptions,
  ) => EngineMergeResult<AnyModel>;
  const rowKeys = parseRowKeys(values.key ?? [], USAGE);
  const options = rowKeys.length ? { rowKeys } : undefined;

  // the conflicts first, to read the decisions against
  const first = merge(baseModel, mainModel, draftModel, {}, options);
  const given = {
    ...(values.resolutions ? await resolutionsFile(io, values.resolutions) : {}),
    ...parsePairs(values.resolve ?? [], first.conflicts),
  };
  const resolutions: Resolutions = {};
  for (const [id, choice] of Object.entries(given)) {
    const conflict = first.conflicts.find((one) => one.id === id);
    if (!conflict) throw new CliError(`There is no conflict “${id}” in this merge.`, EXIT.USAGE);
    resolutions[id] = engineChoice(conflict, choice);
  }
  const result = Object.keys(resolutions).length
    ? merge(baseModel, mainModel, draftModel, resolutions, options)
    : first;

  const outcome: Outcome = {
    written: false,
    conflicts: result.conflicts.map((conflict) => ({
      id: conflict.id,
      kind: conflict.kind,
      sheet: conflict.sheet,
      location: conflict.location,
      label: conflict.label,
      description: conflict.description,
      choices: choicesOf(conflict),
      ...(conflict.resolution !== undefined
        ? { decided: conflict.resolution === 'branch' ? 'draft' : conflict.resolution }
        : {}),
    })),
    notices: [],
  };
  const say = (line: string): void => (values.json ? undefined : io.err(line));

  if (result.unresolved.length) {
    outcome.reason = `${result.unresolved.length} conflict${result.unresolved.length === 1 ? '' : 's'} to decide`;
    if (values.json) io.out(JSON.stringify(outcome, null, 2));
    else {
      io.err(
        `Not merged: ${outcome.reason} in ${inputs.display}. Decide each with --resolve <id>=<choice>:`,
      );
      for (const conflict of result.unresolved)
        for (const line of ['', ...conflictLines(conflict)]) io.err(line);
    }
    return EXIT.FOUND;
  }

  const written = await result.write({ base, main, branch: draft });
  outcome.writer = written.writer;
  outcome.notices = written.notices;
  outcome.lost = written.lost ?? [];
  const check = result.selfCheck(await engine.parse(written.buffer));
  outcome.confirmed = check.confirmed;
  outcome.residue = check.residue;
  const notCarried = check.notCarried ?? [];
  // past the list's ceiling its last line says how many more: the summary counts them all
  const notCarriedCount = check.notCarriedCount ?? notCarried.length;
  if (notCarried.length) outcome.notCarriedCount = notCarriedCount;
  // at its ceiling the list leaves some out; a sentence may name one thing on several sheets, so
  // the total less the list is not how many
  const unlisted =
    notCarried.length >= MAX_NOT_CARRIED && notCarriedCount > notCarried.length
      ? `  Not every place is listed: ${notCarriedCount.toLocaleString('en-US')} in all.`
      : undefined;
  outcome.notCarried = notCarried;
  if (check.wayThrough) outcome.wayThrough = check.wayThrough;
  if (!check.ok)
    outcome.reason = check.residue.some((line) => line.includes('would repair the merged file'))
      ? 'the merged file is one Excel or Word would repair on opening'
      : 'the merged file, read back, does not hold what the merge decided';
  else if (outcome.lost.length && !values['accept-losses'])
    outcome.reason =
      written.writer === 'rebuild'
        ? 'the file had to be rebuilt, and the merged file would not hold everything'
        : 'the merged file would not hold everything';

  if (outcome.reason) {
    if (values.json) io.out(JSON.stringify(outcome, null, 2));
    else {
      io.err(`Not merged: ${outcome.reason}.`);
      for (const line of check.residue) io.err(`  ${line}`);
      if (check.wayThrough) io.err(check.wayThrough);
      if (check.ok) for (const line of outcome.lost) io.err(`  Lost: ${line}`);
      for (const line of notCarried) io.err(`  Not carried: ${line}`);
      if (unlisted) io.err(unlisted);
      if (outcome.lost.length && check.ok)
        io.err('Run it again with --accept-losses to write it all the same.');
      for (const notice of written.notices) io.err(`  ${notice}`);
    }
    return EXIT.FOUND;
  }

  await writeOutput(io, inputs.out, written.buffer);
  outcome.written = true;
  outcome.out = inputs.out;
  if (values.json) {
    io.out(JSON.stringify(outcome, null, 2));
    return EXIT.OK;
  }
  const { fromMain, fromDraft, decisions } = check.confirmed;
  const line = `Merged ${inputs.display}: ${fromMain.toLocaleString('en-US')} change${fromMain === 1 ? '' : 's'} from main, ${fromDraft.toLocaleString('en-US')} from the draft, ${decisions} decision${decisions === 1 ? '' : 's'} applied; ${written.writer === 'patch' ? 'written by patching main’s file' : 'rebuilt'}${notCarriedText(notCarriedCount)}.`;
  // a Git merge driver's own output is noise next to Git's; keep it to the error stream
  if (values.git) say(line);
  else io.out(line);
  for (const notice of written.notices) say(`  ${notice}`);
  for (const place of notCarried) say(`  Not carried: ${place}`);
  if (unlisted) say(unlisted);
  return EXIT.OK;
}

/** The summary line's count of what was not carried, when there is any. */
function notCarriedText(count: number): string {
  if (!count) return '';
  return `; ${count.toLocaleString('en-US')} change${count === 1 ? '' : 's'} not carried, listed below`;
}

export function mergeCommand(io: Output): Command {
  return {
    summary: 'merge two versions of a file changed from the same starting point',
    run: (argv) => guarded(io, async () => (helped(io, argv, HELP) ? EXIT.OK : run(io, argv))),
  };
}
