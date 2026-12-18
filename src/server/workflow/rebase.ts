/**
 * Edits made on one version of a draft, put on its newest: a three-way merge, with the version
 * they were made on as the base, the newest version ("version N") as Main's side and the edits
 * as the draft's, so rows and paragraphs pair as the engine pairs them in a change request's
 * merge, never by address. The preview saves nothing; the save writes the merged file, checks
 * it as a merge's file is checked, and adds it as the draft's next version.
 */
import type { CellEdit, MergeConflict, ParagraphEdit, Resolutions } from '../../engine';
import { CONFLICTS_PAGE, EVENT_ENTRIES_SHOWN, GONE_SHOWN } from '../../shared/api/bounds';
import { decisionsToken } from '../../shared/api/change-requests';
import type { RebasePreview } from '../../shared/api/drafts';
import { clipText, shownConflict } from '../bounds';
import type { DraftRow } from '../db/tables/drafts';
import type { FileRow } from '../db/tables/files';
import type { VersionRow, WriteMode } from '../db/tables/versions';
import { HttpError } from '../errors';
import { plural } from '../text';
import type { MergeKey } from '../work/tasks/context';
import { keysFor } from './comparisons';
import { modelRef } from '../work/model-ref';
import type { WorkflowCore } from './core';
import { addStoredVersion, startingHead } from './drafts';
import { refuseUnoffered, wordsApart } from './merge-plan';

/** What is put on what. */
export interface Rebase {
  /** the version the edits were made on: one of the draft's, or its starting point */
  editedOn: number;
  /** the draft's newest version */
  onto: number;
  edits: CellEdit[];
  blocks: ParagraphEdit[];
  resolutions: Resolutions;
}

interface Worked {
  draft: DraftRow;
  file: FileRow;
  editedOn: VersionRow;
  onto: VersionRow;
  /** the edits written on `editedOn`, stored: the draft's side of the merge */
  yours: { blob: string; size: number; writer: WriteMode; notices: string[] };
  yoursRef: string;
  /** what `yours` carries not recalculated: what its parent could not, and what the edits wrote */
  marks: string[];
  /** the merge; null when the edits were made on the newest version itself */
  key: MergeKey | null;
  conflicts: MergeConflict[];
  unresolved: MergeConflict[];
  notices: string[];
}

/** A version of this draft, or the version of Main it started from; 404 for any other. */
function versionOf(core: WorkflowCore, draft: DraftRow, id: number): VersionRow {
  const version = core.db.versions.get(id);
  if (!version || (version.draftId !== draft.id && version.id !== draft.baseVersionId))
    throw new HttpError('not_found', 'This draft has no such version.');
  return version;
}

async function workOut(core: WorkflowCore, draftId: number, rebase: Rebase): Promise<Worked> {
  const { records } = core;
  const draft = startingHead(core, draftId, rebase.onto);
  const file = records.file(draft.fileId);
  const editedOn = versionOf(core, draft, rebase.editedOn);
  const onto = records.version(draft.headVersionId);
  const written =
    file.kind === 'xlsx'
      ? await core.engine.run('editCells', { blob: editedOn.blob, edits: workbookEdits(rebase) })
      : await core.engine.run('editParagraphs', {
          blob: editedOn.blob,
          blocks: documentEdits(rebase),
        });
  // the edited file carries what its parent could not recalculate, and what the edits wrote
  const marks = await core.engine.run('marksOf', {
    kind: file.kind,
    blob: written.blob,
    parents: [modelRef(editedOn)],
    written: written.notRecalculated ?? [],
  });
  const yoursRef = modelRef({ blob: written.blob, notRecalculated: JSON.stringify(marks) });
  const yours = {
    blob: written.blob,
    size: written.size,
    writer: written.writer,
    notices: written.notices,
  };
  const worked = { draft, file, editedOn, onto, yours, yoursRef, marks };
  if (editedOn.id === onto.id)
    return { ...worked, key: null, conflicts: [], unresolved: [], notices: written.notices };
  const key: MergeKey = {
    kind: file.kind,
    base: modelRef(editedOn),
    main: modelRef(onto),
    head: yoursRef,
    resolutions: rebase.resolutions,
    ...wordsApart(core, file),
    ...keysFor(core.db, file.id),
  };
  // the decisions were checked against the conflicts the dry run found (rebaseDraft)
  const merged = await core.results.of('merge', key);
  return {
    ...worked,
    key,
    conflicts: merged.conflicts,
    // undecided is the engine's "Main for now": here, undecided
    unresolved: merged.conflicts.filter((c) => c.resolution === undefined),
    notices: [...new Set([...written.notices, ...merged.notices])],
  };
}

function workbookEdits(rebase: Rebase): CellEdit[] {
  if (rebase.blocks.length)
    throw new HttpError('invalid_request', 'A workbook takes cell edits (`edits`), not `blocks`.');
  if (!rebase.edits.length) throw new HttpError('invalid_request', 'No edits to save.');
  return rebase.edits;
}

function documentEdits(rebase: Rebase): ParagraphEdit[] {
  if (rebase.edits.length)
    throw new HttpError(
      'invalid_request',
      'A document takes paragraph edits (`blocks`), not `edits`.',
    );
  if (!rebase.blocks.length) throw new HttpError('invalid_request', 'No edits to save.');
  return rebase.blocks;
}

/** A conflict as a rebase shows it: Main's side is version N, the draft's is yours. */
function asRebase(conflict: MergeConflict, n: number): MergeConflict {
  return {
    ...conflict,
    options: conflict.options.map((option) =>
      option.key === 'main'
        ? { ...option, label: `Use draft version ${n}’s` }
        : option.key === 'branch'
          ? { ...option, label: 'Keep yours' }
          : option,
    ),
  };
}

/**
 * What putting the edits on the newest version would do, worked out in memory: nothing is
 * saved, and no file is stored (the edits are written and merged in the worker, kept there by
 * what they are of).
 */
async function dryRun(core: WorkflowCore, draftId: number, rebase: Rebase) {
  const draft = startingHead(core, draftId, rebase.onto);
  const file = core.records.file(draft.fileId);
  const editedOn = versionOf(core, draft, rebase.editedOn);
  const onto = core.records.version(draft.headVersionId);
  const worked = await core.engine.run('rebaseMerge', {
    kind: file.kind,
    editedOn: modelRef(editedOn),
    onto: modelRef(onto),
    edits: file.kind === 'xlsx' ? workbookEdits(rebase) : [],
    blocks: file.kind === 'docx' ? documentEdits(rebase) : [],
    resolutions: rebase.resolutions,
    ...wordsApart(core, file),
    ...keysFor(core.db, file.id),
  });
  // decisions are checked against the conflicts as found without any, naming each wrong one
  if (worked.offered) refuseUnoffered(worked.offered, rebase.resolutions);
  return {
    editedOn,
    onto,
    conflicts: worked.conflicts,
    unresolved: worked.conflicts.filter((c) => c.resolution === undefined),
    notices: worked.notices,
  };
}

/** What putting the edits on the newest version would do: nothing is saved or stored. */
export async function previewRebase(
  core: WorkflowCore,
  draftId: number,
  rebase: Rebase,
  conflictsFrom = 0,
): Promise<RebasePreview> {
  const worked = await dryRun(core, draftId, rebase);
  const present = new Set(worked.conflicts.map((c) => c.id));
  const gone = Object.keys(rebase.resolutions).filter((id) => !present.has(id));
  return {
    editedOn: worked.editedOn.id,
    onto: worked.onto.id,
    decisions: decisionsToken(rebase.resolutions),
    clean: worked.unresolved.length === 0,
    conflicts: worked.conflicts
      .slice(conflictsFrom, conflictsFrom + CONFLICTS_PAGE)
      .map((c) => shownConflict(asRebase(c, worked.onto.number))),
    conflictsFrom,
    conflictCount: worked.conflicts.length,
    decided: worked.conflicts.length - worked.unresolved.length,
    unresolved: worked.unresolved.length,
    gone: gone.slice(0, GONE_SHOWN),
    goneCount: gone.length,
    notices: worked.notices.slice(0, EVENT_ENTRIES_SHOWN).map(clipText),
  };
}

/** One conflict of a rebase, whole, labelled as the preview labels it; 404 when there is none. */
export async function rebaseConflict(
  core: WorkflowCore,
  draftId: number,
  rebase: Rebase,
  conflictId: string,
): Promise<{ editedOn: number; onto: number; conflict: MergeConflict }> {
  const worked = await dryRun(core, draftId, rebase);
  const conflict = worked.conflicts.find((c) => c.id === conflictId);
  if (!conflict)
    throw new HttpError(
      'not_found',
      'This rebase has no conflict by that id. The draft may have moved on: ask for the preview again.',
    );
  return {
    editedOn: worked.editedOn.id,
    onto: worked.onto.id,
    conflict: asRebase(conflict, worked.onto.number),
  };
}

/** The refusal of a save with conflicts still to decide, as the preview shows them. */
function undecided(unresolved: MergeConflict[], n: number): HttpError {
  return new HttpError(
    'conflict',
    `${plural(unresolved.length, 'conflict')} still need a decision.`,
    {
      conflicts: unresolved.slice(0, CONFLICTS_PAGE).map((c) => shownConflict(asRebase(c, n))),
      conflictCount: unresolved.length,
      reason: 'unresolved_conflicts',
    },
  );
}

/** Put the edits on the newest version, as the draft's next version. */
export async function rebaseDraft(
  core: WorkflowCore,
  draftId: number,
  rebase: Rebase,
  message: string,
  actor: string,
): Promise<VersionRow> {
  // checked first, in memory, as the preview checks it: a refused save stores no file
  if (rebase.editedOn !== rebase.onto) {
    const checked = await dryRun(core, draftId, rebase);
    if (checked.unresolved.length) throw undecided(checked.unresolved, checked.onto.number);
  }
  const worked = await workOut(core, draftId, rebase);
  const { onto, key, yours, file } = worked;
  const count =
    file.kind === 'xlsx'
      ? plural(rebase.edits.length, 'cell')
      : plural(rebase.blocks.length, 'paragraph');
  if (!key)
    return addStoredVersion(
      core,
      draftId,
      yours,
      message || `Edited ${count} in the browser`,
      actor,
      'editor',
      onto.id,
      {
        // what the edits could not recalculate stays marked, as a save of the same edits keeps it
        write: { writer: yours.writer, notices: yours.notices, notRecalculated: worked.marks },
      },
    );
  if (worked.unresolved.length) throw undecided(worked.unresolved, onto.number);
  // not cached: it stores the file, and is written once
  const out = await core.engine.run('writeMerge', key);
  if (!out.blob)
    throw new HttpError(
      'conflict',
      `Your edits could not be put on version ${onto.number}: the file it would write did not pass its check, so nothing was saved. Save them as a copy, or make them again on version ${onto.number}.`,
      {
        reason: 'self_check_failed',
        residue: out.check.residue.slice(0, EVENT_ENTRIES_SHOWN).map(clipText),
        ...(out.check.residue.length > EVENT_ENTRIES_SHOWN
          ? { residueCount: out.check.residue.length }
          : {}),
      },
    );
  // what the merged file carries that is not recalculated: version N's marks and yours
  const notRecalculated = await core.engine.run('marksOf', {
    kind: file.kind,
    blob: out.blob,
    parents: [modelRef(onto), worked.yoursRef],
    written: out.notRecalculated,
  });
  return addStoredVersion(
    core,
    draftId,
    { blob: out.blob, size: out.size },
    message || `Put ${count} edited on version ${onto.number}`,
    actor,
    'editor',
    onto.id,
    {
      write: {
        writer: out.writer,
        notices: [...new Set([...out.notices, ...out.lost])],
        notRecalculated,
      },
    },
  );
}
