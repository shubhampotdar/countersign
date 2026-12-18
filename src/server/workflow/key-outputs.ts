/**
 * Key outputs: the cells a team watches (IRR, DSCR, equity multiple). Each is
 * stored with the version its coordinates refer to and followed through
 * inserted and deleted rows to whichever version is being looked at, so it
 * keeps pointing at the same number as the model changes shape. Following
 * them is engine work (work/tasks/outputs.ts); this is the record keeping.
 */
import { stillAllowed, settle } from '../work/request-context';
import type { OutputImpact } from '../../engine';
import { colToLetters } from '../../engine/xlsx/a1';
import { HttpError } from '../errors';
import type { KeyOutputRow } from '../db/tables/key-outputs';
import type { ModelRef } from '../work/tasks/context';
import { keysFor } from './comparisons';
import type { RowKey } from '../../shared/api/files';
import type { OutputPosition, OutputSpec } from '../work/tasks/outputs';
import type { WorkflowCore } from './core';

export type { OutputPosition } from '../work/tasks/outputs';

/** A key output's value in one workbook; null when its cell no longer exists there. */
type Reading = OutputImpact['after'];

export function keyOutputs(core: WorkflowCore, fileId: number): KeyOutputRow[] {
  return core.db.keyOutputs.ofFile(fileId);
}

/** A file's key outputs as engine tasks take them, each with the file its coordinates refer to. */
export function outputSpecs(core: WorkflowCore, fileId: number): OutputSpec[] {
  return keyOutputs(core, fileId).map((o) => ({
    id: o.id,
    label: o.label,
    sheet: o.sheet,
    r: o.r,
    c: o.c,
    anchor: core.records.version(o.versionId).blob,
  }));
}

export async function addKeyOutput(
  core: WorkflowCore,
  fileId: number,
  o: { sheet: string; r: number; c: number; label: string },
  actor: string,
): Promise<KeyOutputRow> {
  const { db, records } = core;
  const file = records.file(fileId);
  if (file.kind !== 'xlsx')
    throw new HttpError('invalid_request', 'Key outputs apply to workbooks.');
  const label = o.label.trim();
  if (!label)
    throw new HttpError('invalid_request', 'Give the output a label, e.g. “Levered IRR”.');
  const main = records.version(file.mainVersionId);
  const { sheets } = await core.results.of('outline', { kind: 'xlsx', blob: main.blob });
  if (!sheets.includes(o.sheet))
    throw new HttpError('invalid_request', `No sheet named ${o.sheet}`);
  // one write: the key output, its event and the answer
  return db.immediate(() => {
    stillAllowed();
    const id = db.keyOutputs.insert({
      fileId,
      label,
      sheet: o.sheet,
      r: o.r,
      c: o.c,
      versionId: main.id,
      createdBy: actor,
    });
    records.event(
      'file.key_output_added',
      actor,
      { workspace: file.workspaceId, file: fileId },
      { label, sheet: o.sheet, addr: `${colToLetters(o.c)}${o.r}` },
    );
    const added = db.keyOutputs.get(id);
    if (!added) throw new Error(`Key output ${id} was not stored`);
    settle(added);
    return added;
  });
}

export function removeKeyOutput(core: WorkflowCore, id: number, actor: string): void {
  const { db, records } = core;
  const output = db.keyOutputs.get(id);
  if (!output) throw new HttpError('not_found', 'Key output not found');
  db.keyOutputs.remove(id);
  const file = records.file(output.fileId);
  records.event(
    'file.key_output_removed',
    actor,
    { workspace: file.workspaceId, file: file.id },
    { label: output.label },
  );
}

/**
 * Impact on the key outputs of going from one workbook to another. An output
 * that moved also lists its drivers, the edits upstream of it, or why they
 * were not traced. With `focus`, drivers point into the workbooks the Changes
 * view shows instead.
 */
export async function outputImpact(
  core: WorkflowCore,
  fileId: number,
  before: ModelRef,
  after: ModelRef,
  focus?: { before: ModelRef; after: ModelRef },
): Promise<OutputImpact[]> {
  if (core.records.file(fileId).kind !== 'xlsx') return [];
  const outputs = outputSpecs(core, fileId);
  if (!outputs.length) return [];
  return core.results.of('outputImpact', {
    outputs,
    before,
    after,
    ...(focus ? { focus } : {}),
    ...keysFor(core.db, fileId),
  });
}

/** Where each key output sits in a workbook. */
export function outputPositions(
  core: WorkflowCore,
  fileId: number,
  target: ModelRef,
  /** the row keys to place them by, when not the file's today (a merged request's) */
  keys?: readonly RowKey[],
): Promise<OutputPosition[]> {
  const by = keys ?? keysFor(core.db, fileId).rowKeys ?? [];
  return core.results.of('outputPositions', {
    outputs: outputSpecs(core, fileId),
    target,
    ...(by.length ? { rowKeys: by } : {}),
  });
}

/** Values of the key outputs on one version, for the file page. */
export async function outputValues(
  core: WorkflowCore,
  fileId: number,
  versionId: number,
): Promise<Array<{ id: number; label: string; kind: OutputImpact['kind']; reading: Reading }>> {
  const at = { blob: core.records.version(versionId).blob };
  const impacts = await outputImpact(core, fileId, at, at);
  return impacts.map((i) => ({ id: i.id, label: i.label, kind: i.kind, reading: i.after }));
}

/** Move every key output onto a new Main version (called after each merge). */
export async function reanchorOutputs(
  core: WorkflowCore,
  fileId: number,
  newVersionId: number,
): Promise<void> {
  const outputs = keyOutputs(core, fileId);
  if (!outputs.length) return;
  const target = { blob: core.records.version(newVersionId).blob };
  const positions = await outputPositions(core, fileId, target);
  for (const [i, o] of outputs.entries()) {
    const pos = positions[i]?.pos;
    // an output whose cell was deleted keeps its old anchor and reads as "no longer exists"
    if (o.versionId === newVersionId || !pos) continue;
    core.db.keyOutputs.move(o.id, pos, newVersionId);
  }
}
