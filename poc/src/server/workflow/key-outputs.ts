/**
 * Key outputs: the cells a team watches (IRR, DSCR, equity multiple). Each is
 * stored with the version its coordinates refer to and followed through
 * inserted and deleted rows to whichever version is being looked at, so it
 * keeps pointing at the same number as the model changes shape.
 */
import {
  colToLetters,
  mapOutputAnchors,
  type OutputAnchor,
  type OutputImpact,
  outputImpact as computeOutputImpact,
  traceOutputs,
  type WorkbookModel,
} from '../../engine';
import { HttpError } from '../errors';
import type { KeyOutputRow } from '../rows';
import type { WorkflowCore } from './core';

/** A key output's value in one workbook; null when its cell no longer exists there. */
type Reading = OutputImpact['after'];

/** Where a key output sits in one workbook model; null when its cell no longer exists there. */
export interface OutputPosition {
  id: number;
  label: string;
  pos: { sheet: string; r: number; c: number } | null;
}

/** A comparison of key outputs between two states of a workbook, as shown on a page. */
export interface ImpactReport {
  /** merge: Main now vs after merging; draft: starting point vs draft; merged: recorded at merge; since: a locked version vs Main now */
  mode: 'merge' | 'draft' | 'merged' | 'since';
  from: string;
  to: string;
  rows: OutputImpact[];
  note: string | null;
}

export function keyOutputs(core: WorkflowCore, fileId: number): KeyOutputRow[] {
  return core.db.all<KeyOutputRow>(
    'SELECT * FROM key_outputs WHERE file_id = ? ORDER BY position, id',
    fileId,
  );
}

function positionOf(reading: Reading): { sheet: string; r: number; c: number } | null {
  return reading ? { sheet: reading.sheet, r: reading.r, c: reading.c } : null;
}

function anchorOf(o: KeyOutputRow): OutputAnchor {
  return { id: o.id, label: o.label, sheet: o.sheet, r: o.r, c: o.c };
}

/** The workbook model a key output's stored coordinates refer to. */
function anchorModel(core: WorkflowCore, o: KeyOutputRow): Promise<WorkbookModel> {
  return core.models.get('xlsx', core.records.version(o.version_id).blob);
}

/** Follow one key output into another workbook model. */
export async function locateOutput(
  core: WorkflowCore,
  o: KeyOutputRow,
  target: WorkbookModel,
): Promise<OutputAnchor | undefined> {
  const from = await anchorModel(core, o);
  const [mapped] = mapOutputAnchors(from, target, [anchorOf(o)], core.models.diffContext);
  return mapped ?? undefined;
}

export async function addKeyOutput(
  core: WorkflowCore,
  fileId: number,
  o: { sheet: string; r: number; c: number; label: string },
  actor: string,
): Promise<KeyOutputRow | undefined> {
  const { db, records, models } = core;
  const file = records.file(fileId);
  if (file.kind !== 'xlsx') throw new HttpError(400, 'Key outputs apply to workbooks.');
  const label = o.label.trim();
  if (!label) throw new HttpError(400, 'Give the output a label, e.g. “Levered IRR”.');
  const main = records.version(file.main_version_id);
  const model = await models.get('xlsx', main.blob);
  if (!model.sheets.some((s) => s.name === o.sheet))
    throw new HttpError(400, `No sheet named ${o.sheet}`);
  const position = db.scalar(
    'SELECT COALESCE(MAX(position),0)+1 AS n FROM key_outputs WHERE file_id = ?',
    fileId,
  );
  const { id } = db.run(
    'INSERT INTO key_outputs (file_id, label, sheet, r, c, version_id, position, created_by, created_at) VALUES (?,?,?,?,?,?,?,?,?)',
    fileId,
    label,
    o.sheet,
    o.r,
    o.c,
    main.id,
    position,
    actor,
    db.now(),
  );
  records.event(
    'file.key_output_added',
    actor,
    { workspace: file.workspace_id, file: fileId },
    { label, sheet: o.sheet, addr: `${colToLetters(o.c)}${o.r}` },
  );
  return db.get<KeyOutputRow>('SELECT * FROM key_outputs WHERE id = ?', id);
}

export function removeKeyOutput(core: WorkflowCore, id: number, actor: string): void {
  const { db, records } = core;
  const output = db.get<KeyOutputRow>('SELECT * FROM key_outputs WHERE id = ?', id);
  if (!output) throw new HttpError(404, 'Key output not found');
  db.run('DELETE FROM key_outputs WHERE id = ?', id);
  const file = records.file(output.file_id);
  records.event(
    'file.key_output_removed',
    actor,
    { workspace: file.workspace_id, file: file.id },
    { label: output.label },
  );
}

/**
 * Impact on the key outputs of going from one workbook model to another.
 * Anchors are followed from the version they were recorded on, so they
 * survive inserted and deleted rows. An output that moved also lists its
 * drivers: the edits upstream of it, in the old or the new workbook.
 */
export async function outputImpact(
  core: WorkflowCore,
  fileId: number,
  before: WorkbookModel,
  after: WorkbookModel,
): Promise<OutputImpact[]> {
  const { records, models } = core;
  if (records.file(fileId).kind !== 'xlsx') return [];
  const outputs = keyOutputs(core, fileId);
  if (!outputs.length) return [];
  // outputs recorded on the same version share one anchor model
  const byVersion = new Map<number, KeyOutputRow[]>();
  for (const o of outputs) byVersion.set(o.version_id, [...(byVersion.get(o.version_id) ?? []), o]);
  const impactById = new Map<number, OutputImpact>();
  for (const [versionId, group] of byVersion) {
    const from = await models.get('xlsx', records.version(versionId).blob);
    const impacts = computeOutputImpact(
      from,
      group.map(anchorOf),
      before,
      after,
      models.diffContext,
    );
    for (const impact of impacts) impactById.set(impact.id, impact);
  }
  const rows = outputs.flatMap((o) => impactById.get(o.id) ?? []);
  if (before === after || !rows.some((r) => r.changed)) return rows;
  const traced = traceOutputs(
    before,
    after,
    models.workbookDiff(before, after),
    rows
      .filter((r) => r.changed)
      .map((r) => ({ id: r.id, before: positionOf(r.before), after: positionOf(r.after) })),
  );
  return rows.map((r) => (r.changed ? { ...r, drivers: traced.get(r.id) ?? [] } : r));
}

/** Where each key output sits in a workbook model. */
export async function outputPositions(
  core: WorkflowCore,
  fileId: number,
  model: WorkbookModel,
): Promise<OutputPosition[]> {
  const positions: OutputPosition[] = [];
  for (const o of keyOutputs(core, fileId)) {
    const mapped = await locateOutput(core, o, model);
    positions.push({
      id: o.id,
      label: o.label,
      pos: mapped ? { sheet: mapped.sheet, r: mapped.r, c: mapped.c } : null,
    });
  }
  return positions;
}

/** Values of the key outputs on one version, for the file page. */
export async function outputValues(
  core: WorkflowCore,
  fileId: number,
  versionId: number,
): Promise<Array<{ id: number; label: string; kind: OutputImpact['kind']; reading: Reading }>> {
  const model = await core.models.get('xlsx', core.records.version(versionId).blob);
  const impacts = await outputImpact(core, fileId, model, model);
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
  const target = await core.models.get('xlsx', core.records.version(newVersionId).blob);
  for (const o of outputs) {
    if (o.version_id === newVersionId) continue;
    const mapped = await locateOutput(core, o, target);
    // an output whose cell was deleted keeps its old anchor and reads as "no longer exists"
    if (!mapped) continue;
    core.db.run(
      'UPDATE key_outputs SET sheet = ?, r = ?, c = ?, version_id = ? WHERE id = ?',
      mapped.sheet,
      mapped.r,
      mapped.c,
      newVersionId,
      o.id,
    );
  }
}

/** Two workbook models an impact compares: before and after. */
export interface ModelPair {
  before: WorkbookModel;
  after: WorkbookModel;
}

/**
 * Move each driver's "where to look" from the models an impact compares to
 * the models the Changes view shows (they differ when Main moved on since the
 * draft started). A driver that cannot be placed keeps no link.
 */
export function refocusDrivers(
  core: WorkflowCore,
  rows: OutputImpact[],
  from: ModelPair,
  to: ModelPair,
): OutputImpact[] {
  if (from.after === to.after && from.before === to.before) return rows;
  return rows.map((row) => {
    if (!row.drivers) return row;
    const drivers = row.drivers.map((driver) => {
      const focus = driver.focus;
      if (!focus) return driver;
      const onOldSide = focus.side === 'old';
      const context = onOldSide
        ? core.models.diffContext(from.before, to.before)
        : core.models.diffContext(from.after, to.after);
      const transform = context.transforms.get(focus.sheet.toLowerCase());
      const r = transform?.rows.get(focus.r);
      const c = transform?.cols.get(focus.c);
      if (!transform?.newName || !r || !c) return { ...driver, focus: undefined };
      return { ...driver, focus: { ...focus, sheet: transform.newName, r, c } };
    });
    return { ...row, drivers };
  });
}
