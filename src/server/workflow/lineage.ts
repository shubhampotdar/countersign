/**
 * Which versions a stored file can be shown to descend from, and so whose
 * "not recalculated" marks it inherits. The file decides, not the request:
 * the version the route names (a draft's head, a placed copy's match), and
 * the version its stamp names when this installation signed the stamp and the
 * version still holds the bytes it was stamped from. That version may be in
 * any draft, file or workspace: inheriting reveals nothing but cell addresses
 * in the file being stored. Each parent's marks are then filtered against
 * that parent (work/tasks/marks.ts).
 */
import type { FileKind } from '../../engine';
import type { VersionRow } from '../db/tables/versions';
import { modelRef } from '../work/model-ref';
import type { WorkflowCore } from './core';

/** The parents of the file stored as `blob`: `named` (if any), and the one its verified stamp names. */
export async function lineage(
  core: WorkflowCore,
  kind: FileKind,
  blob: string,
  named: VersionRow | null,
): Promise<VersionRow[]> {
  const parents = named ? [named] : [];
  // marks are kept for workbooks only
  if (kind !== 'xlsx') return parents;
  const reading = await core.engine.run('stampOf', {
    blob,
    secret: core.db.instanceKeys.get('stamp-hmac'),
  });
  if (!reading?.verified) return parents;
  const stamped = core.db.versions.get(reading.stamp.versionId);
  if (stamped && stamped.blob === reading.stamp.sha256 && !parents.some((p) => p.id === stamped.id))
    parents.push(stamped);
  return parents;
}

/** The marks of the file stored as `blob`: what its writer listed, and what it inherits. */
export async function marksFor(
  core: WorkflowCore,
  kind: FileKind,
  blob: string,
  parents: readonly VersionRow[],
  written: readonly string[] = [],
): Promise<string[]> {
  return core.engine.run('marksOf', {
    kind,
    blob,
    parents: parents.map((p) => modelRef(p)),
    written: [...written],
  });
}
