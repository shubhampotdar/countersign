/**
 * Keeping the column a sheet's rows are matched by (R3, E5) with the file: for someone who may
 * contribute to the workspace (the server allows owners and editors; viewers and reviewers only
 * read), and then the comparison is asked for again: it says itself whether it matched the rows by
 * that column. Offered only where the comparison lists columns that could key the rows (E5).
 */
import { useCallback } from 'react';
import { setRowKey } from '../../../shared/api/files';
import type { WorkspaceAccess } from '../../../shared/api/members';
import { can } from '../../access';
import { call } from '../../api/call';

/** Keeps a sheet's key column (null: match by what the rows hold); a failure is thrown. */
export type PickRowKey = (sheet: string, column: number | null) => Promise<void>;

export function useRowKeyChoice(
  fileId: number | null | undefined,
  /** the person's access to the file's workspace, not to one draft or change request in it */
  access: WorkspaceAccess | null | undefined,
  compareAgain: () => void,
): PickRowKey | undefined {
  const pick = useCallback<PickRowKey>(
    async (sheet, column) => {
      if (fileId === null || fileId === undefined) return;
      await call(setRowKey, { params: { id: fileId }, body: { sheet, column } });
      compareAgain();
    },
    [fileId, compareAgain],
  );
  return fileId !== null && fileId !== undefined && access && can(access, 'contribute')
    ? pick
    : undefined;
}
