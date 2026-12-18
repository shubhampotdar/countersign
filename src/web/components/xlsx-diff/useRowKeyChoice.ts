/**
 * Keeping the column a sheet's rows are matched by (R3, E5) with the file: for someone who may
 * contribute to the workspace (the server allows owners and editors; viewers and reviewers only
 * read), and then the comparison is asked for again: it says itself whether it matched the rows by
 * that column. The keys kept with the file are read too, so a key the comparison did not use is
 * still shown, and can be cleared (nineteenth look, must 2).
 */
import { useCallback, useMemo } from 'react';
import { getRowKeys, setRowKey } from '../../../shared/api/files';
import type { WorkspaceAccess } from '../../../shared/api/members';
import { can } from '../../access';
import { call } from '../../api/call';
import { useApi } from '../../api/hooks';

/**
 * Keeps a sheet's key column (null: none); a failure is thrown. `saved` gives the column kept
 * with the file for a sheet (null: none), or undefined while the keys are not known.
 */
export type PickRowKey = ((sheet: string, column: number | null) => Promise<void>) & {
  saved: (sheet: string) => number | null | undefined;
};

export function useRowKeyChoice(
  fileId: number | null | undefined,
  /** the person's access to the file's workspace, not to one draft or change request in it */
  access: WorkspaceAccess | null | undefined,
  compareAgain: () => void,
): PickRowKey | undefined {
  const allowed = fileId !== null && fileId !== undefined && access && can(access, 'contribute');
  const keys = useApi(getRowKeys, allowed ? { params: { id: fileId } } : null);
  const { reload: readKeysAgain, data } = keys;
  const pick = useCallback(
    async (sheet: string, column: number | null): Promise<void> => {
      if (fileId === null || fileId === undefined) return;
      await call(setRowKey, { params: { id: fileId }, body: { sheet, column } });
      readKeysAgain();
      compareAgain();
    },
    [fileId, compareAgain, readKeysAgain],
  );
  const choice = useMemo<PickRowKey>(
    () =>
      Object.assign((sheet: string, column: number | null) => pick(sheet, column), {
        // a sheet is named in any letters, as Excel does
        saved: (sheet: string): number | null | undefined =>
          data
            ? (data.rowKeys.find((k) => k.sheet.toLowerCase() === sheet.toLowerCase())?.column ??
              null)
            : undefined,
      }),
    [pick, data],
  );
  return allowed ? choice : undefined;
}
