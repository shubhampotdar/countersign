/** What the parts of a version preview share: its height, a new key output, the selection. */
import { useState } from 'react';

/** The preview fills the window below the page header and tabs. */
export const PREVIEW_HEIGHT = 'calc(100vh - 250px)';

export interface NewKeyOutput {
  sheet: string;
  r: number;
  c: number;
  label: string;
}

/**
 * A selection made in one version means nothing in another: forget it when
 * the version changes (during render, so the stale selection is never shown).
 */
export function useSelectionFor<T>(versionId: number): [T | null, (selection: T | null) => void] {
  const [state, setState] = useState<{ versionId: number; selection: T | null }>({
    versionId,
    selection: null,
  });
  const selection = state.versionId === versionId ? state.selection : null;
  const select = (next: T | null): void => setState({ versionId, selection: next });
  return [selection, select];
}
