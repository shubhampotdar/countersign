/**
 * While edits are being put on a newer version and saved, typing waits. The version they land on
 * has its own rows and paragraphs (inserted, deleted, moved), so a cell or paragraph typed meanwhile
 * has no place there that its address on screen could be trusted to find: carried over by address,
 * it would land on another row. So nothing is typed until the save is done (and the editor opens
 * on the saved version) or it fails (and typing opens again here).
 */
import type { ReactElement } from 'react';
import { PauseCircle } from 'lucide-react';
import type { VersionView } from '../../../shared/api/records';
import { versionNameInText } from '../../version-names';

/**
 * The version a pending save puts the edits on, when it is not the one they are saved on as made
 * (`savingOn`): null when no such save is pending, so typing is open.
 */
export function puttingOn(
  pendingOn: number | null,
  savingOn: number,
  newer: VersionView | null,
): VersionView | 'unnamed' | null {
  if (pendingOn === null || pendingOn === savingOn) return null;
  return newer?.id === pendingOn ? newer : 'unnamed';
}

export function TypingHeld({ onto }: { onto: VersionView | 'unnamed' }): ReactElement {
  const name = onto === 'unnamed' ? 'the newer version' : versionNameInText(onto);
  return (
    <output className="banner info small mb" data-testid="typing-held">
      <PauseCircle size={15} aria-hidden /> Typing is paused while your edits are put on {name} and
      saved: its rows and paragraphs are not the ones shown here, so anything typed now could land
      in the wrong place. Once it is saved, the editor opens on the new version.
    </output>
  );
}
