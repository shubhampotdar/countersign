/**
 * Edits kept from before (the tab was closed, the page reloaded, or the person left and came back)
 * are put back in the editor. A line says so, so nobody takes them for the file as saved.
 */
import type { ReactElement } from 'react';
import { History } from 'lucide-react';

export function KeptEditsBack({
  what,
}: {
  /** "3 changes", "1 paragraph" */ what: string;
}): ReactElement {
  return (
    <output className="banner info small mb" data-testid="edits-restored">
      <History size={15} /> Your unsaved edits from before are back ({what}). Save them when you are
      ready, or discard them.
    </output>
  );
}
