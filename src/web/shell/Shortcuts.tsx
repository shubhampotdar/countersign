/**
 * The keyboard shortcut sheet: "?" anywhere but in a field opens it, as does the person menu. It
 * lists what the keyboard does where it does something beyond the browser's own keys.
 */
import {
  createContext,
  useContext,
  useEffect,
  useMemo,
  useState,
  type ReactElement,
  type ReactNode,
} from 'react';
import { Modal } from '../components/Modal';
import { isTyping, heldModifier } from '../keyboard';

const SHORTCUTS: { where: string; keys: { keys: string[]; does: string }[] }[] = [
  {
    where: 'Anywhere',
    keys: [
      { keys: ['?'], does: 'This list' },
      { keys: ['Esc'], does: 'Close a menu or a dialog' },
    ],
  },
  {
    where: 'Comparing a workbook',
    keys: [
      { keys: ['j', 'n'], does: 'Next change' },
      { keys: ['k', 'p'], does: 'Previous change' },
    ],
  },
  {
    where: 'In a sheet',
    keys: [
      { keys: ['←', '→', '↑', '↓'], does: 'Move between cells' },
      { keys: ['Home', 'End'], does: 'Start or end of the row (with Ctrl or ⌘: of the sheet)' },
      { keys: ['Page Up', 'Page Down'], does: 'A screenful of rows' },
      { keys: ['Enter'], does: 'Open the cell’s change or comment' },
    ],
  },
  {
    where: 'Editing in the browser',
    keys: [
      { keys: ['Enter'], does: 'Keep what was typed in the formula bar' },
      { keys: ['Esc'], does: 'Put the cell back as it was' },
      { keys: ['Ctrl S', '⌘ S'], does: 'In a document: go back to Save (it does not save)' },
    ],
  },
];

const ShortcutsContext = createContext<() => void>(() => undefined);

/** Opens the shortcut sheet (for the person menu). */
export function useShowShortcuts(): () => void {
  return useContext(ShortcutsContext);
}

export function ShortcutsProvider({ children }: { children: ReactNode }): ReactElement {
  const [open, setOpen] = useState(false);
  useEffect(() => {
    const onKey = (e: KeyboardEvent): void => {
      if (e.key !== '?' || isTyping(e.target) || heldModifier(e)) return;
      e.preventDefault();
      setOpen(true);
    };
    document.addEventListener('keydown', onKey);
    return () => document.removeEventListener('keydown', onKey);
  }, []);
  const show = useMemo(() => () => setOpen(true), []);
  return (
    <ShortcutsContext.Provider value={show}>
      {children}
      {open ? <ShortcutSheet onClose={() => setOpen(false)} /> : null}
    </ShortcutsContext.Provider>
  );
}

function ShortcutSheet({ onClose }: { onClose: () => void }): ReactElement {
  return (
    <Modal
      title="Keyboard shortcuts"
      onClose={onClose}
      footer={
        <button type="button" className="btn" onClick={onClose} data-autofocus>
          Close
        </button>
      }
    >
      {SHORTCUTS.map((group) => (
        <section key={group.where} className="shortcut-group">
          <h3>{group.where}</h3>
          <dl>
            {group.keys.map((row) => (
              <div key={row.does} className="shortcut-row">
                <dt>
                  {row.keys.map((key) => (
                    <kbd key={key}>{key}</kbd>
                  ))}
                </dt>
                <dd>{row.does}</dd>
              </div>
            ))}
          </dl>
        </section>
      ))}
    </Modal>
  );
}
