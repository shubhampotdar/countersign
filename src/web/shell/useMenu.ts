/** A menu that drops from a button: open and closed, closed by a click elsewhere or by Escape. */
import { useEffect, useId, useRef, useState, type RefObject } from 'react';

export interface MenuState {
  open: boolean;
  toggle: () => void;
  close: () => void;
  /** the element holding the button and the menu: a click outside it closes the menu */
  ref: RefObject<HTMLDivElement | null>;
  /** the button, which gets the focus back when Escape closes the menu */
  buttonRef: RefObject<HTMLButtonElement | null>;
  menuId: string;
}

export function useMenu(): MenuState {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement>(null);
  const buttonRef = useRef<HTMLButtonElement>(null);
  const menuId = useId();
  useEffect(() => {
    if (!open) return;
    const closeOnOutsideClick = (e: MouseEvent): void => {
      if (ref.current && e.target instanceof Node && !ref.current.contains(e.target)) {
        setOpen(false);
      }
    };
    const closeOnEscape = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape') return;
      setOpen(false);
      buttonRef.current?.focus();
    };
    document.addEventListener('mousedown', closeOnOutsideClick);
    document.addEventListener('keydown', closeOnEscape);
    return () => {
      document.removeEventListener('mousedown', closeOnOutsideClick);
      document.removeEventListener('keydown', closeOnEscape);
    };
  }, [open]);
  return {
    open,
    toggle: () => setOpen((wasOpen) => !wasOpen),
    close: () => setOpen(false),
    ref,
    buttonRef,
    menuId,
  };
}
