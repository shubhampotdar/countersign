/**
 * Said where people type, once the browser has refused to keep what they type (its storage is
 * full or turned off): the page still works, but a reload would lose the text. Nothing while
 * storage works.
 */
import { useSyncExternalStore, type ReactElement } from 'react';
import { keptFailing, onKeptFailing } from '../kept';

export const NOT_KEPT =
  'This browser is not keeping what you type here (its storage is full or turned off): reloading the page will lose it.';

export function useKeptFailing(): boolean {
  return useSyncExternalStore(onKeptFailing, keptFailing);
}

export function NotKeptNote(): ReactElement | null {
  const failing = useKeptFailing();
  if (!failing) return null;
  return (
    <output className="banner warn small" data-testid="not-kept">
      {NOT_KEPT}
    </output>
  );
}
