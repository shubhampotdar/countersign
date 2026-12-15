import { kindFromName } from './file-kinds';
/** "1 conflict", "2 conflicts". */
export function plural(n: number, noun: string): string {
  return `${n} ${noun}${n === 1 ? '' : 's'}`;
}

/** Text as a sentence: trimmed, ending with a full stop unless it already ends a sentence. */
export function sentence(text: string): string {
  const trimmed = text.trim();
  return !trimmed || /[.!?]$/.test(trimmed) ? trimmed : `${trimmed}.`;
}

/** A file name safe to offer in a download on any operating system. */
export function safeFileName(name: string): string {
  return name.replace(/[/\\?%*:|"<>]/g, '-');
}

/** A file name without its extension, when it is one of a kind kept (file-kinds.ts); otherwise the name. */
export function stem(name: string): string {
  return kindFromName(name) ? name.replace(/\.[^.]+$/, '') : name;
}
