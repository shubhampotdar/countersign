/**
 * What a version is called: a draft's versions are numbered apart from Main's, so a bare
 * "Version 4" next to "Version 1" can mean two different files' worth of history. Each name says
 * whose version it is.
 */
import { T } from '../shared/glossary';

interface Numbered {
  number: number;
  /** null for a version on Main */
  draftId: number | null;
}

/** "Draft version 3", or "Main version 4" for a version on Main. */
export function versionName(version: Numbered): string {
  return version.draftId === null
    ? `${T.main} version ${version.number}`
    : `Draft version ${version.number}`;
}

/** As `versionName`, inside a sentence: "draft version 3", "Main version 4". */
export function versionNameInText(version: Numbered): string {
  const name = versionName(version);
  return version.draftId === null ? name : name.charAt(0).toLowerCase() + name.slice(1);
}
