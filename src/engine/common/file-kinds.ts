/**
 * The kinds of file Countersign keeps, by name: the one table every part of
 * the tree decides a file's kind from (engine, command line, server, web,
 * scripts, sweeps, the bar). A macro workbook (.xlsm) is a workbook: read,
 * compared, merged and written as one, its macros kept (macros.ts).
 *
 * It imports nothing, so a thread that must not load the engine (the
 * server's request thread, the browser) can use it.
 * `tests/engine/file-kinds.test.ts` holds every list in the tree to it.
 */

/** The kinds, as the engine names them (`FileKind`). */
export type KnownKind = 'xlsx' | 'docx';

interface KindInfo {
  /** extensions, lower-case, without the dot; the first is the kind's own */
  extensions: readonly string[];
  /** what a person is asked for: "workbook (.xlsx, .xlsm)" */
  noun: string;
  /** the media type of a download, by extension */
  mime: Readonly<Record<string, string>>;
}

export const FILE_KINDS: Readonly<Record<KnownKind, KindInfo>> = {
  xlsx: {
    extensions: ['xlsx', 'xlsm'],
    noun: 'workbook (.xlsx, .xlsm)',
    mime: {
      xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
    },
  },
  docx: {
    extensions: ['docx'],
    noun: 'document (.docx)',
    mime: {
      docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    },
  },
};

const extensionOf = (name: string): string => {
  const dot = name.lastIndexOf('.');
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase();
};

/** The kind of file a name refers to, from its extension; null when it is none Countersign keeps. */
export function kindFromName(name: string): KnownKind | null {
  const ext = extensionOf(name);
  for (const kind of Object.keys(FILE_KINDS) as KnownKind[])
    if (FILE_KINDS[kind].extensions.includes(ext)) return kind;
  return null;
}

/** Whether a name is a file of `kind` (`'xlsx'`: a workbook, macros or not). */
export function isKind(name: string, kind: KnownKind): boolean {
  return kindFromName(name) === kind;
}

/** The media type of a file by its name, for a download; the kind's own when the name has no known extension. */
export function mimeOf(name: string, kind: KnownKind): string {
  const info = FILE_KINDS[kind];
  return info.mime[extensionOf(name)] ?? info.mime[info.extensions[0]];
}

/** An upload's `accept`: every extension of `kinds` (all when none given), dotted, comma-joined. */
export function acceptFor(...kinds: KnownKind[]): string {
  const chosen = kinds.length ? kinds : (Object.keys(FILE_KINDS) as KnownKind[]);
  return chosen.flatMap((kind) => FILE_KINDS[kind].extensions.map((ext) => `.${ext}`)).join(',');
}
