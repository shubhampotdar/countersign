/**
 * The evidence pack of a change request: one JSON document saying what
 * changed, who reviewed which exact bytes, what the checks found, how each
 * conflict was decided and how the merge was verified, for an auditor who
 * has neither the app nor the files.
 */
import { z } from 'zod';
import { KEY_NOT_USED_REASONS } from '../../engine/browser';
import { Id, IdParam, QueryFlag, Timestamp, UserId } from './common';
import { endpoint } from './endpoint';
import { CheckFinding, FileKind, SelfCheck } from './engine';
import { EventData, RequestStatus } from './records';

/**
 * Why a column a person chose could not match a sheet's rows: the engine's own list
 * (`SheetDiff.rowMatching.keyNotUsed.why`), so the schema takes every reason it gives. The
 * server gives each a sentence (tasks/comparing.ts).
 */
export { KEY_NOT_USED_REASONS };
export type KeyNotUsedReason = (typeof KEY_NOT_USED_REASONS)[number];

export const EvidencePerson = z.object({ id: UserId, name: z.string(), title: z.string() });
export type EvidencePerson = z.infer<typeof EvidencePerson>;

export const EvidenceVersionRef = z.object({
  id: z.number().int(),
  label: z.string(),
  number: z.number().int(),
  sha256: z.string(),
  size: z.number().int(),
});
export type EvidenceVersionRef = z.infer<typeof EvidenceVersionRef>;

const CellSide = z.object({
  value: z.string(),
  formula: z.string().nullable(),
  /** the number format, where the cell has one */
  numberFormat: z.string().optional(),
});

export const EvidenceCellChange = z.object({
  sheet: z.string(),
  cell: z.string(),
  wasCell: z.string().optional(),
  label: z.string().nullable(),
  /**
   * "input changed", "formula changed", "formula replaced by a typed value",
   * "formatting changed" or "value recalculated" (packs made before
   * the last two were listed counted them only)
   */
  type: z.string(),
  /** the formatting changed as well as the content */
  formatToo: z.literal(true).optional(),
  before: CellSide,
  after: CellSide,
  /** a value was cut to TEXT_SHOWN characters */
  clipped: z.literal(true).optional(),
});
export type EvidenceCellChange = z.infer<typeof EvidenceCellChange>;

export const EvidenceStructuralChange = z.object({
  kind: z.string(),
  sheet: z.string(),
  from: z.string().optional(),
  index: z.number().optional(),
  label: z.string().nullable().optional(),
  /** a line holding something added past the end of the earlier data, not inserted among it */
  atEnd: z.literal(true).optional(),
});
export type EvidenceStructuralChange = z.infer<typeof EvidenceStructuralChange>;

/** A change to something besides cells and paragraphs: a defined name, a note, a rule, a header. */
export const EvidenceItemChange = z.object({
  kind: z.string(),
  label: z.string(),
  change: z.enum(['added', 'removed', 'changed']),
  before: z.string().nullable(),
  after: z.string().nullable(),
  sheet: z.string().nullable(),
  /** the item's identity, the same in both versions */
  key: z.string().optional(),
  /** a cell or range on `sheet` */
  address: z.string().optional(),
  /** footnotes and endnotes: the paragraph that refers to it */
  block: z.number().int().optional(),
  /** a value was cut to TEXT_SHOWN characters */
  clipped: z.literal(true).optional(),
});
export type EvidenceItemChange = z.infer<typeof EvidenceItemChange>;

export const EvidenceParagraphChange = z.object({
  change: z.string(),
  section: z.string().nullable(),
  before: z.string().nullable(),
  after: z.string().nullable(),
  /** the paragraph's formatting changed beyond its style (bold, alignment, numbering, spacing …) */
  formatChanged: z.literal(true).optional(),
  /** the paragraph's style changed */
  styleChanged: z.literal(true).optional(),
  /** a value was cut to TEXT_SHOWN characters */
  clipped: z.literal(true).optional(),
});
export type EvidenceParagraphChange = z.infer<typeof EvidenceParagraphChange>;

const Person = EvidencePerson.nullable();
const VersionRef = EvidenceVersionRef.nullable();

/** A conflict the merge decided, as the pack and `GET /change-requests/:id/conflicts/:conflictId` give it. */
export const EvidenceConflict = z.object({
  /** the conflict's id, to fetch it whole; absent from packs made before it was given */
  id: z.string().optional(),
  /** the engine's kind: cell, row-replace, paragraph-replace, item, … */
  kind: z.string(),
  location: z.string(),
  label: z.string().nullable(),
  problem: z.string(),
  startingPoint: z.string().nullable(),
  main: z.string().nullable(),
  draft: z.string().nullable(),
  decision: z.string(),
  /**
   * the label of the option chosen, as the card showed it ("Where the draft moved it"); absent for
   * a typed value and in packs made before it was kept
   */
  decisionLabel: z.string().optional(),
  /** who decided, named as they were when they decided: a rename later changes no evidence */
  decidedBy: Person,
  decidedAt: Timestamp,
  /** a value was cut to TEXT_SHOWN characters: the whole is fetched by `id` */
  clipped: z.literal(true).optional(),
});
export type EvidenceConflict = z.infer<typeof EvidenceConflict>;

/**
 * The instance's Ed25519 signature over the pack's canonical JSON (RFC 8785)
 * without this field (D17). `countersign verify-evidence` checks it offline;
 * the instance's public key is in `GET /instance` as `evidenceKey`.
 */
export const EvidenceSignature = z.object({
  algorithm: z.literal('Ed25519'),
  canonicalization: z.string(),
  /** `sha256:` and the hex SHA-256 of the public key's DER encoding */
  keyId: z.string(),
  /** PEM */
  publicKey: z.string(),
  /** base64 */
  value: z.string(),
});
export type EvidenceSignature = z.infer<typeof EvidenceSignature>;

export const EvidencePack = z.object({
  format: z.string(),
  generatedAt: Timestamp,
  generatedBy: Person,
  generator: z.string(),
  changeRequest: z.object({
    number: z.number().int(),
    title: z.string(),
    reason: z.string().nullable(),
    status: RequestStatus,
    workspace: z.string(),
    /** for links back to the workspace and the file in this instance */
    workspaceId: Id,
    file: z.string(),
    fileId: Id,
    fileType: FileKind,
    author: Person,
    openedAt: Timestamp,
    mergedAt: Timestamp.nullable(),
    mergedBy: Person,
    draft: z.string(),
  }),
  fileHashes: z.object({
    algorithm: z.string(),
    startingPoint: VersionRef,
    finalDraftVersion: VersionRef,
    mainBeforeMerge: VersionRef,
    mergedMain: VersionRef,
  }),
  whatChanged: z.object({
    summary: z.string(),
    /**
     * how many changes the comparison lists, as every page and list counts
     * them (the engine's count); absent from packs made before it was given
     */
    changes: z.number().int().min(0).optional(),
    recalculatedCells: z.number().int().optional(),
    /** workbooks */
    cells: z.array(EvidenceCellChange).optional(),
    structural: z.array(EvidenceStructuralChange).optional(),
    /** documents */
    paragraphs: z.array(EvidenceParagraphChange).optional(),
    /** defined names, notes, rules, sheet order and visibility, tables; headers, footers and notes */
    items: z.array(EvidenceItemChange),
    /**
     * what else differs that no list above has an entry for, one phrase each
     * ("column widths on Sales"); absent from packs made before it was given
     */
    alsoDifferent: z.array(z.string()).optional(),
    /**
     * what the comparison did not cover, one sentence each: what was reviewed
     * is no more than this pack says
     */
    notices: z.array(z.string()),
    /** cells whose formulas could not be recalculated, so their values may be out of date */
    notRecalculated: z.array(z.string()),
    /** no longer given: packs made before it was replaced by `rowsMatchedByKey` may hold it */
    rowKeys: z.array(z.object({ sheet: z.string(), column: z.number().int() })).optional(),
    /**
     * the sheets the comparison above matched rows by a key column ("Match rows by…"), as it
     * reported them: for a merged request, as recorded with the merge when it was made. The
     * column (1-based) and its header, and `named`: true when the person chose the column ("Match
     * rows by…"), false when the comparison found it itself (absent from merges recorded before
     * it was kept). Absent when every sheet's rows were matched by what they hold; never the
     * file's setting alone
     */
    rowsMatchedByKey: z
      .array(
        z.object({
          sheet: z.string(),
          column: z.number().int().min(1),
          header: z.string(),
          named: z.boolean().optional(),
        }),
      )
      .optional(),
    /**
     * a workbook's: how the comparison above matched each sheet's rows, as the engine reported
     * it: by what they hold (`content`), partly by position when its work budget ran out
     * (`position`), or by a key column (`key`, named in `rowsMatchedByKey`); `uncertainRows` counts the earlier version's rows another matching, about as
     * likely, reads as a different record. Each sheet paired by the comparison; absent for a
     * document, and from packs made before it was given
     */
    rowMatching: z
      .array(
        z.object({
          sheet: z.string(),
          by: z.enum(['content', 'position', 'key']),
          uncertainRows: z.number().int().min(0),
          /**
           * a column a person chose to match this sheet's rows by that the comparison could not
           * use, and why: a value in it more than once (`repeats`), a record with nothing in it
           * (`empty`), no records in the sheet (`missing`), no value in both versions (`unmatched`),
           * it numbers the rows, saying where a row stands rather than which record (`numbering`), or
           * its cells are formulas, whose values follow other cells rather than the record (`formulas`); the rows were then matched as `by` says. Absent when the chosen
           * column was used or none was chosen, and for merges recorded before it was kept
           */
          keyNotUsed: z
            .object({
              /** 1-based, as in `rowsMatchedByKey` */
              column: z.number().int().min(1),
              header: z.string(),
              why: z.enum(KEY_NOT_USED_REASONS),
            })
            .optional(),
        }),
      )
      .optional(),
  }),
  keyOutputImpact: z
    .object({
      comparison: z.string(),
      outputs: z.array(
        z.object({
          output: z.string(),
          cell: z.string().nullable(),
          before: z.string().nullable(),
          after: z.string().nullable(),
          change: z.string(),
          bps: z.number().nullable(),
        }),
      ),
      note: z.string().nullable(),
    })
    .nullable(),
  rules: z.object({
    requiredApprovals: z.number().int(),
    checksMustPass: z.boolean(),
    approvalsDismissedOnNewVersion: z.boolean(),
    impactRule: z.string().nullable(),
    impactRuleTriggeredBy: z.array(z.string()),
    impactRuleSatisfied: z.boolean().optional(),
  }),
  versions: z.array(
    z.object({
      version: z.number().int(),
      author: Person,
      at: Timestamp,
      message: z.string(),
      how: z.string(),
      originalFileName: z.string().nullable(),
      sha256: z.string(),
      size: z.number().int(),
    }),
  ),
  reviews: z.array(
    z.object({
      reviewer: Person,
      decision: z.string(),
      at: Timestamp,
      comment: z.string().nullable(),
      reviewedVersion: VersionRef,
      sha256: z.string().nullable(),
      matchesFinalDraft: z.boolean(),
      dismissed: z.boolean(),
      dismissedReason: z.string().nullable(),
      dismissedAt: Timestamp.nullable(),
      /**
       * whether the approval counted at the merge (before one, now): null for a review that is not
       * an approval, or for a merge recorded before this was kept
       */
      countedAtMerge: z.boolean().nullable(),
      /** why it did not count, in the server's words */
      notCountedReason: z.string().nullable(),
    }),
  ),
  checks: z.array(
    z.object({
      check: z.string(),
      key: z.string(),
      result: z.string(),
      summary: z.string(),
      findings: z.array(CheckFinding),
      ranOn: VersionRef,
      runner: z.string(),
      startedAt: Timestamp,
      completedAt: Timestamp.nullable(),
    }),
  ),
  /** the first ENTRIES_SHOWN of the merge's decided conflicts, clipped; `cut.conflicts` says how many in all */
  conflicts: z.array(EvidenceConflict),
  merge: z
    .object({
      at: Timestamp,
      by: Person,
      writer: z.string(),
      notices: z.array(z.string()),
      /**
       * what the merged file does not hold: parts a rebuild dropped ("1 chart"), and
       * sentences naming draft changes the merge could not carry, whichever writer wrote it
       */
      lost: z.array(z.string()).optional(),
      /** cells written with their old value, which may be out of date */
      notRecalculated: z.array(z.string()).optional(),
      /**
       * what a side changed that the merged file does not have, by place (not blocking): at
       * most NOT_CARRIED_SHOWN of them, and how many in all; absent when not known
       */
      notCarried: z.array(z.string()).optional(),
      /** how many things in all, as the engine counts them: one entry can name several */
      notCarriedCount: z.number().int().min(0).optional(),
      /** checks run on Main and the merged file read back */
      checksAtMerge: z
        .array(
          z.object({ check: z.string(), key: z.string(), result: z.string(), summary: z.string() }),
        )
        .optional(),
      selfCheck: SelfCheck.nullable(),
      /**
       * a merge of documents: true when two edits to different sentences of one paragraph were
       * combined, false when each such paragraph was asked about (the workspace's setting as the
       * merge was made); absent for a workbook, and for a merge recorded before it was kept
       */
      combineWords: z.boolean().optional(),
      refusedAttempts: z.array(
        z.object({
          at: Timestamp,
          by: Person,
          residue: z.array(z.string()),
          /** the engine's way through, when it had one for what made the file fail */
          wayThrough: z.string().optional(),
        }),
      ),
    })
    .nullable(),
  comments: z.object({ threads: z.number().int(), resolved: z.number().int() }),
  auditTrail: z.array(z.object({ at: Timestamp, by: Person, event: z.string(), data: EventData })),
  /**
   * the lists cut to their first ENTRIES_SHOWN entries (shared/api/bounds.ts), by where they
   * are in the pack ("conflicts", "whatChanged.cells", "merge.notices", …), each with how many
   * it has; text anywhere in the pack is clipped to TEXT_SHOWN characters. Absent when nothing
   * was cut, and from packs made before lists were bounded
   */
  cut: z.record(z.string(), z.number().int().min(0)).optional(),
  /**
   * beside each count in `cut`, signed with the pack: the SHA-256 of the whole list, entries
   * unclipped (shared/api/evidence-digest.ts: each entry's canonical JSON hashed, the hashes in
   * order hashed). The pages of `getEvidenceList` check against it (`checkEvidenceList`)
   */
  cutDigests: z.record(z.string(), z.string()).optional(),
  signature: EvidenceSignature,
});
export type EvidencePack = z.infer<typeof EvidencePack>;

/** How many evidence packs one person may ask for in a while; past it, 429 with Retry-After. */
export const EVIDENCE_PACKS_PER_PERSON = { max: 60, minutes: 1 };

/** With `?download=1` the same pack is sent as a file to save, named for the change request. */
export const getEvidence = endpoint({
  method: 'GET',
  path: '/change-requests/:id/evidence',
  summary: 'The evidence pack of a change request',
  access: 'user',
  params: z.object({ id: IdParam }),
  query: z.object({ download: QueryFlag }),
  response: EvidencePack,
  // `generatedBy`: the one who asks
  namesCaller: true,
});

/** How many pages of the lists evidence packs cut one person may ask for in a while. */
export const EVIDENCE_PAGES_PER_PERSON = { max: 300, minutes: 1 };

/**
 * One of the lists an evidence pack cut (a key of its `cut`: "conflicts", "whatChanged.cells",
 * "checks[0].findings", …), ENTRIES_SHOWN entries at a time from `from`: with the pack's first
 * page, every entry of every list can be read, so the pack is complete. Entries are as the pack
 * shows them, each value clipped to TEXT_SHOWN characters (`clipped: true` where the pack marks
 * it). The same read access as the pack; a list this request's pack does not have is not found.
 * Each person may ask for EVIDENCE_PAGES_PER_PERSON pages; past it, 429 with Retry-After.
 */
export const getEvidenceList = endpoint({
  method: 'GET',
  path: '/change-requests/:id/evidence/list',
  summary: 'A page of one list of a change request’s evidence pack',
  access: 'user',
  params: z.object({ id: IdParam }),
  query: z.object({
    section: z.string().min(1).max(100),
    from: z
      .string()
      .regex(/^\d{1,7}$/, 'must be a whole number')
      .transform(Number)
      .pipe(z.number().int().min(0).max(9_999_999))
      .default(0),
  }),
  response: z.object({
    section: z.string(),
    from: z.number().int().min(0),
    /** how many entries the list has in all: the pack's `cut[section]` */
    count: z.number().int().min(0),
    /** up to ENTRIES_SHOWN of them, from `from`; none at or past `count` */
    entries: z.array(z.unknown()),
    /** each entry's hash, whole (`entryHash`): what the pack's `cutDigests` is made from */
    hashes: z.array(z.string()),
    /** the indexes, in `entries`, of entries shown clipped, whose text cannot be checked here */
    clipped: z.array(z.number().int().min(0)),
  }),
});
