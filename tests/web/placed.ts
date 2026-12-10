/** What placing a returned copy answers, for tests of the dialog that reads one. */
import type { PlacedCopy } from '../../src/shared/api/files';

export const PLACED: PlacedCopy = {
  token: 'a'.repeat(43),
  how: 'guess',
  similarity: 0.9,
  stamp: null,
  foreignStamp: null,
  version: {
    id: 11,
    number: 3,
    draftId: null,
    tag: null,
    locked: false,
    createdAt: '2026-12-01T09:00:00.000Z',
    label: 'Main version 3',
  },
  draft: null,
  isCurrentMain: true,
  mainNumber: 3,
  summary: '2 cells changed',
  unchanged: false,
  suggestion: 'new-draft',
  originalName: 'Model.xlsx',
};
