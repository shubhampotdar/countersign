/**
 * Where a paragraph both sides moved would go, by its option (`paramove|`): the engine sends the
 * nearest paragraph before and after that side's destination, so a person can tell the two places
 * apart without opening either document. The shared option type does not declare `place` yet, so it
 * is read here with care; an older answer has none, and its option keeps its label alone.
 */
interface Place {
  after?: string;
  before?: string;
}

const textOr = (value: unknown): string | undefined =>
  typeof value === 'string' && value.trim() ? value : undefined;

function placeOf(option: object): Place | null {
  if (!('place' in option)) return null;
  const { place } = option;
  if (typeof place !== 'object' || place === null) return null;
  const after = textOr((place as Record<string, unknown>).after);
  const before = textOr((place as Record<string, unknown>).before);
  return after || before ? { after, before } : null;
}

/** "Between “A” and “B”", or at the start or end; null when the option says nothing of where. */
export function placeText(option: object): string | null {
  const place = placeOf(option);
  if (!place) return null;
  const { after, before } = place;
  if (after && before) return `Between “${after}” and “${before}”`;
  if (before) return `At the start, before “${before}”`;
  return `At the end, after “${after}”`;
}
