/** A1-notation helpers. Rows and columns are 1-based. */

/** The last row and column of a sheet in Excel (1,048,576 and XFD). */
export const MAX_ROW = 1_048_576;
export const MAX_COL = 16_384;

/** Column letters are a bijective base-26 number: A..Z, then AA. */
const ALPHABET_SIZE = 26;
const CODE_OF_A = 'A'.charCodeAt(0);

export function colToLetters(col: number): string {
  let letters = '';
  let remaining = col;
  while (remaining > 0) {
    const digit = (remaining - 1) % ALPHABET_SIZE;
    letters = String.fromCharCode(CODE_OF_A + digit) + letters;
    remaining = Math.floor((remaining - 1) / ALPHABET_SIZE);
  }
  return letters;
}

export function lettersToCol(letters: string): number {
  let col = 0;
  for (const ch of letters.toUpperCase())
    col = col * ALPHABET_SIZE + (ch.charCodeAt(0) - CODE_OF_A + 1);
  return col;
}

export function toA1(r: number, c: number): string {
  return `${colToLetters(c)}${r}`;
}

export function parseA1(addr: string): { r: number; c: number } {
  const match = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(addr.trim());
  // the text is not quoted: it can come from a file
  if (!match) throw new Error('Not a cell address in A1 form.');
  return { r: parseInt(match[2], 10), c: lettersToCol(match[1]) };
}

export function parseRange(range: string): { r1: number; c1: number; r2: number; c2: number } {
  const [from, to] = range.split(':');
  const first = parseA1(from);
  const last = to ? parseA1(to) : first;
  return {
    r1: Math.min(first.r, last.r),
    c1: Math.min(first.c, last.c),
    r2: Math.max(first.r, last.r),
    c2: Math.max(first.c, last.c),
  };
}

/** The sheet name as a formula must write it: quoted unless it is a plain identifier that is not a cell address. */
export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}
