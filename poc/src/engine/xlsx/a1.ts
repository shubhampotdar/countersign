/** A1-notation helpers. Rows and columns are 1-based. */

export function colToLetters(col: number): string {
  let s = '';
  let n = col;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export function lettersToCol(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

export function toA1(r: number, c: number): string {
  return `${colToLetters(c)}${r}`;
}

export function parseA1(addr: string): { r: number; c: number } {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(addr.trim());
  if (!m) throw new Error(`Not a cell address: ${addr}`);
  return { r: parseInt(m[2], 10), c: lettersToCol(m[1]) };
}

export function parseRange(range: string): { r1: number; c1: number; r2: number; c2: number } {
  const [a, b] = range.split(':');
  const p1 = parseA1(a);
  const p2 = b ? parseA1(b) : p1;
  return {
    r1: Math.min(p1.r, p2.r),
    c1: Math.min(p1.c, p2.c),
    r2: Math.max(p1.r, p2.r),
    c2: Math.max(p1.c, p2.c),
  };
}

export function quoteSheetName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}
