/**
 * Text-level XML helpers for editing package parts in place. The writers
 * patch the original XML with regular expressions instead of parsing and
 * re-serialising it, so everything they do not touch keeps its exact bytes.
 */

export function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function unescapeXml(text: string): string {
  return text
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&#(\d+);/g, (_entity, code: string) => String.fromCharCode(Number(code)))
    .replace(/&amp;/g, '&');
}

/** The attributes in the text of a start tag (or a fragment of one), by name. */
export function attributesOf(tagText: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const match of tagText.matchAll(/([\w:.-]+)\s*=\s*"([^"]*)"/g)) out[match[1]] = match[2];
  return out;
}
