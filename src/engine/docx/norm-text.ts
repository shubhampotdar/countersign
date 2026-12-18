/** Text with runs of whitespace collapsed to one space and the ends trimmed. */
export function normText(text: string): string {
  return text.replace(/\s+/g, ' ').trim();
}
