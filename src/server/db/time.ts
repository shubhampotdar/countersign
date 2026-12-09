/**
 * The time a record is stamped with. It reads the global clock, which the
 * seed script pins to the story it tells (scripts/lib/story-clock.ts).
 */
export function timestamp(): string {
  return new Date().toISOString();
}
