/**
 * What makes a README picture the same whenever it is taken: the stills (stills.mjs) and every GIF frame
 * (frames.mjs) are drawn in one language and time zone, and no time of the recording shows. Every time
 * on screen is redrawn against STAND_IN, a fixed "now": <time> elements, absolute times of the
 * recording day, and clock times written out as plain text ("held by the server until 16:15").
 */

export const LOCALE = 'en-GB';
export const ZONE = 'UTC';
/** The "now" pictures are drawn against: a week after the seeded history's last day (17 Nov). */
export const STAND_IN = '2026-11-24T10:00:00Z';

/**
 * A page dressed for a picture: its language and time zone fixed, and its Content-Security-Policy
 * bypassed, as that refuses a style added to the page (the stills' CSS, the GIFs' drawn pointer).
 * Launch the browser with `--lang=${LOCALE}` as well, for the language scripts see.
 */
export async function dressPage(page) {
  await page.setBypassCSP(true);
  await page.emulateTimezone(ZONE);
  await page.setExtraHTTPHeaders({ 'Accept-Language': LOCALE });
}

/**
 * In the page: redraw every time as the app would against `standIn` (web/format.ts relTime and
 * absTime, which this follows), so neither the recording's day, nor its clock, nor its year shows.
 * Text inside a document or a sheet is the file's own and is left alone. Run it again after anything
 * redraws: it changes only what still shows the recording's time.
 */
export function steadyTimes(standIn) {
  const now = new Date(standIn);
  const today = new Date();
  const sameYear = (d) => d.getFullYear() === now.getFullYear();
  const day = (d) =>
    d.toLocaleDateString(undefined, {
      month: 'short',
      day: 'numeric',
      year: sameYear(d) ? undefined : 'numeric',
    });
  const abs = (d) =>
    d.toLocaleString(undefined, {
      month: 'short',
      day: 'numeric',
      year: 'numeric',
      hour: 'numeric',
      minute: '2-digit',
    });
  const clock = (d) => d.toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' });
  const isToday = (d) => d.toDateString() === today.toDateString();
  const rel = (d) => {
    const seconds = (now.getTime() - d.getTime()) / 1000;
    if (seconds < 45) return 'just now';
    if (seconds < 3600) return `${Math.round(seconds / 60)} min ago`;
    if (seconds < 86_400) return `${Math.round(seconds / 3600)} h ago`;
    if (seconds < 7 * 86_400) {
      const days = Math.round(seconds / 86_400);
      return days === 1 ? 'yesterday' : `${days} days ago`;
    }
    return day(d);
  };
  for (const el of document.querySelectorAll('time[datetime]')) {
    const at = new Date(el.getAttribute('datetime'));
    // what happened while recording happened, in the picture, just now
    const steady = isToday(at) ? 'just now' : rel(at);
    if (el.textContent !== steady) el.textContent = steady;
  }
  // the file's own words: a lease's "5:00 p.m." is not a time of the recording
  const FILE_TEXT = '.blk, .doc-page, table.sheet, .formula-bar, [data-testid="merged-preview"]';
  const todayText = today.toLocaleDateString(undefined, {
    month: 'short',
    day: 'numeric',
    year: 'numeric',
  });
  const escaped = todayText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  // an absolute time of the recording day becomes STAND_IN's
  const onTheDay = new RegExp(`${escaped}(,? (at )?\\d{1,2}:\\d{2}(\\s?[ap]m)?)?`, 'gi');
  // a clock time written alone (a lease held "until 16:15"): moved by as much as STAND_IN is from now
  const alone = /\b(until|at|by|from) (\d{1,2}):(\d{2})(\s?[ap]\.?m\b\.?)?/gi;
  const shifted = (h, m, ampm) => {
    let hour = Number(h);
    if (ampm) hour = (hour % 12) + (/p/i.test(ampm) ? 12 : 0);
    const at = new Date(today);
    at.setHours(hour, Number(m), 0, 0);
    return clock(new Date(now.getTime() + (at.getTime() - today.getTime())));
  };
  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    if (node.parentElement?.closest(FILE_TEXT) || node.parentElement?.closest('time')) continue;
    // a time drawn as a text node of its own, after "until " in the one before ("until {time}")
    const before =
      node.previousSibling?.nodeType === Node.TEXT_NODE ? node.previousSibling.nodeValue : '';
    const lead = /\b(until|at|by|from) $/i.exec(before)?.[1];
    let text = lead ? `${lead} ${node.nodeValue}` : node.nodeValue;
    if (onTheDay.test(text)) text = text.replace(onTheDay, abs(now));
    onTheDay.lastIndex = 0;
    text = text.replace(alone, (all, word, h, m, ampm) =>
      // already a time of the stand-in day's morning: left as it is, so a second pass changes nothing
      node.__steady?.has(all) ? all : `${word} ${shifted(h, m, ampm)}`,
    );
    // what a later pass will see, "until" included, so it knows the time is steadied already
    const steadied = new Set(text.match(alone) ?? []);
    if (lead) text = text.slice(lead.length + 1);
    if (text !== node.nodeValue) {
      node.nodeValue = text;
      node.__steady = steadied;
    }
  }
}

/**
 * In the page: any time still on screen that steadyTimes did not redraw (a relative time outside a
 * <time>, a clock time in a form it does not know), outside the file's own words. For a warning.
 */
export function unsteadyTimes() {
  const FILE_TEXT = '.blk, .doc-page, table.sheet, .formula-bar, [data-testid="merged-preview"]';
  // a seeded date with its time ("17 Nov 2026, 18:20") is fixed already; these are not
  const looks = /\b\d+ (min|h|days?) ago\b|\byesterday\b|\b(until|at|by|from) \d{1,2}:\d{2}\b/i;
  const found = new Set();
  const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const el = node.parentElement;
    if (!el || el.closest(FILE_TEXT) || el.closest('time') || node.__steady) continue;
    const before =
      node.previousSibling?.nodeType === Node.TEXT_NODE ? node.previousSibling.nodeValue : '';
    const text = before + node.nodeValue;
    if (!el.checkVisibility?.() || !looks.test(text)) continue;
    found.add(text.trim().slice(-80));
  }
  return [...found];
}
