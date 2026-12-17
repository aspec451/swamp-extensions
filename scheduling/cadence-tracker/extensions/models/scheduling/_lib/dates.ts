// Calendar-date and IANA time-zone helpers.
// SPDX-License-Identifier: Apache-2.0
//
// No dependencies: everything here is built on `Date.UTC` and
// `Intl.DateTimeFormat`, which ship with the runtime's ICU time-zone data.
// A calendar date is carried as a "YYYY-MM-DD" string and does arithmetic in
// UTC, so a date never shifts because of the host's own zone.

/** Milliseconds in one minute. */
export const MINUTE_MS = 60_000;
/** Milliseconds in one calendar day of UTC arithmetic. */
export const DAY_MS = 86_400_000;

const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})$/;
const HH_MM = /^([01]\d|2[0-4]):([0-5]\d)$/;

/** A parsed "YYYY-MM-DD" calendar date. */
export interface CalendarDate {
  /** Four-digit year. */
  year: number;
  /** Month, 1–12. */
  month: number;
  /** Day of the month, 1–31. */
  day: number;
}

/** Parse "YYYY-MM-DD", rejecting impossible dates such as 2026-02-30. */
export function parseDate(value: string): CalendarDate {
  const m = ISO_DATE.exec(value);
  if (!m) throw new Error(`Not a YYYY-MM-DD date: "${value}"`);
  const [year, month, day] = [Number(m[1]), Number(m[2]), Number(m[3])];
  const probe = new Date(Date.UTC(year, month - 1, day));
  if (
    probe.getUTCFullYear() !== year || probe.getUTCMonth() !== month - 1 ||
    probe.getUTCDate() !== day
  ) {
    throw new Error(`No such calendar date: "${value}"`);
  }
  return { year, month, day };
}

/** True when the string is a real "YYYY-MM-DD" calendar date. */
export function isDate(value: string): boolean {
  try {
    parseDate(value);
    return true;
  } catch {
    return false;
  }
}

/** Format a calendar date as "YYYY-MM-DD". */
export function formatDate(d: CalendarDate): string {
  return `${String(d.year).padStart(4, "0")}-${
    String(d.month).padStart(2, "0")
  }-${String(d.day).padStart(2, "0")}`;
}

/** The date `days` days after `date` (negative goes back). */
export function addDays(date: string, days: number): string {
  const { year, month, day } = parseDate(date);
  const t = new Date(Date.UTC(year, month - 1, day) + days * DAY_MS);
  return formatDate({
    year: t.getUTCFullYear(),
    month: t.getUTCMonth() + 1,
    day: t.getUTCDate(),
  });
}

/** Whole days from `a` to `b` (positive when `b` is later). */
export function daysBetween(a: string, b: string): number {
  const pa = parseDate(a);
  const pb = parseDate(b);
  return Math.round(
    (Date.UTC(pb.year, pb.month - 1, pb.day) -
      Date.UTC(pa.year, pa.month - 1, pa.day)) / DAY_MS,
  );
}

/** Day of the week for a date: 0 = Sunday … 6 = Saturday. */
export function weekday(date: string): number {
  const { year, month, day } = parseDate(date);
  return new Date(Date.UTC(year, month - 1, day)).getUTCDay();
}

/** Number of days in a month (month 1–12). */
export function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

/** Parse "HH:MM" (00:00–24:00) into minutes after midnight. */
export function parseHhMm(value: string): number {
  const m = HH_MM.exec(value);
  if (!m) throw new Error(`Not an HH:MM time: "${value}"`);
  const minutes = Number(m[1]) * 60 + Number(m[2]);
  if (minutes > 24 * 60) throw new Error(`Time past 24:00: "${value}"`);
  return minutes;
}

/** True when the string is a valid "HH:MM" time between 00:00 and 24:00. */
export function isHhMm(value: string): boolean {
  try {
    parseHhMm(value);
    return true;
  } catch {
    return false;
  }
}

const formatters = new Map<string, Intl.DateTimeFormat>();

function formatter(timeZone: string): Intl.DateTimeFormat {
  let f = formatters.get(timeZone);
  if (!f) {
    f = new Intl.DateTimeFormat("en-US", {
      timeZone,
      hourCycle: "h23",
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
    });
    formatters.set(timeZone, f);
  }
  return f;
}

/** True when the runtime recognises `timeZone` as an IANA zone name. */
export function isTimeZone(timeZone: string): boolean {
  if (!timeZone) return false;
  try {
    formatter(timeZone);
    return true;
  } catch {
    return false;
  }
}

/** The wall-clock parts of an instant as seen in `timeZone`. */
export interface WallClock extends CalendarDate {
  /** Hour, 0–23. */
  hour: number;
  /** Minute, 0–59. */
  minute: number;
}

/** What a clock in `timeZone` reads at the instant `utcMs`. */
export function wallClock(utcMs: number, timeZone: string): WallClock {
  const parts: Record<string, string> = {};
  for (const p of formatter(timeZone).formatToParts(new Date(utcMs))) {
    parts[p.type] = p.value;
  }
  return {
    year: Number(parts.year),
    month: Number(parts.month),
    day: Number(parts.day),
    hour: Number(parts.hour) % 24,
    minute: Number(parts.minute),
  };
}

/** The zone's offset from UTC, in milliseconds, at the instant `utcMs`. */
export function offsetMs(utcMs: number, timeZone: string): number {
  const w = wallClock(utcMs, timeZone);
  const asUtc = Date.UTC(w.year, w.month - 1, w.day, w.hour, w.minute);
  return asUtc - Math.floor(utcMs / MINUTE_MS) * MINUTE_MS;
}

/**
 * The UTC instant at which a clock in `timeZone` reads `date` plus
 * `minutes` after midnight. `minutes` may exceed a day (1440 = next
 * midnight).
 *
 * A wall time that a DST jump skips is read with the offset in force after
 * the jump (02:30 on a spring-forward night becomes 03:30); a wall time that
 * occurs twice resolves to the earlier of the two instants.
 */
export function zonedToUtc(
  date: string,
  minutes: number,
  timeZone: string,
): number {
  const { year, month, day } = parseDate(date);
  const guess = Date.UTC(year, month - 1, day) + minutes * MINUTE_MS;
  const first = guess - offsetMs(guess, timeZone);
  const second = guess - offsetMs(first, timeZone);
  if (first === second) return first;
  // The two estimates straddle a transition. Prefer the one that reads back
  // as the requested wall time; otherwise (a skipped hour) take the later.
  const readsBack = (t: number) => t + offsetMs(t, timeZone) === guess;
  if (readsBack(Math.min(first, second))) return Math.min(first, second);
  if (readsBack(Math.max(first, second))) return Math.max(first, second);
  return Math.max(first, second);
}

/** Today's date as a clock in `timeZone` reads it at `nowMs`. */
export function todayIn(timeZone: string, nowMs: number = Date.now()): string {
  return formatDate(wallClock(nowMs, timeZone));
}

/** "YYYY-MM-DD HH:MM" for an instant as seen in `timeZone`. */
export function formatWall(utcMs: number, timeZone: string): string {
  const w = wallClock(utcMs, timeZone);
  return `${formatDate(w)} ${String(w.hour).padStart(2, "0")}:${
    String(w.minute).padStart(2, "0")
  }`;
}
