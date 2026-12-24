// Working-hours interval arithmetic.
// SPDX-License-Identifier: Apache-2.0
//
// Every person's working week is turned into concrete UTC intervals over the
// requested range, and the overlap is the intersection of those interval
// sets. Working in instants rather than wall-clock hours is what makes DST
// and half-hour zones come out right without special cases.

import {
  addDays,
  DAY_MS,
  formatWall,
  MINUTE_MS,
  parseHhMm,
  weekday,
  zonedToUtc,
} from "./dates.ts";

/** A half-open span of time [start, end) in UTC epoch milliseconds. */
export interface Interval {
  /** Inclusive start, epoch ms. */
  start: number;
  /** Exclusive end, epoch ms. */
  end: number;
}

/** A daily pause in a person's working hours, e.g. lunch. */
export interface Break {
  /** Start of the break, "HH:MM" local. */
  start: string;
  /** End of the break, "HH:MM" local; before `start` means it runs past midnight. */
  end: string;
}

/** One person's working pattern, with every default already applied. */
export interface ResolvedPerson {
  /** Identifier the caller uses to select this person. */
  id: string;
  /** Display name, when one was given. */
  name?: string;
  /** IANA time zone the hours are read in. */
  timeZone: string;
  /** Start of the working day, "HH:MM" local. */
  start: string;
  /** End of the working day, "HH:MM" local; at or before `start` means the shift runs past midnight. */
  end: string;
  /** Working days of the week, 0 = Sunday … 6 = Saturday. */
  workdays: number[];
  /** Pauses taken out of every working day. */
  breaks: Break[];
  /** Local dates this person does not work. */
  daysOff: string[];
}

/** Sort and merge touching or overlapping intervals. */
export function normalise(intervals: Interval[]): Interval[] {
  const sorted = intervals
    .filter((i) => i.end > i.start)
    .sort((a, b) => a.start - b.start);
  const out: Interval[] = [];
  for (const i of sorted) {
    const last = out[out.length - 1];
    if (last && i.start <= last.end) last.end = Math.max(last.end, i.end);
    else out.push({ ...i });
  }
  return out;
}

/** The intersection of two normalised interval sets. */
export function intersect(a: Interval[], b: Interval[]): Interval[] {
  const out: Interval[] = [];
  let i = 0;
  let j = 0;
  while (i < a.length && j < b.length) {
    const start = Math.max(a[i].start, b[j].start);
    const end = Math.min(a[i].end, b[j].end);
    if (end > start) out.push({ start, end });
    if (a[i].end < b[j].end) i++;
    else j++;
  }
  return out;
}

/** The parts of `from` that no interval in `remove` covers. */
export function subtract(from: Interval[], remove: Interval[]): Interval[] {
  let left = normalise(from);
  for (const r of remove) {
    left = left.flatMap((i) =>
      [
        { start: i.start, end: Math.min(i.end, r.start) },
        { start: Math.max(i.start, r.end), end: i.end },
      ].filter((piece) => piece.end > piece.start)
    );
  }
  return left;
}

/**
 * A person's breaks as UTC intervals around the shift that starts on `date`.
 *
 * Each break is placed on the day before, the day itself and the day after:
 * a shift that crosses midnight can hold a break on either date, and a break
 * that crosses midnight can reach into a shift from the evening before.
 * Placements outside the shift are harmless, since they are only subtracted.
 */
function breakIntervals(person: ResolvedPerson, date: string): Interval[] {
  return person.breaks.flatMap((b) => {
    const startMin = parseHhMm(b.start);
    let endMin = parseHhMm(b.end);
    if (endMin <= startMin) endMin += 24 * 60;
    return [-1, 0, 1].map((shift) => {
      const d = addDays(date, shift);
      return {
        start: zonedToUtc(d, startMin, person.timeZone),
        end: zonedToUtc(d, endMin, person.timeZone),
      };
    });
  });
}

/** Total length of a normalised interval set, in whole minutes. */
export function totalMinutes(intervals: Interval[]): number {
  return Math.round(
    intervals.reduce((sum, i) => sum + (i.end - i.start), 0) / MINUTE_MS,
  );
}

/**
 * A person's working intervals that fall inside `range`, breaks removed.
 *
 * Local dates are generated with a two-day margin on each side so that a
 * zone far from the display zone, or a shift that crosses midnight, still
 * contributes the part of its day that lands inside the range.
 */
export function workingIntervals(
  person: ResolvedPerson,
  firstDate: string,
  lastDate: string,
  range: Interval,
): Interval[] {
  const startMin = parseHhMm(person.start);
  let endMin = parseHhMm(person.end);
  if (endMin <= startMin) endMin += 24 * 60;
  const off = new Set(person.daysOff);
  const days = new Set(person.workdays);
  const out: Interval[] = [];
  for (
    let d = addDays(firstDate, -2);
    d <= addDays(lastDate, 2);
    d = addDays(d, 1)
  ) {
    if (!days.has(weekday(d)) || off.has(d)) continue;
    const start = zonedToUtc(d, startMin, person.timeZone);
    const end = zonedToUtc(d, endMin, person.timeZone);
    const clipped = {
      start: Math.max(start, range.start),
      end: Math.min(end, range.end),
    };
    if (clipped.end > clipped.start) {
      out.push(...subtract([clipped], breakIntervals(person, d)));
    }
  }
  return normalise(out);
}

/** The time common to every person's working intervals. */
export function groupOverlap(sets: Interval[][]): Interval[] {
  if (sets.length === 0) return [];
  return sets.slice(1).reduce((acc, s) => intersect(acc, s), sets[0]);
}

/**
 * Split intervals at each local midnight of `timeZone`, so each piece
 * belongs to exactly one display date.
 */
export function splitAtMidnights(
  intervals: Interval[],
  dates: string[],
  timeZone: string,
): Array<Interval & { date: string }> {
  const bounds = dates.map((d) => ({
    date: d,
    start: zonedToUtc(d, 0, timeZone),
    end: zonedToUtc(addDays(d, 1), 0, timeZone),
  }));
  const out: Array<Interval & { date: string }> = [];
  for (const b of bounds) {
    for (const piece of intersect(intervals, [b])) {
      out.push({ ...piece, date: b.date });
    }
  }
  return out;
}

/** Each person's local wall-clock reading of an interval. */
export function localSpan(
  interval: Interval,
  person: ResolvedPerson,
): { id: string; start: string; end: string } {
  return {
    id: person.id,
    start: formatWall(interval.start, person.timeZone),
    end: formatWall(interval.end, person.timeZone),
  };
}

/** The display dates `[from, from + days)`. */
export function dateRange(from: string, days: number): string[] {
  return Array.from({ length: days }, (_, i) => addDays(from, i));
}

/** UTC bounds of the display dates, midnight to midnight in `timeZone`. */
export function rangeBounds(
  from: string,
  days: number,
  timeZone: string,
): Interval {
  return {
    start: zonedToUtc(from, 0, timeZone),
    end: zonedToUtc(addDays(from, days), 0, timeZone),
  };
}

/** Guard for an absurd range before any interval is generated. */
export function assertRange(range: Interval): void {
  if (range.end <= range.start || range.end - range.start > 40 * DAY_MS) {
    throw new Error("Overlap range must be between 1 and 31 days");
  }
}
