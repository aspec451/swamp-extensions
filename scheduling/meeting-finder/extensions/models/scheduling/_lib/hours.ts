// Working-hours interval arithmetic for meeting slots.
// SPDX-License-Identifier: Apache-2.0
//
// Interval helpers follow @aspec451/scheduling/working-hours-overlap. Here a
// person may have several blocks of hours, so days can differ and one day can
// be split. Everything is computed in UTC instants, so daylight saving and
// half-hour zones need no special cases.

import {
  addDays,
  formatDate,
  parseHhMm,
  wallClock,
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

/** A daily pause, e.g. lunch, on the person's own clock. */
export interface Break {
  /** Start, "HH:MM" local. */
  start: string;
  /** End, "HH:MM" local; before `start` means it runs past midnight. */
  end: string;
}

/** Hours worked on some days of the week. */
export interface HoursBlock extends Break {
  /** Days of the week, 0 = Sunday … 6 = Saturday. */
  days: number[];
}

/** One person's working pattern, with every default already applied. */
export interface Person {
  /** Identifier the caller selects by. */
  id: string;
  /** Display name, or null. */
  name: string | null;
  /** SMTP address of the calendar to read. */
  address: string;
  /** IANA time zone the hours are read in. */
  timeZone: string;
  /** Working hours, one or more blocks. */
  hours: HoursBlock[];
  /** Pauses taken out of every working day. */
  breaks: Break[];
  /** Local dates not worked. */
  daysOff: string[];
}

/** Why a slot does not fit someone's working hours. */
export type HoursVerdict =
  | "ok"
  | "break"
  | "outside-hours"
  | "non-working-day"
  | "day-off";

/** Sort and merge touching or overlapping intervals. */
export function normalise(intervals: Interval[]): Interval[] {
  const sorted = intervals
    .filter((i) => i.end > i.start)
    .sort((a, b) => a.start - b.start);
  const out: Interval[] = [];
  for (const i of sorted) {
    const last = out[out.length - 1];
    if (last && i.start <= last.end) last.end = Math.max(last.end, i.end);
    else out.push({ start: i.start, end: i.end });
  }
  return out;
}

/** True when the two spans share any time. */
export function overlaps(a: Interval, b: Interval): boolean {
  return a.start < b.end && b.start < a.end;
}

/** True when one interval of a normalised set contains the whole slot. */
export function covers(set: Interval[], slot: Interval): boolean {
  return set.some((i) => i.start <= slot.start && i.end >= slot.end);
}

/** The local date an instant falls on in `timeZone`. */
export function localDate(utcMs: number, timeZone: string): string {
  return formatDate(wallClock(utcMs, timeZone));
}

/** A local span on `date`, rolled into the next day when end <= start. */
function place(date: string, span: Break, timeZone: string): Interval {
  const start = parseHhMm(span.start);
  let end = parseHhMm(span.end);
  if (end <= start) end += 24 * 60;
  return {
    start: zonedToUtc(date, start, timeZone),
    end: zonedToUtc(date, end, timeZone),
  };
}

/** One person's shifts, breaks and local days over a range, in UTC. */
export interface Timetable {
  /** Working time before breaks are taken out, normalised. */
  shifts: Interval[];
  /** Breaks, normalised. */
  pauses: Interval[];
  /** Each local day, and why no shift starts on it when none does. */
  days: (Interval & { idle: "day-off" | "non-working-day" | null })[];
}

/**
 * Work out a person's hours once for a whole range, so that judging a slot
 * needs no time-zone arithmetic. Shifts start two days before the range, so
 * one that crosses midnight into it still counts.
 */
export function timetable(person: Person, range: Interval): Timetable {
  const off = new Set(person.daysOff);
  const shifts: Interval[] = [];
  const pauses: Interval[] = [];
  const days: Timetable["days"] = [];
  const last = addDays(localDate(range.end, person.timeZone), 1);
  for (
    let d = addDays(localDate(range.start, person.timeZone), -2);
    d <= last;
    d = addDays(d, 1)
  ) {
    for (const b of person.breaks) pauses.push(place(d, b, person.timeZone));
    const today = person.hours.filter((h) => h.days.includes(weekday(d)));
    const isOff = off.has(d);
    if (!isOff) {
      for (const h of today) shifts.push(place(d, h, person.timeZone));
    }
    days.push({
      start: zonedToUtc(d, 0, person.timeZone),
      end: zonedToUtc(addDays(d, 1), 0, person.timeZone),
      idle: isOff ? "day-off" : today.length === 0 ? "non-working-day" : null,
    });
  }
  return { shifts: normalise(shifts), pauses: normalise(pauses), days };
}

/** Judge a slot inside the timetable's range against one person's hours. */
export function judgeHours(t: Timetable, slot: Interval): HoursVerdict {
  if (covers(t.shifts, slot)) {
    return t.pauses.some((p) => overlaps(p, slot)) ? "break" : "ok";
  }
  const day = t.days.find((d) => slot.start >= d.start && slot.start < d.end);
  return day?.idle ?? "outside-hours";
}
