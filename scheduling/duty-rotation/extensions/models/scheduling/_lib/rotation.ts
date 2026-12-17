// Duty rotation: occurrence dates and who holds each role on them.
// SPDX-License-Identifier: Apache-2.0
//
// The rotation is a pure function of its configuration and an occurrence's
// position in the sequence, so any date's assignment can be recomputed from
// scratch: nothing is stored between runs, and editing an override or an
// absence changes only the occurrences it touches.

import {
  addDays,
  daysInMonth,
  formatDate,
  parseDate,
  weekday,
} from "./dates.ts";

/** Safety cap on how many occurrences one lookup may walk. */
export const MAX_WALK = 100_000;

/** How occurrence dates repeat. */
export interface Schedule {
  /** The first occurrence on or after this date starts the rotation. */
  startDate: string;
  /** Unit the schedule steps in. */
  unit: "day" | "week" | "month";
  /** Step size in units (every 2 weeks = unit week, every 2). */
  every: number;
  /** Month unit only: day of the week, 0 = Sunday … 6 = Saturday. */
  weekday?: number;
  /** Month unit only: which `weekday` of the month, 1–5, or -1 for the last. */
  nth?: number;
  /** Dates that would be occurrences but are not held; they use no turn. */
  skipDates: string[];
}

/** A team member who can hold a role. */
export interface Member {
  /** Identifier used in overrides, absences and lookups. */
  id: string;
  /** Display name. */
  name?: string;
}

/** A span of dates, inclusive, when a member cannot hold a role. */
export interface Away {
  /** Member who is away. */
  memberId: string;
  /** First date away. */
  from: string;
  /** Last date away. */
  to: string;
}

/** A one-off assignment that replaces the rotation's choice. */
export interface Override {
  /** Occurrence date the override applies to. */
  date: string;
  /** Role being reassigned. */
  role: string;
  /** Member who takes the role that day. */
  memberId: string;
}

/** The full rotation configuration. */
export interface Rotation {
  /** Members in rotation order. */
  members: Member[];
  /** Roles filled at every occurrence, in order. */
  roles: string[];
  /** Index into `members` who holds the first role at the first occurrence. */
  startIndex: number;
  /** How many places the rotation moves on at each occurrence. */
  advance: number;
  /** How the dates repeat. */
  schedule: Schedule;
  /** Absences. */
  away: Away[];
  /** One-off reassignments. */
  overrides: Override[];
}

/** One role at one occurrence. */
export interface Assignment {
  /** Role name. */
  role: string;
  /** Member holding the role, or null when no one could. */
  memberId: string | null;
  /** That member's display name, when known. */
  name: string | null;
  /** The member whose turn it was, when someone else covers for them. */
  coveredFor: string | null;
  /** True when an override set this assignment. */
  override: boolean;
}

/** One occurrence and everyone on duty at it. */
export interface Occurrence {
  /** Occurrence date. */
  date: string;
  /** Zero-based position among held occurrences since the start. */
  index: number;
  /** One entry per role, in role order. */
  assignments: Assignment[];
}

/** The `nth` `weekday` of a month, or null when the month has no such day. */
export function nthWeekday(
  year: number,
  month: number,
  dow: number,
  nth: number,
): string | null {
  const last = daysInMonth(year, month);
  if (nth === -1) {
    const lastDow = weekday(formatDate({ year, month, day: last }));
    return formatDate({ year, month, day: last - ((lastDow - dow + 7) % 7) });
  }
  const firstDow = weekday(formatDate({ year, month, day: 1 }));
  const day = 1 + ((dow - firstDow + 7) % 7) + (nth - 1) * 7;
  return day <= last ? formatDate({ year, month, day }) : null;
}

/**
 * Held occurrence dates in order, from the start of the schedule.
 *
 * Skipped dates are left out entirely, so they consume no turn. Stops after
 * `MAX_WALK` candidate dates, or at the end of year 9999, so no schedule can
 * loop forever.
 */
export function* occurrenceDates(s: Schedule): Generator<string> {
  const skip = new Set(s.skipDates);
  const start = parseDate(s.startDate);
  for (let i = 0; i < MAX_WALK; i++) {
    let date: string | null;
    if (s.unit === "day") date = addDays(s.startDate, i * s.every);
    else if (s.unit === "week") date = addDays(s.startDate, i * s.every * 7);
    else {
      const monthIndex = start.month - 1 + i * s.every;
      const year = start.year + Math.floor(monthIndex / 12);
      const month = (monthIndex % 12) + 1;
      if (s.weekday !== undefined) {
        date = nthWeekday(year, month, s.weekday, s.nth ?? 1);
      } else {
        date = formatDate({
          year,
          month,
          day: Math.min(start.day, daysInMonth(year, month)),
        });
      }
    }
    // Past year 9999 the date no longer fits YYYY-MM-DD: the schedule ends.
    if (date !== null && date.length !== 10) return;
    if (date === null || date < s.startDate || skip.has(date)) continue;
    yield date;
  }
}

/** Check the configuration once, before any occurrence is computed. */
export function validate(r: Rotation): void {
  if (r.members.length === 0) throw new Error("members is empty");
  const ids = new Set<string>();
  for (const m of r.members) {
    if (ids.has(m.id)) throw new Error(`Duplicate member id "${m.id}"`);
    ids.add(m.id);
  }
  if (new Set(r.roles).size !== r.roles.length) {
    throw new Error("roles contains a duplicate");
  }
  if (r.roles.length > r.members.length) {
    throw new Error(
      `${r.roles.length} roles need at least ${r.roles.length} members`,
    );
  }
  if (r.startIndex >= r.members.length) {
    throw new Error(
      `startIndex ${r.startIndex} is past the last member ` +
        `(${r.members.length - 1})`,
    );
  }
  if (
    r.schedule.unit !== "month" &&
    (r.schedule.weekday !== undefined || r.schedule.nth !== undefined)
  ) {
    throw new Error("weekday and nth apply only when unit is month");
  }
  if (r.schedule.nth !== undefined && r.schedule.weekday === undefined) {
    throw new Error("nth needs a weekday");
  }
  for (const a of r.away) {
    if (!ids.has(a.memberId)) {
      throw new Error(`away names unknown member "${a.memberId}"`);
    }
    if (a.to < a.from) {
      throw new Error(`away for "${a.memberId}" ends before it starts`);
    }
  }
  const seen = new Set<string>();
  for (const o of r.overrides) {
    if (!ids.has(o.memberId)) {
      throw new Error(`override names unknown member "${o.memberId}"`);
    }
    if (!r.roles.includes(o.role)) {
      throw new Error(`override names unknown role "${o.role}"`);
    }
    const key = `${o.date}|${o.role}`;
    if (seen.has(key)) {
      throw new Error(`Two overrides for ${o.role} on ${o.date}`);
    }
    seen.add(key);
  }
}

function isAway(r: Rotation, memberId: string, date: string): boolean {
  return r.away.some((a) =>
    a.memberId === memberId && a.from <= date && date <= a.to
  );
}

/**
 * Who holds each role at the occurrence with this `index` and `date`.
 *
 * Role `r` normally falls to member `(startIndex + index × advance + r) mod
 * n`. When that member is away, or already holds an earlier role that day,
 * the next member in order covers, and the rotation itself does not shift.
 * Overrides are applied last and win outright.
 */
export function assign(r: Rotation, index: number, date: string): Occurrence {
  const n = r.members.length;
  const names = new Map(r.members.map((m) => [m.id, m.name ?? null]));
  const taken = new Set<string>();
  const assignments: Assignment[] = [];
  for (let role = 0; role < r.roles.length; role++) {
    const due = (r.startIndex + index * r.advance + role) % n;
    let chosen: string | null = null;
    for (let step = 0; step < n; step++) {
      const id = r.members[(due + step) % n].id;
      if (!taken.has(id) && !isAway(r, id, date)) {
        chosen = id;
        break;
      }
    }
    if (chosen) taken.add(chosen);
    const dueId = r.members[due].id;
    assignments.push({
      role: r.roles[role],
      memberId: chosen,
      name: chosen ? names.get(chosen) ?? null : null,
      coveredFor: chosen !== dueId ? dueId : null,
      override: false,
    });
  }
  for (const o of r.overrides) {
    if (o.date !== date) continue;
    const a = assignments.find((x) => x.role === o.role)!;
    a.memberId = o.memberId;
    a.name = names.get(o.memberId) ?? null;
    a.override = true;
  }
  return { date, index, assignments };
}

/** Every held occurrence, assigned, in order. */
export function* occurrences(r: Rotation): Generator<Occurrence> {
  let index = 0;
  for (const date of occurrenceDates(r.schedule)) {
    yield assign(r, index, date);
    index++;
  }
}

/** Throw when an override's date is not a held occurrence. */
export function assertOverridesLand(r: Rotation): void {
  if (r.overrides.length === 0) return;
  const pending = new Set(r.overrides.map((o) => o.date));
  const latest = [...pending].sort().at(-1)!;
  for (const date of occurrenceDates(r.schedule)) {
    pending.delete(date);
    if (pending.size === 0 || date > latest) break;
  }
  if (pending.size > 0) {
    throw new Error(
      `Override dates that are not occurrences: ${
        [...pending].sort().join(", ")
      }`,
    );
  }
}
