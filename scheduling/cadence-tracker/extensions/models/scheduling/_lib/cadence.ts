// Cadence status: when was each subject last seen, and when are they due?
// SPDX-License-Identifier: Apache-2.0

import { addDays, daysBetween } from "./dates.ts";

/** One logged touchpoint. */
export interface Entry {
  /** Subject the touchpoint was with. */
  subjectId: string;
  /** Date it happened, YYYY-MM-DD. */
  date: string;
  /** Free-text note, if one was given. */
  note: string | null;
  /** When it was logged, ISO 8601. */
  loggedAt: string;
}

/** A subject with its cadence resolved. */
export interface Subject {
  /** Identifier used when logging. */
  id: string;
  /** Display name. */
  name: string | null;
  /** Optional grouping, for filtering. */
  group: string | null;
  /** Days allowed between touchpoints. */
  cadenceDays: number;
}

/** How a subject stands against its cadence. */
export type State = "never" | "overdue" | "due-soon" | "ok";

/** One subject's standing as of a date. */
export interface SubjectStatus {
  /** Subject id. */
  id: string;
  /** Display name. */
  name: string | null;
  /** Group, if any. */
  group: string | null;
  /** Days allowed between touchpoints. */
  cadenceDays: number;
  /** Date of the latest touchpoint on or before the as-of date. */
  lastDate: string | null;
  /** Note on that touchpoint. */
  lastNote: string | null;
  /** Date the next touchpoint is due. */
  nextDue: string | null;
  /** Days since the last touchpoint. */
  daysSince: number | null;
  /** Days past due; negative means days left. */
  daysOverdue: number | null;
  /** Touchpoints logged on or before the as-of date. */
  count: number;
  /** Standing against the cadence. */
  state: State;
}

/** Order in which states are listed: the most urgent first. */
const STATE_ORDER: Record<State, number> = {
  never: 0,
  overdue: 1,
  "due-soon": 2,
  ok: 3,
};

/** Each subject's standing as of `asOf`, the most urgent first. */
export function statusOf(
  subjects: Subject[],
  entries: Entry[],
  asOf: string,
  dueSoonDays: number,
): SubjectStatus[] {
  const bySubject = new Map<string, Entry[]>();
  for (const e of entries) {
    if (e.date > asOf) continue;
    const list = bySubject.get(e.subjectId) ?? [];
    list.push(e);
    bySubject.set(e.subjectId, list);
  }
  const out = subjects.map((s): SubjectStatus => {
    const list = (bySubject.get(s.id) ?? []).sort((a, b) =>
      a.date.localeCompare(b.date) || a.loggedAt.localeCompare(b.loggedAt)
    );
    const last = list.at(-1);
    if (!last) {
      return {
        ...s,
        lastDate: null,
        lastNote: null,
        nextDue: null,
        daysSince: null,
        daysOverdue: null,
        count: 0,
        state: "never",
      };
    }
    const nextDue = addDays(last.date, s.cadenceDays);
    const daysOverdue = daysBetween(nextDue, asOf);
    const state: State = daysOverdue > 0
      ? "overdue"
      : -daysOverdue <= dueSoonDays
      ? "due-soon"
      : "ok";
    return {
      ...s,
      lastDate: last.date,
      lastNote: last.note,
      nextDue,
      daysSince: daysBetween(last.date, asOf),
      daysOverdue,
      count: list.length,
      state,
    };
  });
  return out.sort((a, b) =>
    STATE_ORDER[a.state] - STATE_ORDER[b.state] ||
    (b.daysOverdue ?? 0) - (a.daysOverdue ?? 0) ||
    a.id.localeCompare(b.id)
  );
}
