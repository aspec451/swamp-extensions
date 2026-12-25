// Free/busy lookup through Microsoft Graph's getSchedule.
// SPDX-License-Identifier: Apache-2.0
//
// Only times and statuses are kept. Graph may also return an event's subject
// and location when the calendar's owner shares them; those are dropped here
// and never reach swamp data.

import { DAY_MS, MINUTE_MS } from "./dates.ts";
import { graphRequest } from "./graph.ts";
import { type Interval, normalise, overlaps } from "./hours.ts";

/** A calendar's state during a slot. */
export type CalendarStatus = "free" | "tentative" | "busy" | "oof" | "unknown";

/** A stretch of a calendar that is anything other than free. */
export interface CalendarItem extends Interval {
  /** What the calendar shows for this stretch. */
  status: Exclude<CalendarStatus, "free">;
  /** True for a real entry, false when inferred from the merged view. */
  exact: boolean;
}

/** What is known about one calendar over the requested range. */
export interface Calendar {
  /** Everything not free, including stretches that could not be read. */
  items: CalendarItem[];
  /** Why some or all of it could not be read, or null. */
  error: string | null;
}

interface GraphTime {
  dateTime?: string;
  timeZone?: string;
}

interface ScheduleInformation {
  scheduleId?: string;
  availabilityView?: string;
  scheduleItems?: { status?: string; start?: GraphTime; end?: GraphTime }[];
  error?: { message?: string; responseCode?: string };
}

/** Graph accepts 20 per request; smaller batches keep one failure small. */
const BATCH = 10;
/** Graph refuses 62 days or more, and more than 1000 entries at once. */
const SPAN_MS = 31 * DAY_MS;
const VIEW_MS = 15 * MINUTE_MS;

/** Worst first: what to report when several entries touch one slot. */
const SEVERITY: CalendarItem["status"][] = [
  "busy",
  "oof",
  "unknown",
  "tentative",
];

const VIEW_STATUS: Record<string, CalendarItem["status"]> = {
  "1": "tentative",
  "2": "busy",
  "3": "oof",
};

function toStatus(raw: string | undefined): CalendarStatus {
  switch ((raw ?? "").toLowerCase()) {
    case "free":
    case "workingelsewhere":
      return "free";
    case "tentative":
      return "tentative";
    case "busy":
      return "busy";
    case "oof":
      return "oof";
    default:
      return "unknown";
  }
}

/** Parse a Graph dateTimeTimeZone, which must be in UTC. */
function parseUtc(t: GraphTime | undefined): number {
  const zone = t?.timeZone ?? "UTC";
  const ms = Date.parse(`${(t?.dateTime ?? "").replace(/Z$/, "")}Z`);
  if (zone !== "UTC" || Number.isNaN(ms)) {
    throw new Error(
      `Graph returned a calendar time this model cannot read: ${
        JSON.stringify(t)
      }`,
    );
  }
  return ms;
}

/**
 * Turn one calendar's answer into its non-free stretches.
 *
 * Graph sends individual entries and a merged view with one digit per 15
 * minutes. The view must cover the whole span: any part it leaves out is
 * unknown, never free. Where the view is occupied and no entry explains it,
 * the view is believed.
 */
export function readSchedule(
  info: ScheduleInformation | undefined,
  span: Interval,
): Calendar {
  const unreadable = (from: number, error: string, items: CalendarItem[]) => ({
    items: [...items, {
      start: from,
      end: span.end,
      status: "unknown" as const,
      exact: false,
    }],
    error,
  });
  if (!info) {
    return unreadable(span.start, "Graph returned nothing for it", []);
  }
  if (info.error) {
    return unreadable(
      span.start,
      info.error.message || info.error.responseCode || "Unknown Graph error",
      [],
    );
  }
  const items: CalendarItem[] = [];
  for (const i of info.scheduleItems ?? []) {
    const status = toStatus(i.status);
    if (status === "free") continue;
    items.push({
      start: parseUtc(i.start),
      end: parseUtc(i.end),
      status,
      exact: true,
    });
  }
  const explained = normalise(items);
  const view = info.availabilityView ?? "";
  for (let n = 0; n < view.length; n++) {
    if (view[n] === "0") continue;
    const start = span.start + n * VIEW_MS;
    const cell = { start, end: start + VIEW_MS };
    if (explained.some((e) => overlaps(e, cell))) continue;
    items.push({
      ...cell,
      status: VIEW_STATUS[view[n]] ?? "unknown",
      exact: false,
    });
  }
  const covered = span.start + view.length * VIEW_MS;
  return covered < span.end
    ? unreadable(covered, "Graph returned incomplete free/busy data", items)
    : { items, error: null };
}

/**
 * Group the wanted windows into requests: windows close together share one,
 * and long ones are split. Edges are rounded out to the view's 15 minutes.
 */
export function requestSpans(windows: Interval[]): Interval[] {
  const out: Interval[] = [];
  for (const w of [...windows].sort((a, b) => a.start - b.start)) {
    const end = Math.ceil(w.end / VIEW_MS) * VIEW_MS;
    let start = Math.floor(w.start / VIEW_MS) * VIEW_MS;
    const last = out[out.length - 1];
    if (last && end - last.start <= SPAN_MS) {
      last.end = Math.max(last.end, end);
      continue;
    }
    for (; start < end; start += SPAN_MS) {
      out.push({ start, end: Math.min(start + SPAN_MS, end) });
    }
  }
  return out;
}

/**
 * Read free/busy for every address over some windows of time, keyed by
 * lower-case address.
 *
 * A calendar that cannot be read comes back as `unknown` with its error. A
 * request that fails as a whole throws.
 */
export async function fetchCalendars(
  token: string,
  addresses: string[],
  windows: Interval[],
): Promise<Map<string, Calendar>> {
  const wanted = [...new Set(addresses.map((a) => a.toLowerCase()))];
  const out = new Map<string, Calendar>(
    wanted.map((a) => [a, { items: [], error: null }]),
  );
  const at = (ms: number) => ({
    dateTime: new Date(ms).toISOString().slice(0, 19),
    timeZone: "UTC",
  });
  for (const span of requestSpans(windows)) {
    for (let i = 0; i < wanted.length; i += BATCH) {
      const batch = wanted.slice(i, i + BATCH);
      const reply = await graphRequest<{ value?: ScheduleInformation[] }>(
        token,
        "POST",
        "/me/calendar/getSchedule",
        {
          schedules: batch,
          startTime: at(span.start),
          endTime: at(span.end),
          availabilityViewInterval: VIEW_MS / MINUTE_MS,
        },
        { Prefer: 'outlook.timezone="UTC"' },
      );
      const byId = new Map(
        (reply.value ?? []).map((v) => [(v.scheduleId ?? "").toLowerCase(), v]),
      );
      for (const address of batch) {
        const part = readSchedule(byId.get(address), span);
        const calendar = out.get(address)!;
        // An entry that began before this span may have come back already
        // with the previous one.
        const known = new Set(calendar.items.filter((k) => k.exact).map(key));
        calendar.items.push(
          ...part.items.filter((p) =>
            !(p.exact && p.start < span.start && known.has(key(p)))
          ),
        );
        calendar.error ??= part.error;
      }
    }
  }
  return out;
}

function key(i: CalendarItem): string {
  return `${i.start}/${i.end}/${i.status}`;
}

/** The worst thing a calendar shows during a slot. */
export function statusDuring(
  calendar: Calendar | undefined,
  slot: Interval,
): CalendarStatus {
  if (!calendar) return "unknown";
  let worst = SEVERITY.length;
  for (const i of calendar.items) {
    if (overlaps(i, slot)) worst = Math.min(worst, SEVERITY.indexOf(i.status));
  }
  return SEVERITY[worst] ?? "free";
}

/**
 * Drop the entries of a meeting that is being moved from the calendar of
 * someone who is in it, and say which times were dropped.
 *
 * Free/busy does not name meetings, so an entry with exactly the original
 * start and end is assumed to be it. At most one goes per original time, a
 * tentative one before a busy one, so a second booking at that time counts.
 */
export function withoutMeeting(
  calendar: Calendar,
  originals: Interval[],
): { calendar: Calendar; dropped: Interval[] } {
  const items = [...calendar.items];
  const dropped: Interval[] = [];
  for (const o of originals) {
    const find = (status: CalendarStatus) =>
      items.findIndex((i) =>
        i.exact && i.status === status && i.start === o.start && i.end === o.end
      );
    const n = find("tentative") >= 0 ? find("tentative") : find("busy");
    if (n < 0) continue;
    items.splice(n, 1);
    dropped.push(o);
  }
  return { calendar: { ...calendar, items }, dropped };
}
