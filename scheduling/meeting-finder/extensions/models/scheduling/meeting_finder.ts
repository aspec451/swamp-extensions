/**
 * Meeting Finder — a time everyone can really attend, and a room for it.
 *
 * An empty calendar does not mean someone is available: free/busy shows 19:00
 * and a person's lunch hour as free. This model checks each person's working
 * hours, breaks and days off on their own clock first, then their Outlook
 * free/busy, then which rooms are free, and says who is lost and why.
 *
 * `find_times` searches a date range. `check_time` tests one proposed time or
 * a whole recurring series. Both are read-only: nothing is booked and nobody
 * is notified.
 *
 * Free/busy comes from Microsoft Graph's getSchedule as the signed-in user.
 * Only times and statuses are used; subjects and locations are discarded.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import {
  DEFAULT_SCOPES,
  initiateDeviceCode,
  MicrosoftAuthError,
  pollDeviceCode,
  refreshAccessToken,
} from "./_lib/auth.ts";
import {
  addDays,
  isDate,
  isHhMm,
  isTimeZone,
  MINUTE_MS,
  parseHhMm,
  todayIn,
  zonedToUtc,
} from "./_lib/dates.ts";
import {
  type Calendar,
  fetchCalendars,
  withoutMeeting,
} from "./_lib/freebusy.ts";
import { GraphApiError, graphRequest } from "./_lib/graph.ts";
import { type Interval, type Person, timetable } from "./_lib/hours.ts";
import {
  type Attendee,
  candidates,
  describeSlot,
  judgeSlot,
  pickBest,
  type Room,
  type Setting,
} from "./_lib/slots.ts";

const EXTENSION_NAME = "@aspec451/scheduling/meeting-finder";

/** What swamp writes in place of a vaulted secret inside stored data. */
const REDACTED = "***";

/** Rotated refresh tokens are kept beside `main`, the bootstrap record. */
const TOKEN_INSTANCE = "refresh_token";

/** Most dates one series check covers: a weekly meeting for a year. */
const MAX_OCCURRENCES = 53;

// =============================================================================
// Schemas
// =============================================================================

const HhMm = z.string().refine(isHhMm, {
  message: 'Expected a time "HH:MM" between 00:00 and 24:00',
});
const IsoDate = z.string().refine(isDate, {
  message: 'Expected a calendar date "YYYY-MM-DD"',
});
const LocalTime = z.string().refine(
  (v) => v[10] === " " && isDate(v.slice(0, 10)) && isHhMm(v.slice(11)),
  { message: 'Expected "YYYY-MM-DD HH:MM" in the display time zone' },
);
const Weekdays = z.array(z.number().int().min(0).max(6)).min(1);
const Label = z.string().regex(/^[a-z0-9][a-z0-9-]{0,47}$/, {
  message: "Label must be lowercase letters, digits and hyphens (max 48)",
});

const BreakSchema = z.object({
  start: HhMm.describe("Start of the break (local HH:MM)"),
  end: HhMm.describe("End of the break (local HH:MM)"),
}).refine(
  (b) =>
    !isHhMm(b.start) || !isHhMm(b.end) ||
    parseHhMm(b.start) % 1440 !== parseHhMm(b.end) % 1440,
  { message: "A break must start and end at different times" },
);

const HoursSchema = z.object({
  days: Weekdays.describe("Days of the week, 0 = Sunday … 6 = Saturday"),
  start: HhMm.describe("Start of work (local HH:MM)"),
  end: HhMm.describe(
    "End of work (local HH:MM). At or before `start` means the next day.",
  ),
});

const PersonSchema = z.object({
  id: z.string().min(1).describe("Identifier used to select this person"),
  name: z.string().optional().describe("Display name"),
  address: z.email().describe("SMTP address of the person's calendar"),
  timeZone: z.string().min(1).describe(
    'IANA time zone, e.g. "Europe/London"',
  ),
  hours: z.array(HoursSchema).min(1).optional().describe(
    "Working hours. Use several entries when days differ or a day is split. " +
      "Replaces `defaultHours`.",
  ),
  breaks: z.array(BreakSchema).optional().describe(
    "Daily breaks, e.g. lunch. Replaces `defaultBreaks`; [] for none.",
  ),
  daysOff: z.array(IsoDate).optional().describe("Local dates not worked"),
});

const RoomSchema = z.object({
  id: z.string().min(1).describe("Identifier used to select this room"),
  name: z.string().optional().describe("Display name"),
  address: z.email().describe("SMTP address of the room mailbox"),
  capacity: z.number().int().min(1).optional().describe("Seats, if known"),
});

const GlobalArgsSchema = z.object({
  tenantId: z.string().min(1).describe("Entra tenant GUID"),
  clientId: z.string().min(1).describe(
    "Entra app registration ID, with public client flows allowed",
  ),
  refreshToken: z.string().min(1).meta({ sensitive: true }).describe(
    "Vault reference to a refresh token. Any placeholder will do before " +
      "bootstrap, whose own token is used from then on.",
  ),
  scopes: z.string().default(DEFAULT_SCOPES).describe(
    "Space-separated delegated scopes. A refresh token is bound to the " +
      "scopes it was issued with, so re-run bootstrap after a change.",
  ),
  people: z.array(PersonSchema).default([]).describe(
    "Everyone who can be invited. Methods select from this list by id.",
  ),
  rooms: z.array(RoomSchema).default([]).describe("Rooms that can be offered"),
  defaultHours: z.array(HoursSchema).min(1).default([
    { days: [1, 2, 3, 4, 5], start: "09:00", end: "17:00" },
  ]).describe("Working hours for anyone who does not set `hours`"),
  defaultBreaks: z.array(BreakSchema).default([
    { start: "12:00", end: "13:00" },
  ]).describe(
    "Breaks for anyone who does not set `breaks`, on their own clock",
  ),
  displayTimeZone: z.string().default("UTC").describe(
    "IANA zone that dates and times are given and shown in",
  ),
});

type GlobalArgs = z.infer<typeof GlobalArgsSchema>;

const MeetingArgs = {
  required: z.array(z.string().min(1)).min(1).max(50).describe(
    "Ids of the people the meeting needs. Include yourself.",
  ),
  optional: z.array(z.string().min(1)).max(50).default([]).describe(
    "Ids of optional people. They never rule a time out, but every result " +
      "says when one is unavailable.",
  ),
  minutes: z.number().int().min(5).max(480).default(25).describe(
    "Meeting length in minutes",
  ),
  needRoom: z.boolean().default(false).describe(
    "Only accept times when a room is free",
  ),
  roomIds: z.array(z.string().min(1)).min(1).optional().describe(
    "Rooms to consider. Omit to consider all of them.",
  ),
  minCapacity: z.number().int().min(1).optional().describe(
    "Leave out rooms known to be smaller. Rooms of unknown size stay in.",
  ),
  allowTentative: z.boolean().default(false).describe(
    "Count a person's tentative appointments as free. Rooms never do.",
  ),
  moving: z.object({
    from: LocalTime.describe("Current start, in the display zone"),
    minutes: z.number().int().min(5).max(1440).optional().describe(
      "Current length. Defaults to the new `minutes`.",
    ),
    people: z.array(z.string().min(1)).min(1).describe(
      "Ids of the people already in it. Leave out anyone newly invited.",
    ),
    roomId: z.string().min(1).optional().describe("The room it has now"),
  }).optional().describe(
    "The meeting being moved, so its own booking does not count against the " +
      "people and room that are already in it",
  ),
  label: Label.optional().describe(
    "Suffix for the data name, so several searches can be kept apart",
  ),
};

/** Start-time steps that divide an hour into whole parts people use. */
const STEPS = [5, 10, 15, 30, 60];

const FindArgsSchema = z.object({
  ...MeetingArgs,
  from: IsoDate.optional().describe(
    "First date to search, in the display zone. Defaults to today.",
  ),
  days: z.number().int().min(1).max(31).default(7).describe(
    "Number of days to search",
  ),
  // A plain integer, not a union of literals: swamp converts `--input
  // stepMinutes=5` to a number only when the schema states one type.
  stepMinutes: z.number().int().min(5).max(60).refine(
    (n) => STEPS.includes(n),
    "must be 5, 10, 15, 30 or 60",
  ).default(15).describe(
    "Start times to try, in minutes past the hour: 5, 10, 15, 30 or 60",
  ),
  limit: z.number().int().min(1).max(100).default(10).describe(
    "Most times to return",
  ),
});

const CheckArgsSchema = z.object({
  ...MeetingArgs,
  at: LocalTime.describe('Proposed start, "YYYY-MM-DD HH:MM" display zone'),
  everyWeeks: z.number().int().min(1).max(12).optional().describe(
    "Check a series repeating every N weeks. Needs `until`.",
  ),
  until: IsoDate.optional().describe("Last date of the series"),
});

type MeetingInput = Pick<
  z.infer<typeof FindArgsSchema>,
  | "required"
  | "optional"
  | "minutes"
  | "needRoom"
  | "roomIds"
  | "minCapacity"
  | "allowTentative"
  | "moving"
>;

const AttendeeSchema = z.object({
  id: z.string(),
  required: z.boolean(),
  available: z.boolean().describe("In working hours and free in Outlook"),
  hours: z.enum([
    "ok",
    "break",
    "outside-hours",
    "non-working-day",
    "day-off",
  ]),
  calendar: z.enum(["free", "tentative", "busy", "oof", "unknown"]).describe(
    "`unknown` means the calendar could not be read; it is not free",
  ),
  localStart: z.string().describe("Start on this person's clock"),
  localEnd: z.string().describe("End on this person's clock"),
});

const FreeRoomSchema = z.object({
  id: z.string(),
  name: z.string().nullable(),
  address: z.string(),
  capacity: z.number().nullable().describe("null when not known"),
});

const SlotSchema = z.object({
  start: z.string().describe("ISO 8601 UTC"),
  end: z.string().describe("ISO 8601 UTC"),
  displayStart: z.string().describe("YYYY-MM-DD HH:MM in the display zone"),
  displayEnd: z.string().describe("YYYY-MM-DD HH:MM in the display zone"),
  works: z.boolean().describe(
    "Every required person is available, and a room is free when one is needed",
  ),
  attendees: z.array(AttendeeSchema),
  unavailable: z.array(z.string()).describe(
    "Ids of everyone not available, optional people included",
  ),
  freeRooms: z.array(FreeRoomSchema).describe("Smallest known size first"),
  unknownRooms: z.array(z.string()).describe(
    "Ids of rooms whose calendar could not be read",
  ),
  assumedMoved: z.array(z.string()).describe(
    "Ids of people and rooms booked at this time by what is assumed to be " +
      "the meeting being moved. Free/busy cannot prove it is that meeting.",
  ),
});

const Common = {
  displayTimeZone: z.string(),
  minutes: z.number(),
  needRoom: z.boolean(),
  unreadable: z.array(z.object({
    address: z.string(),
    error: z.string(),
  })).describe("Calendars that could not be read, in whole or in part"),
  assumedHours: z.array(z.string()).describe(
    "Ids of people with no hours of their own, judged on `defaultHours`",
  ),
  assumedBreaks: z.array(z.string()).describe(
    "Ids of people with no breaks of their own, judged on `defaultBreaks`",
  ),
  checkedAt: z.string(),
};

const TimesSchema = z.object({
  from: z.string(),
  days: z.number(),
  ...Common,
  found: z.boolean().describe("True when at least one time works"),
  slots: z.array(SlotSchema).describe("Times that work, best first"),
  closest: z.array(SlotSchema).describe(
    "Only when nothing works: the times that lose the fewest people",
  ),
  truncated: z.boolean().describe("True when `limit` cut the list short"),
});

const CheckSchema = z.object({
  at: z.string(),
  everyWeeks: z.number().nullable(),
  until: z.string().nullable(),
  ...Common,
  works: z.boolean().describe("True when every date works"),
  dates: z.number(),
  datesWithConflicts: z.number().describe("Dates that do not work"),
  roomsFreeThroughout: z.array(FreeRoomSchema).describe(
    "Rooms free on every date",
  ),
  occurrences: z.array(SlotSchema),
});

const BootstrapSchema = z.object({
  status: z.string(),
  message: z.string(),
  scopes: z.string(),
  account: z.string().nullable().describe("Signed-in user, when known"),
  refreshToken: z.string().meta({ sensitive: true }).describe(
    "OAuth2 refresh token to store in the vault",
  ),
  collectedBy: z.string(),
  fetchedAt: z.string(),
});

// =============================================================================
// Context and authentication
// =============================================================================

interface Context {
  globalArgs: GlobalArgs;
  readResource?: (
    name: string,
  ) => Promise<Record<string, unknown> | null>;
  writeResource: (
    specName: string,
    name: string,
    data: Record<string, unknown>,
  ) => Promise<{ name: string }>;
  logger: {
    info: (msg: string, props?: Record<string, unknown>) => void;
    warn: (msg: string, props?: Record<string, unknown>) => void;
  };
}

/** The newest refresh token this model has stored, or null. */
async function storedToken(context: Context): Promise<string | null> {
  let newest: { token: string; at: string } | null = null;
  for (const name of ["main", TOKEN_INSTANCE]) {
    let record: Record<string, unknown> | null | undefined;
    try {
      record = await context.readResource?.(name);
    } catch {
      continue; // not written yet
    }
    const token = record?.refreshToken;
    const at = String(record?.fetchedAt ?? "");
    if (typeof token !== "string" || !token || token.includes(REDACTED)) {
      continue;
    }
    if (!newest || at > newest.at) newest = { token, at };
  }
  return newest?.token ?? null;
}

/**
 * Exchange the newest refresh token for an access token and keep the rotated
 * one Entra returns, so a model in regular use never needs re-bootstrapping.
 *
 * The newest of the bootstrap and rotated records wins, so signing in again
 * takes effect at once. The definition's own token is used when nothing is
 * stored, or when Entra says the stored one has expired.
 */
async function getAccessToken(context: Context): Promise<string> {
  const { tenantId, clientId, scopes, refreshToken } = context.globalArgs;
  const refresh = (token: string) =>
    refreshAccessToken({ tenantId, clientId, scopes, refreshToken: token });

  const stored = await storedToken(context);
  let used = stored ?? refreshToken;
  context.logger.info("Signing in with the token from {source}", {
    source: stored ? "this model's stored sign-in" : "the definition",
  });
  let tokens;
  try {
    tokens = await refresh(used);
  } catch (e) {
    const expired = e instanceof MicrosoftAuthError &&
      e.code === "invalid_grant";
    if (!expired || !stored || stored === refreshToken) throw e;
    context.logger.warn(
      "The stored sign-in has expired; trying the definition's token",
      {},
    );
    used = refreshToken;
    tokens = await refresh(used);
  }
  if (tokens.refresh_token && tokens.refresh_token !== used) {
    try {
      await context.writeResource("bootstrap", TOKEN_INSTANCE, {
        status: "refreshed",
        message: "Refresh token rotated on use",
        scopes: tokens.scope ?? scopes,
        account: null,
        refreshToken: tokens.refresh_token,
        collectedBy: EXTENSION_NAME,
        fetchedAt: new Date().toISOString(),
      });
    } catch (e) {
      // The token just used stays valid until its own expiry.
      context.logger.warn("Could not keep the rotated refresh token: {error}", {
        error: e instanceof Error ? e.message : String(e),
      });
    }
  }
  return tokens.access_token;
}

// =============================================================================
// Selection
// =============================================================================

function byId<T extends { id: string }>(kind: string, list: T[]) {
  const map = new Map<string, T>();
  for (const item of list) {
    if (map.has(item.id)) throw new Error(`Duplicate ${kind} id "${item.id}"`);
    map.set(item.id, item);
  }
  return (ids: string[]): T[] => {
    const missing = ids.filter((id) => !map.has(id));
    if (missing.length > 0) {
      throw new Error(`No ${kind} with id: ${missing.join(", ")}`);
    }
    return ids.map((id) => map.get(id)!);
  };
}

/** The display zone, once it is known to be a real one. */
function displayZone(g: GlobalArgs): string {
  if (!isTimeZone(g.displayTimeZone)) {
    throw new Error(`Unknown displayTimeZone "${g.displayTimeZone}"`);
  }
  return g.displayTimeZone;
}

/** Resolve everyone and every room a run needs, or say what is wrong. */
function select(g: GlobalArgs, args: MeetingInput, range: Interval) {
  const pickPeople = byId("person", g.people);
  const required = new Set(args.required);
  const ids = [...new Set([...args.required, ...args.optional])];
  const chosen = pickPeople(ids);
  const badZone = chosen.filter((p) => !isTimeZone(p.timeZone));
  if (badZone.length > 0) {
    throw new Error(
      `Unknown time zone: ${
        badZone.map((p) => `${p.id} ("${p.timeZone}")`).join(", ")
      }`,
    );
  }
  const attendees: Attendee[] = chosen.map((p) => {
    const person: Person = {
      id: p.id,
      name: p.name ?? null,
      address: p.address,
      timeZone: p.timeZone,
      hours: p.hours ?? g.defaultHours,
      breaks: p.breaks ?? g.defaultBreaks,
      daysOff: p.daysOff ?? [],
    };
    return {
      person,
      required: required.has(p.id),
      timetable: timetable(person, range),
    };
  });

  const pickRooms = byId("room", g.rooms);
  const rooms: Room[] = pickRooms(
    [...new Set(args.roomIds ?? g.rooms.map((r) => r.id))],
  ).map((r) => ({
    id: r.id,
    name: r.name ?? null,
    address: r.address,
    capacity: r.capacity ?? null,
  })).filter((r) =>
    args.minCapacity === undefined || r.capacity === null ||
    r.capacity >= args.minCapacity
  );
  if (args.needRoom && rooms.length === 0) {
    throw new Error("A room is needed, but no configured room fits");
  }
  if (args.moving) {
    pickPeople(args.moving.people);
    if (args.moving.roomId) byId("room", g.rooms)([args.moving.roomId]);
  }
  return {
    attendees,
    rooms,
    assumedHours: chosen.filter((p) => !p.hours).map((p) => p.id),
    assumedBreaks: chosen.filter((p) => !p.breaks).map((p) => p.id),
  };
}

/** The instant a "YYYY-MM-DD HH:MM" display time names. */
function instant(local: string, timeZone: string): number {
  return zonedToUtc(local.slice(0, 10), parseHhMm(local.slice(11)), timeZone);
}

/** Read every calendar a run needs, minus the meeting being moved. */
async function readCalendars(
  context: Context,
  picked: ReturnType<typeof select>,
  windows: Interval[],
  moving: MeetingInput["moving"],
  originals: Interval[],
) {
  const addresses = [
    ...picked.attendees.map((a) => a.person.address),
    ...picked.rooms.map((r) => r.address),
  ];
  context.logger.info(
    "Reading free/busy for {people} people and {rooms} rooms, {from} to {to}",
    {
      people: picked.attendees.length,
      rooms: picked.rooms.length,
      from: new Date(windows[0].start).toISOString(),
      to: new Date(windows[windows.length - 1].end).toISOString(),
    },
  );
  const token = await getAccessToken(context);
  let raw: Map<string, Calendar>;
  try {
    raw = await fetchCalendars(token, addresses, windows);
  } catch (e) {
    const denied = e instanceof GraphApiError &&
      (e.statusCode === 403 || e.graphCode === "ErrorAccessDenied");
    throw new Error(
      `Could not read free/busy${
        e instanceof GraphApiError ? ` (HTTP ${e.statusCode})` : ""
      }: ${e instanceof Error ? e.message : String(e)}${
        denied
          ? " — the app needs delegated Calendars.ReadBasic, and bootstrap " +
            "must be re-run after adding it"
          : ""
      }`,
      { cause: e },
    );
  }
  const unreadable = [...raw].flatMap(([address, c]) =>
    c.error ? [{ address, error: c.error }] : []
  );
  if (unreadable.length > 0) {
    context.logger.warn("{count} calendars could not be read: {who}", {
      count: unreadable.length,
      who: unreadable.map((u) => u.address).join(", "),
    });
  }
  const calendars = new Map(raw);
  const moved: Setting["moved"] = [];
  const inMeeting = [
    ...picked.attendees.map((a) => a.person)
      .filter((p) => moving?.people.includes(p.id)),
    ...picked.rooms.filter((r) => r.id === moving?.roomId),
  ];
  for (const { id, address } of inMeeting) {
    const at = address.toLowerCase();
    const { calendar, dropped } = withoutMeeting(raw.get(at)!, originals);
    calendars.set(at, calendar);
    moved.push({ id, times: dropped });
  }
  return { calendars, moved, unreadable };
}

function instanceName(prefix: string, label: string | undefined): string {
  return label ? `${prefix}-${label}` : prefix;
}

// =============================================================================
// Model Definition
// =============================================================================

/** Meeting finder: working hours, Outlook free/busy and rooms together. */
export const model = {
  type: "@aspec451/scheduling/meeting-finder",
  version: "2026.12.24.1",
  globalArguments: GlobalArgsSchema,

  resources: {
    bootstrap: {
      description: "Device code sign-in result and rotated refresh tokens",
      schema: BootstrapSchema,
      lifetime: "infinite" as const,
      garbageCollection: 3,
    },
    times: {
      description: "Meeting times found in a date range, best first",
      schema: TimesSchema,
      lifetime: "1d" as const,
      garbageCollection: 5,
    },
    check: {
      description: "Whether a proposed time or series works, date by date",
      schema: CheckSchema,
      lifetime: "1d" as const,
      garbageCollection: 5,
    },
  },

  methods: {
    bootstrap: {
      description:
        "Sign in with a device code. Shows a URL and a code, waits for the " +
        "sign-in, and stores the refresh token to put in the vault.",
      arguments: z.object({}),
      execute: async (_args: Record<string, never>, context: Context) => {
        const { tenantId, clientId, scopes } = context.globalArgs;
        context.logger.info("Starting device code sign-in", {});
        const device = await initiateDeviceCode(tenantId, clientId, scopes);
        context.logger.info("Go to {uri} and enter code {code}", {
          uri: device.verification_uri,
          code: device.user_code,
        });
        const tokens = await pollDeviceCode(
          tenantId,
          clientId,
          device.device_code,
          device.interval,
          device.expires_in * 1000,
        );
        if (!tokens.refresh_token) {
          throw new Error(
            "Signed in, but Entra issued no refresh token. Add " +
              "`offline_access` to `scopes` and run bootstrap again.",
          );
        }
        let account: string | null = null;
        try {
          const me = await graphRequest<{ userPrincipalName?: string }>(
            tokens.access_token,
            "GET",
            "/me?$select=userPrincipalName",
          );
          account = me.userPrincipalName ?? null;
        } catch {
          account = null;
        }
        const handle = await context.writeResource("bootstrap", "main", {
          status: "authenticated",
          message: "Signed in. Later runs use this sign-in automatically",
          scopes: tokens.scope ?? scopes,
          account,
          refreshToken: tokens.refresh_token,
          collectedBy: EXTENSION_NAME,
          fetchedAt: new Date().toISOString(),
        });
        context.logger.info("Signed in; refresh token stored", {});
        return { dataHandles: [handle] };
      },
    },

    find_times: {
      description:
        "Find times in a date range when every required person is at work, " +
        "not on a break and free in Outlook, with the rooms free at each. " +
        "When nothing works, returns the times that lose the fewest people " +
        "and why. Read-only: books nothing.",
      arguments: FindArgsSchema,
      execute: async (
        args: z.infer<typeof FindArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const zone = displayZone(g);
        const from = args.from ?? todayIn(zone);
        const range = {
          start: Math.max(zonedToUtc(from, 0, zone), Date.now()),
          end: zonedToUtc(addDays(from, args.days), 0, zone),
        };
        const spans = candidates(range, args.minutes, args.stepMinutes, zone);
        if (spans.length === 0) {
          throw new Error("The date range has no future start times to try");
        }
        const picked = select(g, args, range);
        const originals: Interval[] = [];
        if (args.moving) {
          const start = instant(args.moving.from, zone);
          const length = args.moving.minutes ?? args.minutes;
          originals.push({ start, end: start + length * MINUTE_MS });
        }
        const { calendars, moved, unreadable } = await readCalendars(
          context,
          picked,
          [{ start: spans[0].start, end: spans[spans.length - 1].end }],
          args.moving,
          originals,
        );
        const setting: Setting = {
          ...picked,
          calendars,
          moved,
          needRoom: args.needRoom,
          allowTentative: args.allowTentative,
        };
        const all = spans.map((span) => judgeSlot(span, setting));
        const working = all.filter((s) => s.works);
        const found = working.length > 0;
        // Times that suit at least one required person, when there are any.
        const partial = all.filter((s) =>
          s.attendees.some((a) => a.required && a.available)
        );
        const best = pickBest(
          found ? working : partial.length > 0 ? partial : all,
          args.needRoom,
          args.limit,
        );
        const slots = best.picked.map((s) =>
          describeSlot(s, picked.attendees, zone)
        );
        const handle = await context.writeResource(
          "times",
          instanceName("times", args.label),
          {
            from,
            days: args.days,
            displayTimeZone: zone,
            minutes: args.minutes,
            needRoom: args.needRoom,
            unreadable,
            assumedHours: picked.assumedHours,
            assumedBreaks: picked.assumedBreaks,
            found,
            slots: found ? slots : [],
            closest: found ? [] : slots,
            truncated: best.truncated,
            checkedAt: new Date().toISOString(),
          },
        );
        context.logger.info(
          found
            ? "{count} times work; the first is {first}"
            : "No time works; {count} closest times listed",
          { count: slots.length, first: slots[0]?.displayStart },
        );
        return { dataHandles: [handle] };
      },
    },

    check_time: {
      description:
        "Check one proposed time, or every date of a recurring series, " +
        "against working hours, breaks, Outlook free/busy and rooms. The " +
        "series keeps its display-zone time across clock changes. Read-only.",
      arguments: CheckArgsSchema,
      execute: async (
        args: z.infer<typeof CheckArgsSchema>,
        context: Context,
      ) => {
        if ((args.everyWeeks === undefined) !== (args.until === undefined)) {
          throw new Error("`everyWeeks` and `until` go together");
        }
        const g = context.globalArgs;
        const zone = displayZone(g);
        const first = args.at.slice(0, 10);
        const clock = args.at.slice(11);
        if (args.until && args.until < first) {
          throw new Error("`until` is before the first date");
        }
        const dates = [first];
        const stepDays = (args.everyWeeks ?? 0) * 7;
        while (args.until && stepDays > 0) {
          const next = addDays(dates[dates.length - 1], stepDays);
          if (next > args.until) break;
          if (dates.length === MAX_OCCURRENCES) {
            throw new Error(
              `The series has more than ${MAX_OCCURRENCES} dates. Check it ` +
                "in parts with an earlier `until`.",
            );
          }
          dates.push(next);
        }
        const spans = dates.map((d) => {
          const start = instant(`${d} ${clock}`, zone);
          return { start, end: start + args.minutes * MINUTE_MS };
        });
        if (spans[0].start < Date.now()) {
          throw new Error(`${args.at} (${zone}) is in the past`);
        }
        const range = {
          start: spans[0].start,
          end: spans[spans.length - 1].end,
        };
        const picked = select(g, args, range);
        const moving = args.moving;
        const originals = moving
          ? dates.map((_, n) => {
            const day = addDays(moving.from.slice(0, 10), n * stepDays);
            const start = instant(`${day} ${moving.from.slice(11)}`, zone);
            const length = moving.minutes ?? args.minutes;
            return { start, end: start + length * MINUTE_MS };
          })
          : [];
        const { calendars, moved, unreadable } = await readCalendars(
          context,
          picked,
          spans,
          moving,
          originals,
        );
        const setting: Setting = {
          ...picked,
          calendars,
          moved,
          needRoom: args.needRoom,
          allowTentative: args.allowTentative,
        };
        const occurrences = spans.map((span) => judgeSlot(span, setting));
        const failed = occurrences.filter((o) => !o.works).length;
        const handle = await context.writeResource(
          "check",
          instanceName("check", args.label),
          {
            at: args.at,
            everyWeeks: args.everyWeeks ?? null,
            until: args.until ?? null,
            displayTimeZone: zone,
            minutes: args.minutes,
            needRoom: args.needRoom,
            unreadable,
            assumedHours: picked.assumedHours,
            assumedBreaks: picked.assumedBreaks,
            works: failed === 0,
            dates: occurrences.length,
            datesWithConflicts: failed,
            roomsFreeThroughout: occurrences[0].freeRooms.filter((r) =>
              occurrences.every((o) => o.freeRooms.some((f) => f.id === r.id))
            ),
            occurrences: occurrences.map((o) =>
              describeSlot(o, picked.attendees, zone)
            ),
            checkedAt: new Date().toISOString(),
          },
        );
        context.logger.info("{failed} of {dates} dates have a conflict", {
          failed,
          dates: occurrences.length,
        });
        return { dataHandles: [handle] };
      },
    },
  },
};
