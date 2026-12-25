// Meeting Finder Model Tests
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix no-explicit-any

import {
  assert,
  assertEquals,
  assertRejects,
  assertStringIncludes,
  assertThrows,
} from "jsr:@std/assert@1";
import {
  createModelTestContext,
  withMockedFetch,
} from "@systeminit/swamp-testing";
import { z } from "npm:zod@4";
import { model } from "./meeting_finder.ts";
import {
  fetchCalendars,
  readSchedule,
  requestSpans,
  statusDuring,
  withoutMeeting,
} from "./_lib/freebusy.ts";
import { zonedToUtc } from "./_lib/dates.ts";
import { candidates } from "./_lib/slots.ts";
import {
  type Interval,
  judgeHours,
  type Person,
  timetable,
} from "./_lib/hours.ts";

// Synthetic people and rooms. 2035-01-08 is a Monday, far enough ahead that
// the "in the past" checks never fire.
const MONDAY = "2035-01-08";
const NY = "America/New_York";
const GLOBALS = {
  tenantId: "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee",
  clientId: "11111111-2222-3333-4444-555555555555",
  refreshToken: "seed",
  displayTimeZone: NY,
  people: [
    { id: "alice", address: "Alice@example.com", timeZone: NY },
    { id: "bob", address: "bob@example.com", timeZone: "Europe/London" },
    { id: "chen", address: "chen@example.com", timeZone: "Asia/Tokyo" },
  ],
  rooms: [
    { id: "big", address: "big@example.com", capacity: 20 },
    { id: "small", address: "small@example.com", capacity: 4 },
    { id: "odd", address: "odd@example.com" },
  ],
};

type Entry = [status: string, start: string, end: string];
interface Script {
  entries?: Record<string, Entry[]>;
  errors?: Record<string, string>;
  omit?: string[];
  graphStatus?: number;
  tokenStatus?: number;
  extra?: Record<string, unknown>;
}

async function run(
  method: "find_times" | "check_time",
  args: Record<string, unknown>,
  script: Script = {},
  globals: Record<string, unknown> = {},
  storedResources?: Record<string, Record<string, unknown>>,
) {
  const { context, getWrittenResources } = createModelTestContext({
    globalArgs: model.globalArguments.parse({ ...GLOBALS, ...globals }),
    storedResources,
  } as any);
  const requests: any[] = [];
  const tokensUsed: string[] = [];
  const handler = async (req: Request) => {
    if (req.url.includes("login.microsoftonline.com")) {
      const used = new URLSearchParams(await req.text()).get("refresh_token")!;
      tokensUsed.push(used);
      if (script.tokenStatus) {
        return Response.json({ error: "temporarily_unavailable" }, {
          status: script.tokenStatus,
        });
      }
      if (used === "stale") {
        return Response.json({ error: "invalid_grant" }, { status: 400 });
      }
      return Response.json({
        access_token: "at",
        refresh_token: "rotated",
        scope: "s",
      });
    }
    if (script.graphStatus) {
      return Response.json({
        error: { code: "ErrorAccessDenied", message: "denied" },
      }, { status: script.graphStatus });
    }
    const body = await req.json();
    requests.push(body);
    return Response.json({
      value: body.schedules.filter((s: string) => !script.omit?.includes(s))
        .map((s: string) =>
          script.errors?.[s]
            ? { scheduleId: s, error: { message: script.errors[s] } }
            : {
              scheduleId: s,
              availabilityView: "0".repeat(
                (Date.parse(`${body.endTime.dateTime}Z`) -
                  Date.parse(`${body.startTime.dateTime}Z`)) / 900_000,
              ),
              scheduleItems: (script.entries?.[s] ?? []).filter(([, a, b]) =>
                a < body.endTime.dateTime && b > body.startTime.dateTime
              ).map((
                [status, start, end],
              ) => ({
                status,
                start: { dateTime: `${start}:00.0000000`, timeZone: "UTC" },
                end: { dateTime: `${end}:00.0000000`, timeZone: "UTC" },
                ...script.extra,
              })),
            }
        ),
    });
  };
  const m = model.methods[method] as any;
  await withMockedFetch(
    handler as any,
    () => m.execute(m.arguments.parse(args), context as never),
  );
  const written = getWrittenResources();
  return {
    data: written.find((w) => w.specName !== "bootstrap")!.data as any,
    written,
    requests,
    tokensUsed,
  };
}

const find = (a: Record<string, unknown>, s?: Script, g?: any, r?: any) =>
  run("find_times", { from: MONDAY, days: 1, ...a }, s, g, r);
const check = (a: Record<string, unknown>, s?: Script, g?: any) =>
  run("check_time", { at: `${MONDAY} 10:00`, ...a }, s, g);

// --- hours -------------------------------------------------------------------

const person = (over: Partial<Person> = {}): Person => ({
  id: "p",
  name: null,
  address: "p@example.com",
  timeZone: "UTC",
  hours: [{ days: [1, 2, 3, 4, 5], start: "09:00", end: "17:00" }],
  breaks: [{ start: "12:00", end: "13:00" }],
  daysOff: [],
  ...over,
});
const judge = (p: Person, s: Interval) => judgeHours(timetable(p, s), s);
const span = (start: string, end: string) => ({
  start: Date.parse(`${start}:00Z`),
  end: Date.parse(`${end}:00Z`),
});

Deno.test("judgeHours names the reason a slot does not fit", () => {
  const at = (a: string, b: string, p = person(), day = MONDAY) =>
    judge(p, span(`${day}T${a}`, `${day}T${b}`));
  assertEquals(at("09:00", "09:25"), "ok");
  assertEquals(at("11:35", "12:00"), "ok");
  assertEquals(at("11:45", "12:10"), "break");
  assertEquals(at("16:45", "17:10"), "outside-hours");
  assertEquals(at("10:00", "10:25", person(), "2035-01-07"), "non-working-day");
  assertEquals(
    at("10:00", "10:25", person({ daysOff: [MONDAY] })),
    "day-off",
  );
});

Deno.test("judgeHours handles split days, joined blocks and night shifts", () => {
  const split = person({
    breaks: [],
    hours: [
      { days: [1], start: "08:00", end: "11:00" },
      { days: [1], start: "14:00", end: "18:00" },
    ],
  });
  const at = (p: Person, a: string, b: string) => judge(p, span(a, b));
  assertEquals(at(split, `${MONDAY}T10:00`, `${MONDAY}T10:50`), "ok");
  assertEquals(
    at(split, `${MONDAY}T12:00`, `${MONDAY}T12:25`),
    "outside-hours",
  );
  assertEquals(at(split, `${MONDAY}T14:00`, `${MONDAY}T14:25`), "ok");

  const night = person({
    breaks: [{ start: "02:00", end: "03:00" }],
    hours: [{ days: [1], start: "22:00", end: "06:00" }],
  });
  assertEquals(at(night, `${MONDAY}T23:45`, "2035-01-09T00:15"), "ok");
  assertEquals(at(night, "2035-01-09T02:30", "2035-01-09T02:55"), "break");
  assertEquals(
    at(night, `${MONDAY}T01:00`, `${MONDAY}T01:25`),
    "outside-hours",
  );
});

// --- free/busy ---------------------------------------------------------------

Deno.test("readSchedule never reads missing data as free", () => {
  const range = span(`${MONDAY}T09:00`, `${MONDAY}T10:00`);
  for (
    const info of [undefined, {}, { error: { responseCode: "5009" } }]
  ) {
    const c = readSchedule(info, range);
    assertEquals(statusDuring(c, range), "unknown");
    assert(c.error);
  }
  assertEquals(statusDuring(undefined, range), "unknown");
});

Deno.test("readSchedule falls back to the merged view", () => {
  const c = readSchedule(
    { availabilityView: "0230", scheduleItems: [] },
    span(`${MONDAY}T09:00`, `${MONDAY}T10:00`),
  );
  const at = (a: string, b: string) =>
    statusDuring(c, span(`${MONDAY}T${a}`, `${MONDAY}T${b}`));
  assertEquals(at("09:00", "09:15"), "free");
  assertEquals(at("09:15", "09:30"), "busy");
  assertEquals(at("09:30", "09:45"), "oof");
  assertEquals(at("09:45", "10:00"), "free");
});

Deno.test("readSchedule accepts any casing and rejects other zones", () => {
  const range = span(`${MONDAY}T09:00`, `${MONDAY}T10:00`);
  const time = (dateTime: string, timeZone = "UTC") => ({ dateTime, timeZone });
  const item = (status: string, zone?: string) => ({
    availabilityView: "0000",
    scheduleItems: [{
      status,
      start: time(`${MONDAY}T09:00:00.0000000`, zone),
      end: time(`${MONDAY}T10:00:00.0000000`, zone),
    }],
  });
  const read = (s: string) => statusDuring(readSchedule(item(s), range), range);
  assertEquals(read("Busy"), "busy");
  assertEquals(read("workingElsewhere"), "free");
  assertEquals(read("somethingNew"), "unknown");
  let message = "";
  try {
    readSchedule(item("busy", "Pacific Standard Time"), range);
  } catch (e) {
    message = (e as Error).message;
  }
  assertStringIncludes(message, "cannot read");
});

Deno.test("readSchedule treats an incomplete view as unknown", () => {
  const range = span(`${MONDAY}T09:00`, `${MONDAY}T10:00`);
  for (
    const info of [
      { scheduleItems: [] },
      { scheduleItems: [], availabilityView: "" },
      { scheduleItems: [], availabilityView: "0" },
    ]
  ) {
    const c = readSchedule(info, range);
    assertEquals(
      statusDuring(c, span(`${MONDAY}T09:30`, `${MONDAY}T09:45`)),
      "unknown",
    );
    assert(c.error);
  }
  // An occupied view outweighs entries that do not explain it.
  const time = (t: string) => ({ dateTime: `${MONDAY}T${t}`, timeZone: "UTC" });
  const c = readSchedule({
    availabilityView: "2222",
    scheduleItems: [{
      status: "free",
      start: time("09:00:00"),
      end: time("10:00:00"),
    }],
  }, range);
  assertEquals(statusDuring(c, range), "busy");
});

Deno.test("withoutMeeting removes one exact, least severe match", () => {
  const nine = span(`${MONDAY}T09:00`, `${MONDAY}T09:30`);
  const item = (status: "busy" | "tentative" | "oof", over = {}) => ({
    ...nine,
    status,
    exact: true,
    ...over,
  });
  const left = (items: ReturnType<typeof item>[]) =>
    withoutMeeting({ items, error: null }, [nine]).calendar.items
      .map((i) => i.status);
  assertEquals(left([item("busy")]), []);
  assertEquals(left([item("busy"), item("busy")]), ["busy"]);
  assertEquals(left([item("busy"), item("tentative")]), ["busy"]);
  assertEquals(left([item("oof")]), ["oof"]);
  assertEquals(left([item("busy", { end: nine.end + 1 })]), ["busy"]);
  assertEquals(left([item("busy", { exact: false })]), ["busy"]);
});

Deno.test("requestSpans joins near windows and splits long ones", () => {
  const day = 86_400_000;
  const at = (d: number) => ({ start: d * day, end: d * day + 3_600_000 });
  assertEquals(requestSpans([at(0), at(7), at(14)]).length, 1);
  assertEquals(requestSpans([at(0), at(84), at(168)]), [
    at(0),
    at(84),
    at(168),
  ]);
  const long = requestSpans([{ start: 0, end: 70 * day }]);
  assertEquals(long.map((s) => (s.end - s.start) / day), [31, 31, 8]);
  // Rounded out to the view's 15 minutes.
  assertEquals(requestSpans([{ start: 300_000, end: 1_800_000 }]), [
    { start: 0, end: 1_800_000 },
  ]);
});

Deno.test("a repeated wall time is the earlier instant in every zone", () => {
  const at = (d: string, m: number, z: string) =>
    new Date(zonedToUtc(d, m, z)).toISOString().slice(0, 16);
  assertEquals(at("2027-10-31", 90, "Europe/London"), "2027-10-31T00:30");
  assertEquals(at("2027-11-07", 90, NY), "2027-11-07T05:30");
  assertEquals(at("2027-04-04", 150, "Australia/Sydney"), "2027-04-03T15:30");
  // A skipped time moves past the jump: 02:30 becomes 03:30.
  assertEquals(at("2027-03-14", 150, NY), "2027-03-14T07:30");
  assertEquals(at("2027-07-01", 540, "Asia/Kolkata"), "2027-07-01T03:30");
});

Deno.test("candidates align to the display clock in odd-offset zones", () => {
  const got = candidates(
    span(`${MONDAY}T00:00`, `${MONDAY}T02:00`),
    25,
    60,
    "Asia/Kathmandu", // UTC+05:45
  );
  assertEquals(new Date(got[0].start).toISOString().slice(11, 16), "00:15");
  assertEquals(got.length, 2);
});

// --- find_times --------------------------------------------------------------

Deno.test("find_times respects hours, lunch and calendars", async () => {
  // New York and London share 09:00-12:00 New York time; London's day ends at
  // 17:00, which is 12:00 in New York.
  const { data } = await find({
    required: ["alice", "bob"],
    minutes: 50,
    limit: 100,
  }, {
    entries: {
      "alice@example.com": [["busy", `${MONDAY}T14:00`, `${MONDAY}T15:00`]],
    },
  });
  assertEquals(data.found, true);
  assertEquals(
    data.slots.map((s: any) => s.displayStart),
    [`${MONDAY} 10:00`, `${MONDAY} 11:00`],
  );
  assertEquals(data.slots[0].attendees[1].localStart, `${MONDAY} 15:00`);
  assertEquals(data.closest, []);
  assertEquals(data.assumedHours, ["alice", "bob"]);
});

Deno.test("find_times lists the closest times when nothing works", async () => {
  const { data } = await find({ required: ["alice", "bob", "chen"] });
  assertEquals(data.found, false);
  assertEquals(data.slots, []);
  assertEquals(data.closest[0].displayStart, `${MONDAY} 09:00`);
  assertEquals(data.closest[0].unavailable, ["chen"]);
  assertEquals(data.closest[0].attendees[2].hours, "outside-hours");
});

Deno.test("optional people do not rule a time out but rank it lower", async () => {
  const { data } = await find({ required: ["alice"], optional: ["bob"] }, {
    entries: {
      "bob@example.com": [["oof", `${MONDAY}T14:00`, `${MONDAY}T16:00`]],
    },
  });
  assertEquals(data.slots[0].displayStart, `${MONDAY} 11:00`);
  assertEquals(data.slots[0].unavailable, []);
  const nine = data.slots.find((s: any) => s.displayStart.endsWith("09:00"));
  assertEquals(nine.works, true);
  assertEquals(nine.unavailable, ["bob"]);
});

Deno.test("limit is honest about truncation", async () => {
  const { data } = await find({ required: ["alice"], limit: 2 });
  assertEquals(data.slots.length, 2);
  assertEquals(data.truncated, true);
});

Deno.test("an unreadable calendar blocks and is reported", async () => {
  const { data } = await find({ required: ["alice", "bob"] }, {
    errors: { "bob@example.com": "not found" },
  });
  assertEquals(data.found, false);
  assertEquals(data.closest[0].attendees[1].calendar, "unknown");
  assertEquals(data.unreadable, [
    { address: "bob@example.com", error: "not found" },
  ]);
  const omitted = await find({ required: ["alice", "bob"] }, {
    omit: ["bob@example.com"],
  });
  assertEquals(omitted.data.found, false);
});

Deno.test("subjects and locations never reach stored data", async () => {
  const { written } = await find({ required: ["alice"] }, {
    entries: {
      "alice@example.com": [["busy", `${MONDAY}T14:00`, `${MONDAY}T15:00`]],
    },
    extra: { subject: "SECRET-SUBJECT", location: "SECRET-PLACE" },
  });
  assert(!JSON.stringify(written).includes("SECRET"));
});

Deno.test("many calendars are read in batches", async () => {
  const people = Array.from({ length: 12 }, (_, i) => ({
    id: `p${i}`,
    address: `p${i}@example.com`,
    timeZone: NY,
  }));
  const { requests } = await find(
    { required: people.map((p) => p.id) },
    {},
    { people, rooms: [] },
  );
  assertEquals(requests.map((r) => r.schedules.length), [10, 2]);
});

// --- check_time --------------------------------------------------------------

Deno.test("check_time offers free rooms, smallest first", async () => {
  const { data } = await check({ required: ["alice"], needRoom: true }, {
    entries: {
      "small@example.com": [[
        "tentative",
        `${MONDAY}T15:00`,
        `${MONDAY}T16:00`,
      ]],
    },
  });
  assertEquals(data.works, true);
  assertEquals(data.roomsFreeThroughout.map((r: any) => r.id), ["big", "odd"]);

  const none = await check(
    { required: ["alice"], needRoom: true, roomIds: ["small"] },
    { errors: { "small@example.com": "no access" } },
  );
  assertEquals(none.data.works, false);
  assertEquals(none.data.occurrences[0].unknownRooms, ["small"]);
});

Deno.test("minCapacity keeps rooms of unknown size", async () => {
  const { data } = await check({ required: ["alice"], minCapacity: 10 });
  assertEquals(data.roomsFreeThroughout.map((r: any) => r.id), ["big", "odd"]);
  await assertRejects(
    () =>
      check({
        required: ["alice"],
        needRoom: true,
        roomIds: ["small"],
        minCapacity: 10,
      }),
    Error,
    "no configured room fits",
  );
});

Deno.test("a series that breaks at a clock change is caught", async () => {
  // 08:00 New York is 13:00 in London, except in the weeks when only the US
  // has changed its clocks: then it is 12:00, Bob's lunch. In 2035 the US
  // changes on 11 March and the UK on 25 March.
  const early = {
    people: GLOBALS.people.map((p) => ({
      ...p,
      hours: [{ days: [1, 2, 3, 4, 5], start: "08:00", end: "17:00" }],
    })),
  };
  const { data, requests } = await run(
    "check_time",
    {
      required: ["alice", "bob"],
      at: "2035-02-19 08:00",
      everyWeeks: 1,
      until: "2035-04-02",
    },
    {},
    early,
  );
  assertEquals(data.dates, 7);
  assertEquals(
    data.occurrences.filter((o: any) => !o.works).map((o: any) => [
      o.displayStart,
      o.attendees[1].hours,
    ]),
    [["2035-03-12 08:00", "break"], ["2035-03-19 08:00", "break"]],
  );
  // 42 days is read as two spans, each under Graph's 62-day limit.
  assertEquals(requests.length, 2);
});

Deno.test("moving ignores only the named people and room", async () => {
  const own: Entry = ["busy", `${MONDAY}T15:00`, `${MONDAY}T16:00`];
  const script: Script = {
    entries: {
      "alice@example.com": [own],
      "bob@example.com": [own],
      "big@example.com": [own],
      "small@example.com": [own],
      "odd@example.com": [own],
    },
  };
  const moving = {
    from: `${MONDAY} 10:00`,
    minutes: 60,
    people: ["alice"],
    roomId: "small",
  };
  const at = `${MONDAY} 10:30`;
  assertEquals(
    (await check({ required: ["alice"], at }, script)).data.works,
    false,
  );

  const { data } = await check({ required: ["alice"], at, moving }, script);
  assertEquals(data.works, true);
  assertEquals(data.roomsFreeThroughout.map((r: any) => r.id), ["small"]);
  assertEquals(data.occurrences[0].assumedMoved, ["alice", "small"]);

  // Bob is newly invited: his meeting at that time is a real conflict.
  const both = await check(
    { required: ["alice", "bob"], at, moving },
    script,
  );
  assertEquals(both.data.works, false);
  assertEquals(both.data.occurrences[0].unavailable, ["bob"]);

  // Times clear of the original rest on no assumption.
  const found = await find({ required: ["alice"], moving, limit: 100 }, script);
  const by = (t: string) =>
    found.data.slots.find((s: any) => s.displayStart.endsWith(t));
  assertEquals(by("09:00").assumedMoved, []);
  assertEquals(by("10:00").assumedMoved, ["alice", "small"]);

  await assertRejects(
    () =>
      check({
        required: ["alice"],
        moving: { ...moving, people: ["nobody"] },
      }),
    Error,
    "No person with id: nobody",
  );
});

Deno.test("moving a series ignores each date's own booking", async () => {
  // Winter Mondays at 15:30 UTC, long enough to need several requests.
  const mondays = Array.from(
    { length: 9 },
    (_, n) => new Date(Date.parse(MONDAY) + n * 7 * 86_400_000),
  ).map((d) => d.toISOString().slice(0, 10));
  const { data, requests } = await check({
    required: ["alice"],
    at: `${MONDAY} 10:00`,
    minutes: 60,
    everyWeeks: 1,
    until: mondays[8],
    moving: { from: `${MONDAY} 10:30`, people: ["alice"] },
  }, {
    entries: {
      "alice@example.com": mondays.map((
        d,
      ): Entry => ["busy", `${d}T15:30`, `${d}T16:30`]),
    },
  });
  assertEquals([data.dates, data.datesWithConflicts], [9, 0]);
  assertEquals(requests.length, 2);
});

Deno.test("an entry returned by two requests is kept once", async () => {
  const day = 86_400_000;
  const start = Date.parse(`${MONDAY}T00:00:00Z`);
  const split = start + 31 * day;
  const at = (ms: number) => ({
    dateTime: new Date(ms).toISOString().slice(0, 19),
    timeZone: "UTC",
  });
  let calls = 0;
  const calendars = await withMockedFetch(
    (async (req: Request) => {
      calls++;
      const body = await req.json();
      const length = Date.parse(`${body.endTime.dateTime}Z`) -
        Date.parse(`${body.startTime.dateTime}Z`);
      return Response.json({
        value: [{
          scheduleId: "a@example.com",
          availabilityView: "0".repeat(length / 900_000),
          scheduleItems: [{
            status: "busy",
            start: at(split - 1_800_000),
            end: at(split + 1_800_000),
          }],
        }],
      });
    }) as any,
    () =>
      fetchCalendars("t", ["a@example.com"], [{
        start,
        end: start + 40 * day,
      }]),
  ) as any;
  const got = calendars.result ?? calendars;
  assertEquals(calls, 2);
  assertEquals(got.get("a@example.com").items.length, 1);
});

Deno.test("a sparse series reads only around its dates", async () => {
  const { requests } = await check({
    required: ["alice"],
    everyWeeks: 12,
    until: "2035-12-31",
  });
  assertEquals(requests.length, 5);
});

Deno.test("closest is filled even when nobody required is free", async () => {
  const { data } = await find({ required: ["alice"] }, {
    entries: {
      "alice@example.com": [["busy", `${MONDAY}T05:00`, "2035-01-09T05:00"]],
    },
  });
  assertEquals(data.found, false);
  assertEquals(data.closest[0].displayStart, `${MONDAY} 09:00`);
  assertEquals(data.closest[0].attendees[0].calendar, "busy");
});

Deno.test("tentative blocks a person unless allowed", async () => {
  const script: Script = {
    entries: {
      "alice@example.com": [[
        "tentative",
        `${MONDAY}T15:00`,
        `${MONDAY}T16:00`,
      ]],
    },
  };
  assertEquals(
    (await check({ required: ["alice"] }, script)).data.works,
    false,
  );
  const ok = await check({ required: ["alice"], allowTentative: true }, script);
  assertEquals(ok.data.works, true);
  assertEquals(ok.data.occurrences[0].attendees[0].calendar, "tentative");
});

// --- failures and sign-in ----------------------------------------------------

Deno.test("bad input fails with a clear message", async () => {
  const cases: [Record<string, unknown>, string, any?][] = [
    [{ required: ["nobody"] }, "No person with id: nobody"],
    [{ required: ["alice"], roomIds: ["attic"] }, "No room with id: attic"],
    [{ required: ["alice"], at: "2020-01-06 10:00" }, "in the past"],
    [{ required: ["alice"], everyWeeks: 1 }, "go together"],
    [
      { required: ["alice"], everyWeeks: 1, until: "2037-01-01" },
      "more than 53",
    ],
    [{ required: ["alice"] }, "Unknown time zone", {
      people: [{ id: "alice", address: "a@example.com", timeZone: "Mars/X" }],
    }],
    [{ required: ["alice"] }, "Unknown displayTimeZone", {
      displayTimeZone: "Nowhere",
    }],
  ];
  for (const [args, message, globals] of cases) {
    await assertRejects(() => check(args, {}, globals), Error, message);
  }
});

Deno.test("every argument has one JSON type, so key=value input works", () => {
  for (const name of ["find_times", "check_time"] as const) {
    const schema = z.toJSONSchema(model.methods[name].arguments, {
      io: "input",
    });
    for (const [arg, spec] of Object.entries(schema.properties ?? {})) {
      const type = (spec as { type?: unknown }).type;
      assertEquals(typeof type, "string", `${name}.${arg} has no single type`);
    }
  }
});

Deno.test("stepMinutes takes only the listed steps", () => {
  const { arguments: args } = model.methods.find_times;
  for (const stepMinutes of [5, 10, 15, 30, 60]) {
    assertEquals(
      args.parse({ required: ["a"], stepMinutes }).stepMinutes,
      stepMinutes,
    );
  }
  for (const stepMinutes of [0, 7, 20, 45, 120]) {
    assertThrows(() => args.parse({ required: ["a"], stepMinutes }));
  }
});

Deno.test("a refused request explains the permission", async () => {
  const e = await assertRejects(
    () => find({ required: ["alice"] }, { graphStatus: 403 }),
    Error,
    "Calendars.ReadBasic",
  );
  assertStringIncludes(e.message, "HTTP 403");
});

Deno.test("rotated tokens are kept, and a stale one falls back", async () => {
  const first = await find({ required: ["alice"] });
  assertEquals(first.tokensUsed, ["seed"]);
  const kept = first.written.find((w) => w.specName === "bootstrap")!;
  assertEquals(kept.name, "refresh_token");
  assertEquals((kept.data as any).refreshToken, "rotated");

  const later = await find({ required: ["alice"] }, {}, {}, {
    refresh_token: { refreshToken: "stale" },
  });
  assertEquals(later.tokensUsed, ["stale", "seed"]);
});

Deno.test("signing in again takes over from the older token", async () => {
  const records = (main: string, rotated: string) => ({
    main: { refreshToken: "new-login", fetchedAt: main },
    refresh_token: { refreshToken: "kept", fetchedAt: rotated },
  });
  const used = async (main: string, rotated: string) =>
    (await find({ required: ["alice"] }, {}, {}, records(main, rotated)))
      .tokensUsed;
  assertEquals(await used("2035-01-02", "2035-01-01"), ["new-login"]);
  assertEquals(await used("2035-01-01", "2035-01-02"), ["kept"]);
});

Deno.test("a temporary sign-in failure is not called an expiry", async () => {
  const e = await assertRejects(
    () =>
      find({ required: ["alice"] }, { tokenStatus: 503 }, {}, {
        refresh_token: { refreshToken: "kept" },
      }),
    Error,
  );
  assert(!e.message.includes("bootstrap"));
});

Deno.test("one timetable gives the same verdicts as one per slot", () => {
  // A month across the US clock change, with a night shift and a day off.
  const range = span("2035-03-01T00:00", "2035-04-01T00:00");
  for (
    const p of [
      person({ timeZone: NY, daysOff: ["2035-03-14"] }),
      person({
        timeZone: NY,
        hours: [{ days: [0, 6], start: "22:00", end: "06:00" }],
        breaks: [{ start: "23:45", end: "00:30" }],
      }),
    ]
  ) {
    const month = timetable(p, range);
    const seen = new Set<string>();
    for (const slot of candidates(range, 25, 15, NY)) {
      const verdict = judgeHours(month, slot);
      assertEquals(verdict, judge(p, slot));
      seen.add(verdict);
    }
    assert(seen.has("ok") && seen.has("break") && seen.has("non-working-day"));
  }
});

async function signIn(token: Record<string, unknown>, meStatus = 200) {
  const { context, getWrittenResources, getLogs } = createModelTestContext({
    globalArgs: model.globalArguments.parse(GLOBALS),
  } as any);
  const handler = (req: Request) => {
    if (req.url.endsWith("/devicecode")) {
      return Response.json({
        device_code: "dc",
        user_code: "ABCD",
        verification_uri: "https://example.com/device",
        expires_in: 60,
        interval: 0,
      });
    }
    if (req.url.endsWith("/token")) return Response.json(token);
    return Response.json(
      meStatus === 200
        ? { userPrincipalName: "alice@example.com" }
        : { error: { code: "x", message: "no" } },
      { status: meStatus },
    );
  };
  await withMockedFetch(
    handler as any,
    () => model.methods.bootstrap.execute({}, context as never),
  );
  return { written: getWrittenResources(), logs: JSON.stringify(getLogs()) };
}

Deno.test("bootstrap stores the token and never logs it", async () => {
  const token = { access_token: "SECRET-A", refresh_token: "SECRET-R" };
  const { written, logs } = await signIn(token);
  assertEquals(written[0].name, "main");
  assertEquals((written[0].data as any).refreshToken, "SECRET-R");
  assertEquals((written[0].data as any).account, "alice@example.com");
  assertStringIncludes(logs, "ABCD");
  assert(!logs.includes("SECRET"));

  const noProfile = await signIn(token, 403);
  assertEquals((noProfile.written[0].data as any).account, null);
});

Deno.test("bootstrap without a refresh token says what to add", async () => {
  await assertRejects(
    () => signIn({ access_token: "a" }),
    Error,
    "offline_access",
  );
});
