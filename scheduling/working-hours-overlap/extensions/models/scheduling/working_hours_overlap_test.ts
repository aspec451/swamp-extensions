// Working Hours Overlap Model Tests
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix no-explicit-any

import {
  assertEquals,
  assertRejects,
  assertStringIncludes,
} from "jsr:@std/assert@1";
import { createModelTestContext } from "@systeminit/swamp-testing";
import { model } from "./working_hours_overlap.ts";
import { offsetMs, zonedToUtc } from "./_lib/dates.ts";

// Synthetic people. Ids and names are placeholders, never real records.
const PEOPLE = [
  { id: "alice", name: "Alice", timeZone: "America/New_York" },
  { id: "bob", name: "Bob", timeZone: "Europe/London" },
  { id: "chen", name: "Chen", timeZone: "Asia/Kolkata" },
];

// 2026-01-12 is a Monday; no zone above changes offset that week.
const MONDAY = "2026-01-12";

function globals(overrides: Record<string, unknown> = {}) {
  return model.globalArguments.parse({ people: PEOPLE, ...overrides });
}

async function runGroup(
  args: Record<string, unknown>,
  g: Record<string, unknown> = {},
) {
  const { context, getWrittenResources, getLogsByLevel } =
    createModelTestContext({ globalArgs: globals(g) });
  const parsed = model.methods.group_overlap.arguments.parse(args);
  await model.methods.group_overlap.execute(parsed, context as never);
  return {
    data: getWrittenResources()[0].data as Record<string, any>,
    written: getWrittenResources(),
    warns: getLogsByLevel("warning"),
  };
}

async function runPairwise(
  args: Record<string, unknown>,
  g: Record<string, unknown> = {},
) {
  const { context, getWrittenResources } = createModelTestContext({
    globalArgs: globals(g),
  });
  const parsed = model.methods.pairwise.arguments.parse(args);
  await model.methods.pairwise.execute(parsed, context as never);
  return getWrittenResources()[0].data as Record<string, any>;
}

// ---------------------------------------------------------------------------
// Date helpers
// ---------------------------------------------------------------------------

Deno.test("zonedToUtc reads wall time in the zone, across DST", () => {
  // New York is UTC-5 in January and UTC-4 in July.
  assertEquals(
    new Date(zonedToUtc("2026-01-12", 9 * 60, "America/New_York"))
      .toISOString(),
    "2026-01-12T14:00:00.000Z",
  );
  assertEquals(
    new Date(zonedToUtc("2026-07-13", 9 * 60, "America/New_York"))
      .toISOString(),
    "2026-07-13T13:00:00.000Z",
  );
  // Half-hour zone.
  assertEquals(
    new Date(zonedToUtc("2026-01-12", 9 * 60, "Asia/Kolkata")).toISOString(),
    "2026-01-12T03:30:00.000Z",
  );
});

Deno.test("zonedToUtc moves a skipped spring-forward time past the jump", () => {
  // 02:30 does not exist in New York on 2026-03-08.
  const t = zonedToUtc("2026-03-08", 2 * 60 + 30, "America/New_York");
  assertEquals(new Date(t).toISOString(), "2026-03-08T07:30:00.000Z");
  assertEquals(offsetMs(t, "America/New_York"), -4 * 3_600_000);
});

// ---------------------------------------------------------------------------
// group_overlap
// ---------------------------------------------------------------------------

Deno.test("group_overlap intersects all three, not just pairs", async () => {
  // Alice 14:00–22:00Z, Bob 09:00–17:00Z, Chen 03:30–11:30Z.
  // Alice∩Bob = 14–17Z and Bob∩Chen = 09–11:30Z, but all three never meet.
  const { data } = await runGroup({ from: MONDAY, days: 1 });
  assertEquals(data.windows, []);
  assertEquals(data.complete, true);

  const pair = await runGroup({ from: MONDAY, days: 1, ids: ["alice", "bob"] });
  assertEquals(pair.data.windows.length, 1);
  assertEquals(pair.data.windows[0].start, "2026-01-12T14:00:00.000Z");
  assertEquals(pair.data.windows[0].end, "2026-01-12T17:00:00.000Z");
  assertEquals(pair.data.windows[0].minutes, 180);
  assertEquals(pair.data.windows[0].local, [
    { id: "alice", start: "2026-01-12 09:00", end: "2026-01-12 12:00" },
    { id: "bob", start: "2026-01-12 14:00", end: "2026-01-12 17:00" },
  ]);
});

Deno.test("group_overlap skips weekends and daysOff", async () => {
  const { data } = await runGroup(
    { from: MONDAY, days: 7, ids: ["alice", "bob"] },
    {
      people: [
        { ...PEOPLE[0], daysOff: ["2026-01-14"] },
        PEOPLE[1],
      ],
    },
  );
  // Mon, Tue, Thu, Fri: Wednesday is off for Alice, weekend for both.
  assertEquals(
    data.windows.map((w: { date: string }) => w.date),
    ["2026-01-12", "2026-01-13", "2026-01-15", "2026-01-16"],
  );
  assertEquals(data.totalMinutes, 4 * 180);
  assertEquals(data.daysWithOverlap, 4);
});

Deno.test("group_overlap handles a shift that crosses midnight", async () => {
  const { data } = await runGroup(
    { from: MONDAY, days: 1, ids: ["night", "bob"] },
    {
      people: [
        // 22:00–06:00 UTC, Monday night into Tuesday.
        { id: "night", timeZone: "UTC", start: "22:00", end: "06:00" },
        // Bob works late on this example: 16:00–23:00 London (= UTC in Jan).
        { ...PEOPLE[1], start: "16:00", end: "23:00" },
      ],
    },
  );
  assertEquals(data.windows.length, 1);
  assertEquals(data.windows[0].displayStart, "22:00");
  assertEquals(data.windows[0].displayEnd, "23:00");
});

Deno.test("group_overlap splits a window at display midnight", async () => {
  const { data } = await runGroup(
    { from: MONDAY, days: 2, ids: ["x", "y"], minMinutes: 1 },
    {
      people: [
        { id: "x", timeZone: "UTC", start: "20:00", end: "04:00" },
        { id: "y", timeZone: "UTC", start: "22:00", end: "02:00" },
      ],
    },
  );
  // Sunday is not a workday, so nothing carries into Monday morning. Monday
  // night's shared 22:00–02:00 splits at midnight; Tuesday night's is cut
  // at the end of the range.
  assertEquals(
    data.windows.map((w: any) => [w.date, w.displayStart, w.displayEnd]),
    [
      ["2026-01-12", "22:00", "24:00"],
      ["2026-01-13", "00:00", "02:00"],
      ["2026-01-13", "22:00", "24:00"],
    ],
  );
});

Deno.test("group_overlap drops windows shorter than minMinutes", async () => {
  const people = [
    { id: "p", timeZone: "UTC", start: "09:00", end: "09:20" },
    { id: "q", timeZone: "UTC", start: "09:00", end: "17:00" },
  ];
  const short = await runGroup({ from: MONDAY, days: 1 }, { people });
  assertEquals(short.data.windows, []);
  const kept = await runGroup({ from: MONDAY, days: 1, minMinutes: 15 }, {
    people,
  });
  assertEquals(kept.data.windows.length, 1);
});

Deno.test("group_overlap reports people without a usable zone", async () => {
  const { data, warns } = await runGroup(
    {
      from: MONDAY,
      days: 1,
      ids: ["alice", "bob", "nozone", "badzone", "ghost"],
    },
    {
      people: [
        ...PEOPLE,
        { id: "nozone" },
        { id: "badzone", timeZone: "Mars/Olympus_Mons" },
      ],
    },
  );
  assertEquals(data.complete, false);
  assertEquals(data.people.map((p: { id: string }) => p.id), ["alice", "bob"]);
  assertEquals(data.skipped.map((s: { id: string }) => s.id), [
    "nozone",
    "badzone",
    "ghost",
  ]);
  assertStringIncludes(data.skipped[1].reason, "Unknown time zone");
  assertEquals(warns.length, 1);
  assertEquals(data.windows.length, 1);
});

Deno.test("group_overlap fails when no one is usable", async () => {
  await assertRejects(
    () => runGroup({ from: MONDAY, ids: ["ghost"] }),
    Error,
    "No person with this id",
  );
});

Deno.test("group_overlap rejects duplicate ids", async () => {
  await assertRejects(
    () => runGroup({ from: MONDAY }, { people: [PEOPLE[0], PEOPLE[0]] }),
    Error,
    "Duplicate person id",
  );
});

Deno.test("group_overlap rejects an unknown display zone", async () => {
  await assertRejects(
    () => runGroup({ from: MONDAY }, { displayTimeZone: "Nowhere/Here" }),
    Error,
    "Unknown displayTimeZone",
  );
});

Deno.test("group_overlap writes under the label", async () => {
  const { written } = await runGroup({ from: MONDAY, label: "leads" });
  assertEquals(written[0].specName, "groupOverlap");
  assertEquals(written[0].name, "group-leads");
  const plain = await runGroup({ from: MONDAY });
  assertEquals(plain.written[0].name, "group");
});

Deno.test("arguments reject bad dates, times and ranges", () => {
  const args = model.methods.group_overlap.arguments;
  assertEquals(args.safeParse({ from: "2026-02-30" }).success, false);
  assertEquals(args.safeParse({ days: 0 }).success, false);
  assertEquals(args.safeParse({ days: 32 }).success, false);
  assertEquals(args.safeParse({ label: "Bad Label" }).success, false);
  assertEquals(
    model.globalArguments.safeParse({
      people: [{ id: "a", start: "25:00" }],
    }).success,
    false,
  );
});

// ---------------------------------------------------------------------------
// breaks
// ---------------------------------------------------------------------------

/** One day of windows for a single person, as [displayStart, displayEnd]. */
async function dayOf(person: Record<string, unknown>, from = MONDAY) {
  const { data } = await runGroup(
    { from, days: 1, minMinutes: 1 },
    { people: [{ id: "p", timeZone: "UTC", ...person }] },
  );
  return data.windows.map((w: any) => [w.displayStart, w.displayEnd]);
}

Deno.test("a break splits the day and is left out of the total", async () => {
  const { data } = await runGroup(
    { from: MONDAY, days: 1, ids: ["alice", "bob"] },
    {
      people: [
        { ...PEOPLE[0], breaks: [{ start: "10:00", end: "10:45" }] },
        PEOPLE[1],
      ],
    },
  );
  // Shared 14:00–17:00Z, minus Alice's break at 15:00–15:45Z.
  assertEquals(
    data.windows.map((w: any) => [w.displayStart, w.displayEnd]),
    [["14:00", "15:00"], ["15:45", "17:00"]],
  );
  assertEquals(data.totalMinutes, 135);
  assertEquals(data.daysWithOverlap, 1);
});

Deno.test("a break keeps its local time when the clocks change", async () => {
  // New York moves to UTC-4 on 2026-03-08; Sao Paulo stays at UTC-3.
  const g = {
    displayTimeZone: "America/New_York",
    people: [
      { id: "ny", timeZone: "America/New_York", start: "08:00" },
      {
        id: "sp",
        timeZone: "America/Sao_Paulo",
        start: "08:00",
        breaks: [{ start: "12:00", end: "13:00" }],
      },
    ],
  };
  const spans = async (from: string) =>
    (await runGroup({ from, days: 1 }, g)).data.windows.map((
      w: any,
    ) => [w.displayStart, w.displayEnd]);
  assertEquals(await spans("2026-03-06"), [["08:00", "10:00"], [
    "11:00",
    "15:00",
  ]]);
  assertEquals(await spans("2026-03-09"), [["08:00", "11:00"], [
    "12:00",
    "16:00",
  ]]);
});

Deno.test("several, overlapping and edge breaks are all removed", async () => {
  assertEquals(
    await dayOf({
      breaks: [
        { start: "12:30", end: "13:30" },
        { start: "12:00", end: "13:00" },
        { start: "08:30", end: "09:15" }, // over the start of the day
        { start: "16:45", end: "17:30" }, // over the end of the day
        { start: "19:00", end: "20:00" }, // outside the day
      ],
    }),
    [["09:15", "12:00"], ["13:30", "16:45"]],
  );
  // A break that covers the whole day leaves nothing.
  assertEquals(
    await dayOf({ breaks: [{ start: "08:00", end: "18:00" }] }),
    [],
  );
});

Deno.test("breaks land on the right side of midnight", async () => {
  const night = { start: "22:00", end: "06:00" };
  const TUESDAY = "2026-01-13";
  // After midnight, in the shift that began on Monday.
  assertEquals(
    await dayOf(
      { ...night, breaks: [{ start: "02:00", end: "03:00" }] },
      TUESDAY,
    ),
    [["00:00", "02:00"], ["03:00", "06:00"], ["22:00", "24:00"]],
  );
  // A break that itself crosses midnight.
  const crossing = [{ start: "23:30", end: "00:30" }];
  assertEquals(
    await dayOf({ ...night, breaks: crossing }, TUESDAY),
    [["00:30", "06:00"], ["22:00", "23:30"]],
  );
  // It also reaches into a shift that starts at midnight.
  assertEquals(
    await dayOf({ start: "00:00", end: "08:00", breaks: crossing }, TUESDAY),
    [["00:30", "08:00"]],
  );
});

Deno.test("defaultBreaks applies unless a person sets breaks", async () => {
  const run = (breaks?: unknown[]) =>
    runGroup({ from: MONDAY, days: 1 }, {
      defaultBreaks: [{ start: "12:00", end: "13:00" }],
      people: [{ id: "p", timeZone: "UTC", breaks }],
    }).then((r) => r.data.totalMinutes);
  assertEquals(await run(), 420);
  assertEquals(await run([]), 480);
  assertEquals(await run([{ start: "12:00", end: "12:30" }]), 450);
});

Deno.test("minMinutes applies to the pieces a break leaves", async () => {
  const { data } = await runGroup({ from: MONDAY, days: 1 }, {
    people: [{
      id: "p",
      timeZone: "UTC",
      breaks: [{ start: "09:20", end: "10:00" }],
    }],
  });
  assertEquals(data.windows.length, 1);
  assertEquals(data.windows[0].displayStart, "10:00");
});

Deno.test("pairwise leaves breaks out of the shared minutes", async () => {
  const data = await runPairwise({ from: MONDAY, days: 1 }, {
    people: [
      { ...PEOPLE[0], breaks: [{ start: "10:00", end: "11:00" }] },
      PEOPLE[1],
    ],
  });
  assertEquals(data.pairs[0].minutes, 120);
  assertEquals(data.pairs[0].daysWithOverlap, 1);
});

Deno.test("breaks reject bad and zero-length times", () => {
  const ok = (start: string, end: string) =>
    model.globalArguments.safeParse({
      people: [{ id: "a", breaks: [{ start, end }] }],
    }).success;
  assertEquals(ok("12:00", "13:00"), true);
  assertEquals(ok("23:30", "00:30"), true);
  assertEquals(ok("12:00", "12:00"), false);
  assertEquals(ok("12:00", "25:00"), false);
  assertEquals(ok("noon", "13:00"), false);
});

// ---------------------------------------------------------------------------
// pairwise
// ---------------------------------------------------------------------------

Deno.test("pairwise lists every pair, lowest overlap first", async () => {
  const data = await runPairwise({ from: MONDAY, days: 1 });
  assertEquals(data.totalPairs, 3);
  assertEquals(data.truncated, false);
  assertEquals(
    data.pairs.map((p: any) => [p.a, p.b, p.minutes]),
    [
      ["alice", "chen", 0],
      ["bob", "chen", 150],
      ["alice", "bob", 180],
    ],
  );
});

Deno.test("pairwise marks truncation honestly", async () => {
  const data = await runPairwise({ from: MONDAY, days: 1, maxPairs: 1 });
  assertEquals(data.pairs.length, 1);
  assertEquals(data.totalPairs, 3);
  assertEquals(data.truncated, true);
});

Deno.test("pairwise needs two usable people", async () => {
  await assertRejects(
    () => runPairwise({ from: MONDAY, ids: ["alice"] }),
    Error,
    "at least two people",
  );
});
