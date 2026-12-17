// Duty Rotation Model Tests
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix no-explicit-any

import { assertEquals, assertRejects, assertThrows } from "jsr:@std/assert@1";
import { createModelTestContext } from "@systeminit/swamp-testing";
import { model } from "./duty_rotation.ts";
import { nthWeekday, occurrenceDates } from "./_lib/rotation.ts";

// Synthetic members. Ids and names are placeholders, never real records.
const MEMBERS = [
  { id: "ana", name: "Ana" },
  { id: "ben", name: "Ben" },
  { id: "cy", name: "Cy" },
  { id: "dee", name: "Dee" },
];

function globals(overrides: Record<string, unknown> = {}) {
  return model.globalArguments.parse({
    members: MEMBERS,
    startDate: "2026-01-05", // a Monday
    ...overrides,
  });
}

async function run(
  method: "schedule" | "on_duty" | "next_turns",
  args: Record<string, unknown>,
  g: Record<string, unknown> = {},
) {
  const { context, getWrittenResources } = createModelTestContext({
    globalArgs: globals(g),
  });
  const m = model.methods[method] as any;
  await m.execute(m.arguments.parse(args), context);
  const w = getWrittenResources()[0];
  return { data: w.data as Record<string, any>, written: w };
}

function who(o: any): Array<string | null> {
  return o.assignments.map((a: any) => a.memberId);
}

// ---------------------------------------------------------------------------
// Dates
// ---------------------------------------------------------------------------

Deno.test("nthWeekday finds third Thursdays and last Fridays", () => {
  assertEquals(nthWeekday(2026, 1, 4, 3), "2026-01-15");
  assertEquals(nthWeekday(2026, 2, 4, 3), "2026-02-19");
  assertEquals(nthWeekday(2026, 1, 5, -1), "2026-01-30");
  assertEquals(nthWeekday(2026, 2, 0, 5), null); // Feb 2026 has four Sundays
});

Deno.test("monthly dates clamp the day and skip missing fifth weekdays", () => {
  const take = (s: any, n: number) => {
    const out: string[] = [];
    for (const d of occurrenceDates(s)) {
      out.push(d);
      if (out.length === n) break;
    }
    return out;
  };
  assertEquals(
    take(
      { startDate: "2026-01-31", unit: "month", every: 1, skipDates: [] },
      3,
    ),
    ["2026-01-31", "2026-02-28", "2026-03-31"],
  );
  // Fifth Thursday: 2026 has them in Jan, Apr, Jul, Oct, Dec.
  assertEquals(
    take({
      startDate: "2026-01-01",
      unit: "month",
      every: 1,
      weekday: 4,
      nth: 5,
      skipDates: [],
    }, 3),
    ["2026-01-29", "2026-04-30", "2026-07-30"],
  );
});

Deno.test("the first month's occurrence before startDate is not held", () => {
  const out: string[] = [];
  for (
    const d of occurrenceDates({
      startDate: "2026-01-20",
      unit: "month",
      every: 1,
      weekday: 4,
      nth: 3,
      skipDates: [],
    })
  ) {
    out.push(d);
    if (out.length === 1) break;
  }
  assertEquals(out, ["2026-02-19"]);
});

// ---------------------------------------------------------------------------
// schedule
// ---------------------------------------------------------------------------

Deno.test("schedule rotates weekly in member order", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 5 });
  assertEquals(data.occurrences.map((o: any) => o.date), [
    "2026-01-05",
    "2026-01-12",
    "2026-01-19",
    "2026-01-26",
    "2026-02-02",
  ]);
  assertEquals(data.occurrences.map((o: any) => who(o)[0]), [
    "ana",
    "ben",
    "cy",
    "dee",
    "ana",
  ]);
  assertEquals(data.truncated, false);
  assertEquals(data.unfilled, 0);
});

Deno.test("with two roles the assistant chairs next time", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 3 }, {
    roles: ["chair", "assistant"],
  });
  assertEquals(data.occurrences.map(who), [
    ["ana", "ben"],
    ["ben", "cy"],
    ["cy", "dee"],
  ]);
});

Deno.test("advance 2 gives disjoint pairs", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 3 }, {
    roles: ["chair", "assistant"],
    advance: 2,
  });
  assertEquals(data.occurrences.map(who), [
    ["ana", "ben"],
    ["cy", "dee"],
    ["ana", "ben"],
  ]);
});

Deno.test("startIndex and every set the phase and step", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 3 }, {
    startIndex: 2,
    every: 2,
  });
  assertEquals(data.occurrences.map((o: any) => [o.date, who(o)[0]]), [
    ["2026-01-05", "cy"],
    ["2026-01-19", "dee"],
    ["2026-02-02", "ana"],
  ]);
});

Deno.test("a skipped date uses no turn", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 3 }, {
    skipDates: ["2026-01-12"],
  });
  assertEquals(data.occurrences.map((o: any) => [o.date, who(o)[0]]), [
    ["2026-01-05", "ana"],
    ["2026-01-19", "ben"],
    ["2026-01-26", "cy"],
  ]);
});

Deno.test("an absent member is covered without shifting the rotation", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 3 }, {
    away: [{ memberId: "ben", from: "2026-01-10", to: "2026-01-14" }],
  });
  assertEquals(
    data.occurrences.map((o: any) => [
      who(o)[0],
      o.assignments[0].coveredFor,
    ]),
    [
      ["ana", null],
      ["cy", "ben"],
      ["cy", null], // cy's own turn still comes next
    ],
  );
});

Deno.test("cover never gives one member two roles", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 1 }, {
    roles: ["chair", "assistant"],
    away: [{ memberId: "ana", from: "2026-01-05", to: "2026-01-05" }],
  });
  // ana is away: ben covers chair, so assistant moves on to cy.
  assertEquals(who(data.occurrences[0]), ["ben", "cy"]);
});

Deno.test("a role no one can take is left unfilled", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 1 }, {
    members: MEMBERS.slice(0, 2),
    roles: ["chair", "assistant"],
    away: [{ memberId: "ana", from: "2026-01-01", to: "2026-01-31" }],
  });
  assertEquals(who(data.occurrences[0]), ["ben", null]);
  assertEquals(data.unfilled, 1);
});

Deno.test("an override wins and is flagged", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 2 }, {
    overrides: [{ date: "2026-01-12", role: "on-duty", memberId: "dee" }],
  });
  assertEquals(data.occurrences[1].assignments[0].memberId, "dee");
  assertEquals(data.occurrences[1].assignments[0].override, true);
  assertEquals(data.occurrences[0].assignments[0].override, false);
});

Deno.test("a fifth weekday that is rare still turns up", async () => {
  const { data } = await run("schedule", { from: "2026-01-01", count: 1 }, {
    unit: "month",
    every: 12,
    weekday: 0,
    nth: 5,
    startDate: "2026-02-01", // a fifth Sunday in February needs a leap year
  });
  assertEquals(data.occurrences[0].date, "2032-02-29");
});

Deno.test("schedule reports truncation when dates run out", async () => {
  const { data } = await run("schedule", { from: "9999-01-01", count: 20 }, {
    unit: "month",
    startDate: "9999-01-01",
  });
  assertEquals(data.occurrences.length, 12);
  assertEquals(data.truncated, true);
});

// ---------------------------------------------------------------------------
// on_duty
// ---------------------------------------------------------------------------

Deno.test("on_duty gives the current and next occurrence", async () => {
  const mid = await run("on_duty", { date: "2026-01-14" });
  assertEquals(mid.data.current.date, "2026-01-12");
  assertEquals(who(mid.data.current), ["ben"]);
  assertEquals(mid.data.next.date, "2026-01-19");
  assertEquals(mid.data.isOccurrence, false);

  const on = await run("on_duty", { date: "2026-01-19" });
  assertEquals(on.data.current.date, "2026-01-19");
  assertEquals(on.data.isOccurrence, true);
});

Deno.test("on_duty before the start has no current occurrence", async () => {
  const { data } = await run("on_duty", { date: "2025-12-01" });
  assertEquals(data.current, null);
  assertEquals(data.next.date, "2026-01-05");
});

// ---------------------------------------------------------------------------
// next_turns
// ---------------------------------------------------------------------------

Deno.test("next_turns finds a member's turns, including cover", async () => {
  const { data, written } = await run(
    "next_turns",
    { memberId: "cy", from: "2026-01-01", count: 2 },
    { away: [{ memberId: "ben", from: "2026-01-12", to: "2026-01-12" }] },
  );
  assertEquals(data.turns, [
    {
      date: "2026-01-12",
      role: "on-duty",
      coveringFor: "ben",
      override: false,
    },
    { date: "2026-01-19", role: "on-duty", coveringFor: null, override: false },
  ]);
  assertEquals(data.truncated, false);
  assertEquals(written.name, "turns-cy");
});

Deno.test("next_turns marks truncation at searchLimit", async () => {
  const { data } = await run("next_turns", {
    memberId: "dee",
    from: "2026-01-01",
    count: 3,
    searchLimit: 5,
  });
  assertEquals(data.turns.length, 1);
  assertEquals(data.searched, 5);
  assertEquals(data.truncated, true);
});

Deno.test("next_turns rejects an unknown member", async () => {
  await assertRejects(
    () => run("next_turns", { memberId: "zed" }),
    Error,
    "No member",
  );
});

Deno.test("each method writes its own data name", async () => {
  const s = await run("schedule", { from: "2026-01-01" });
  const d = await run("on_duty", { date: "2026-01-14" });
  const l = await run("schedule", { from: "2026-01-01", label: "q1" });
  assertEquals(
    [s.written.name, d.written.name, l.written.name],
    ["schedule", "on-duty", "schedule-q1"],
  );
});

// ---------------------------------------------------------------------------
// Validation
// ---------------------------------------------------------------------------

Deno.test("configuration errors are caught before any output", async () => {
  const cases: Array<[Record<string, unknown>, string]> = [
    [{ members: [MEMBERS[0], MEMBERS[0]] }, "Duplicate member id"],
    [{ roles: ["a", "b", "c", "d", "e"] }, "need at least"],
    [{ startIndex: 4 }, "past the last member"],
    [{ weekday: 2 }, "only when unit is month"],
    [{ unit: "month", nth: 2 }, "nth needs a weekday"],
    [
      { away: [{ memberId: "zed", from: "2026-01-01", to: "2026-01-02" }] },
      "unknown member",
    ],
    [
      { away: [{ memberId: "ana", from: "2026-01-09", to: "2026-01-02" }] },
      "ends before",
    ],
    [
      { overrides: [{ date: "2026-01-05", role: "boss", memberId: "ana" }] },
      "unknown role",
    ],
    [
      { overrides: [{ date: "2026-01-06", role: "on-duty", memberId: "ana" }] },
      "not occurrences",
    ],
    [{ timeZone: "Nowhere/Here" }, "Unknown timeZone"],
  ];
  for (const [g, message] of cases) {
    await assertRejects(() => run("schedule", {}, g), Error, message);
  }
});

Deno.test("schema rejects nth 0 and bad dates", () => {
  assertThrows(() => globals({ unit: "month", weekday: 1, nth: 0 }));
  assertThrows(() => globals({ startDate: "2026-13-01" }));
});
