// Cadence Tracker Model Tests
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix no-explicit-any

import { assertEquals, assertRejects } from "jsr:@std/assert@1";
import { createModelTestContext } from "@systeminit/swamp-testing";
import { model } from "./cadence_tracker.ts";

// Synthetic subjects. Ids and names are placeholders, never real records.
const SUBJECTS = [
  { id: "ana", name: "Ana", group: "red" },
  { id: "ben", name: "Ben", group: "red", cadenceDays: 14 },
  { id: "cy", group: "blue" },
  { id: "dee", group: "blue", active: false },
];

function globals(overrides: Record<string, unknown> = {}) {
  return model.globalArguments.parse({ subjects: SUBJECTS, ...overrides });
}

function entry(subjectId: string, date: string, note: string | null = null) {
  return { subjectId, date, note, loggedAt: `${date}T12:00:00.000Z` };
}

async function run(
  method: "log" | "remove" | "status",
  args: Record<string, unknown>,
  stored: Array<ReturnType<typeof entry>> | null = null,
  g: Record<string, unknown> = {},
) {
  const { context, getWrittenResources, getLogsByLevel } =
    createModelTestContext({
      globalArgs: globals(g),
      storedResources: stored
        ? { history: { entries: stored, updatedAt: "2026-01-01T00:00:00Z" } }
        : {},
    });
  const m = model.methods[method] as any;
  await m.execute(m.arguments.parse(args), context);
  const w = getWrittenResources()[0];
  return {
    data: w.data as Record<string, any>,
    written: w,
    warns: getLogsByLevel("warning"),
  };
}

// ---------------------------------------------------------------------------
// log
// ---------------------------------------------------------------------------

Deno.test("log records several entries in one run, sorted", async () => {
  const { data, written } = await run("log", {
    entries: [
      { subjectId: "ben", date: "2026-01-10", note: "planning" },
      { subjectId: "ana", date: "2026-01-03" },
    ],
  });
  assertEquals(written.specName, "history");
  assertEquals(written.name, "history");
  assertEquals(
    data.entries.map((e: any) => [e.subjectId, e.date, e.note]),
    [
      ["ana", "2026-01-03", null],
      ["ben", "2026-01-10", "planning"],
    ],
  );
});

Deno.test("log appends to the stored history", async () => {
  const { data } = await run(
    "log",
    { entries: [{ subjectId: "cy", date: "2026-01-20" }] },
    [entry("ana", "2026-01-03")],
  );
  assertEquals(data.entries.length, 2);
  assertEquals(data.entries[0].subjectId, "ana");
});

Deno.test("log skips an entry already logged for that date", async () => {
  const { data, warns } = await run(
    "log",
    {
      entries: [
        { subjectId: "ana", date: "2026-01-03" },
        { subjectId: "ana", date: "2026-01-04" },
        { subjectId: "ana", date: "2026-01-04" },
      ],
    },
    [entry("ana", "2026-01-03")],
  );
  assertEquals(data.entries.map((e: any) => e.date), [
    "2026-01-03",
    "2026-01-04",
  ]);
  assertEquals(warns.length, 1);
});

Deno.test("log defaults the date to today", async () => {
  const { data } = await run("log", { entries: [{ subjectId: "ana" }] });
  assertEquals(data.entries[0].date, new Date().toISOString().slice(0, 10));
});

Deno.test("log rejects unknown subjects and future dates", async () => {
  await assertRejects(
    () => run("log", { entries: [{ subjectId: "zed", date: "2026-01-01" }] }),
    Error,
    "No subject",
  );
  await assertRejects(
    () => run("log", { entries: [{ subjectId: "ana", date: "2999-01-01" }] }),
    Error,
    "in the future",
  );
});

Deno.test("log refuses a corrupted stored history", async () => {
  const { context } = createModelTestContext({
    globalArgs: globals(),
    storedResources: { history: { entries: [{ nope: true }] } },
  });
  await assertRejects(
    () =>
      model.methods.log.execute(
        model.methods.log.arguments.parse({
          entries: [{ subjectId: "ana", date: "2026-01-01" }],
        }),
        context as never,
      ),
    Error,
    "does not match",
  );
});

Deno.test("duplicate subject ids are rejected", async () => {
  await assertRejects(
    () =>
      run("status", { asOf: "2026-01-01" }, null, {
        subjects: [SUBJECTS[0], SUBJECTS[0]],
      }),
    Error,
    "Duplicate subject id",
  );
});

// ---------------------------------------------------------------------------
// remove
// ---------------------------------------------------------------------------

Deno.test("remove deletes the matching entry only", async () => {
  const { data } = await run(
    "remove",
    { subjectId: "ana", date: "2026-01-03" },
    [entry("ana", "2026-01-03"), entry("ana", "2026-01-10")],
  );
  assertEquals(data.entries.map((e: any) => e.date), ["2026-01-10"]);
});

Deno.test("remove fails when nothing matches", async () => {
  await assertRejects(
    () =>
      run("remove", { subjectId: "ana", date: "2026-02-01" }, [
        entry("ana", "2026-01-03"),
      ]),
    Error,
    "No touchpoint logged",
  );
  await assertRejects(
    () => run("remove", { subjectId: "ana", date: "2026-02-01" }),
    Error,
    "No touchpoint logged",
  );
});

// ---------------------------------------------------------------------------
// status
// ---------------------------------------------------------------------------

const HISTORY = [
  entry("ana", "2025-12-01", "first"),
  entry("ana", "2026-01-02", "second"), // due 2026-02-01
  entry("ben", "2026-01-01"), // 14-day cadence: due 2026-01-15
  entry("ghost", "2026-01-05"), // no longer a subject
];

Deno.test("status ranks never, overdue, due-soon, ok", async () => {
  const { data } = await run("status", { asOf: "2026-01-27" }, HISTORY);
  assertEquals(
    data.subjects.map((s: any) => [s.id, s.state, s.daysOverdue]),
    [
      ["cy", "never", null],
      ["ben", "overdue", 12],
      ["ana", "due-soon", -5],
    ],
  );
  const ana = data.subjects[2];
  assertEquals(ana.lastDate, "2026-01-02");
  assertEquals(ana.lastNote, "second");
  assertEquals(ana.nextDue, "2026-02-01");
  assertEquals(ana.daysSince, 25);
  assertEquals(ana.count, 2);
  assertEquals(data.counts, { never: 1, overdue: 1, dueSoon: 1, ok: 0 });
  assertEquals(data.orphanedSubjectIds, ["ghost"]);
});

Deno.test("status ignores entries after asOf", async () => {
  const { data } = await run("status", { asOf: "2025-12-15" }, HISTORY);
  const ana = data.subjects.find((s: any) => s.id === "ana");
  assertEquals(ana.lastDate, "2025-12-01");
  assertEquals(ana.state, "ok");
  assertEquals(data.subjects.find((s: any) => s.id === "ben").state, "never");
});

Deno.test("status filters by group, state and active", async () => {
  const red = await run(
    "status",
    { asOf: "2026-01-27", group: "red" },
    HISTORY,
  );
  assertEquals(red.data.subjects.map((s: any) => s.id), ["ben", "ana"]);

  const overdue = await run(
    "status",
    { asOf: "2026-01-27", states: ["overdue"] },
    HISTORY,
  );
  assertEquals(overdue.data.subjects.map((s: any) => s.id), ["ben"]);

  const all = await run(
    "status",
    { asOf: "2026-01-27", includeInactive: true },
    HISTORY,
  );
  assertEquals(all.data.subjects.map((s: any) => s.id).sort(), [
    "ana",
    "ben",
    "cy",
    "dee",
  ]);
});

Deno.test("status with no history lists everyone as never", async () => {
  const { data, written } = await run("status", {
    asOf: "2026-01-27",
    label: "weekly",
  });
  assertEquals(data.counts.never, 3);
  assertEquals(written.name, "status-weekly");
});

Deno.test("dueSoonDays sets the due-soon window", async () => {
  const { data } = await run("status", { asOf: "2026-01-20" }, HISTORY, {
    dueSoonDays: 14,
  });
  assertEquals(
    data.subjects.find((s: any) => s.id === "ana").state,
    "due-soon",
  );
  const tight = await run("status", { asOf: "2026-01-20" }, HISTORY, {
    dueSoonDays: 3,
  });
  assertEquals(
    tight.data.subjects.find((s: any) => s.id === "ana").state,
    "ok",
  );
});

Deno.test("an unknown timeZone is rejected", async () => {
  await assertRejects(
    () => run("status", {}, null, { timeZone: "Nowhere/Here" }),
    Error,
    "Unknown timeZone",
  );
});
