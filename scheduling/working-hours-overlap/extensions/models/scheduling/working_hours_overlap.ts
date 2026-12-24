/**
 * Working Hours Overlap — when do several people's working days coincide?
 *
 * Each person declares an IANA time zone, a start and end time, and the days
 * of the week they work, plus any daily breaks. The model turns those into
 * real UTC intervals over a date range and intersects them, so daylight-saving
 * changes, half-hour zones and shifts that cross midnight come out right with
 * no special cases.
 *
 * Two methods: `group_overlap` finds the windows when *everyone* selected is
 * working at once (a true group intersection, not a chain of pairs), and
 * `pairwise` measures the overlap of every pair, worst first, to show who is
 * hardest to reach from whom.
 *
 * Pure computation: no network access, no credentials, no dependencies
 * beyond zod.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import {
  formatWall,
  isDate,
  isHhMm,
  isTimeZone,
  parseHhMm,
  todayIn,
} from "./_lib/dates.ts";
import {
  assertRange,
  dateRange,
  groupOverlap,
  intersect,
  type Interval,
  localSpan,
  rangeBounds,
  type ResolvedPerson,
  splitAtMidnights,
  totalMinutes,
  workingIntervals,
} from "./_lib/overlap.ts";

// =============================================================================
// Schemas
// =============================================================================

const HhMm = z.string().refine(isHhMm, {
  message: 'Expected a time "HH:MM" between 00:00 and 24:00',
});
const IsoDate = z.string().refine(isDate, {
  message: 'Expected a calendar date "YYYY-MM-DD"',
});
const Weekdays = z.array(z.number().int().min(0).max(6));
const BreakSchema = z.object({
  start: HhMm.describe("Start of the break (local HH:MM)"),
  end: HhMm.describe(
    "End of the break (local HH:MM). Before `start` means the break runs " +
      "past midnight.",
  ),
}).refine(
  // A bad time is already reported by HhMm; parsing it here would throw.
  (b) =>
    !isHhMm(b.start) || !isHhMm(b.end) ||
    parseHhMm(b.start) % 1440 !== parseHhMm(b.end) % 1440,
  { message: "A break must start and end at different times" },
);
const Label = z.string().regex(/^[a-z0-9][a-z0-9-]{0,47}$/, {
  message: "Label must be lowercase letters, digits and hyphens (max 48)",
});

/**
 * The data instance a method writes: its own prefix, plus the label when one
 * is given. Swamp data names are shared by every resource of a model, so
 * each method keeps its own prefix and one cannot overwrite another's output.
 */
function instanceName(prefix: string, label: string | undefined): string {
  return label ? `${prefix}-${label}` : prefix;
}

const PersonSchema = z.object({
  id: z.string().min(1).describe("Identifier used to select this person"),
  name: z.string().optional().describe("Display name"),
  timeZone: z.string().optional().describe(
    'IANA time zone, e.g. "America/New_York". A person without a valid ' +
      "zone is reported under `skipped` rather than failing the run.",
  ),
  start: HhMm.optional().describe("Start of the working day (local HH:MM)"),
  end: HhMm.optional().describe(
    "End of the working day (local HH:MM). At or before `start` means the " +
      "shift ends the next day.",
  ),
  workdays: Weekdays.optional().describe(
    "Days of the week worked, 0 = Sunday … 6 = Saturday",
  ),
  breaks: z.array(BreakSchema).optional().describe(
    "Daily breaks, e.g. lunch, taken out of the working hours. Replaces " +
      "`defaultBreaks`; use [] for no breaks.",
  ),
  daysOff: z.array(IsoDate).optional().describe(
    "Local dates this person does not work (leave, holidays)",
  ),
});

const GlobalArgsSchema = z.object({
  people: z.array(PersonSchema).describe(
    "Everyone the model can compare. Methods select from this list by id.",
  ),
  defaultStart: HhMm.default("09:00").describe(
    "Start time for anyone who does not set `start`",
  ),
  defaultEnd: HhMm.default("17:00").describe(
    "End time for anyone who does not set `end`",
  ),
  defaultWorkdays: Weekdays.default([1, 2, 3, 4, 5]).describe(
    "Working days for anyone who does not set `workdays` (Monday–Friday)",
  ),
  defaultBreaks: z.array(BreakSchema).default([]).describe(
    "Daily breaks for anyone who does not set `breaks`, on their own clock",
  ),
  displayTimeZone: z.string().default("UTC").describe(
    "Zone used for the date range and for each window's display times",
  ),
});

type GlobalArgs = z.infer<typeof GlobalArgsSchema>;

const RangeArgs = {
  ids: z.array(z.string().min(1)).optional().describe(
    "People to include, by id. Omit to include everyone.",
  ),
  from: IsoDate.optional().describe(
    "First date of the range in the display zone. Defaults to today there.",
  ),
  days: z.number().int().min(1).max(31).default(7).describe(
    "Number of days in the range (1–31)",
  ),
  label: Label.optional().describe(
    'Suffix for the data instance name ("group-<label>" or ' +
      '"pairwise-<label>"), so several groups can be kept apart',
  ),
};

const GroupArgsSchema = z.object({
  ...RangeArgs,
  minMinutes: z.number().int().min(1).max(1440).default(30).describe(
    "Drop windows shorter than this many minutes",
  ),
});

const PairwiseArgsSchema = z.object({
  ...RangeArgs,
  maxPairs: z.number().int().min(1).max(5000).default(500).describe(
    "Most pairs to keep in the output, lowest overlap first",
  ),
});

const PersonRefSchema = z.object({
  id: z.string(),
  name: z.string().nullable(),
  timeZone: z.string(),
});

const SkippedSchema = z.object({
  id: z.string(),
  reason: z.string().describe("Why this person was left out"),
});

const LocalSpanSchema = z.object({
  id: z.string(),
  start: z.string().describe("YYYY-MM-DD HH:MM in the person's zone"),
  end: z.string().describe("YYYY-MM-DD HH:MM in the person's zone"),
});

const WindowSchema = z.object({
  date: z.string().describe("Display-zone date the window falls on"),
  start: z.string().describe("ISO 8601 UTC start"),
  end: z.string().describe("ISO 8601 UTC end"),
  minutes: z.number(),
  displayStart: z.string().describe("HH:MM in the display zone"),
  displayEnd: z.string().describe(
    "HH:MM in the display zone (24:00 = midnight)",
  ),
  local: z.array(LocalSpanSchema).describe("The window on each person's clock"),
});

const GroupOverlapSchema = z.object({
  from: z.string(),
  days: z.number(),
  displayTimeZone: z.string(),
  minMinutes: z.number(),
  people: z.array(PersonRefSchema),
  skipped: z.array(SkippedSchema),
  complete: z.boolean().describe(
    "False when anyone asked for was skipped, so the windows cover fewer " +
      "people than requested",
  ),
  windows: z.array(WindowSchema),
  totalMinutes: z.number(),
  daysWithOverlap: z.number(),
  computedAt: z.string(),
});

const PairSchema = z.object({
  a: z.string(),
  b: z.string(),
  minutes: z.number().describe("Shared working minutes over the range"),
  daysWithOverlap: z.number(),
});

const PairwiseOverlapSchema = z.object({
  from: z.string(),
  days: z.number(),
  displayTimeZone: z.string(),
  people: z.array(PersonRefSchema),
  skipped: z.array(SkippedSchema),
  complete: z.boolean(),
  pairs: z.array(PairSchema).describe("Sorted by minutes, lowest first"),
  totalPairs: z.number(),
  truncated: z.boolean().describe("True when pairs were cut to maxPairs"),
  computedAt: z.string(),
});

// =============================================================================
// Selection
// =============================================================================

/** The method context these methods use. */
interface Context {
  globalArgs: GlobalArgs;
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

interface Selection {
  people: ResolvedPerson[];
  skipped: Array<{ id: string; reason: string }>;
}

function select(g: GlobalArgs, ids: string[] | undefined): Selection {
  const seen = new Set<string>();
  for (const p of g.people) {
    if (seen.has(p.id)) throw new Error(`Duplicate person id "${p.id}"`);
    seen.add(p.id);
  }
  const byId = new Map(g.people.map((p) => [p.id, p]));
  const wanted = ids ? [...new Set(ids)] : g.people.map((p) => p.id);
  const people: ResolvedPerson[] = [];
  const skipped: Array<{ id: string; reason: string }> = [];
  for (const id of wanted) {
    const p = byId.get(id);
    if (!p) {
      skipped.push({ id, reason: "No person with this id" });
    } else if (!p.timeZone) {
      skipped.push({ id, reason: "No timeZone set" });
    } else if (!isTimeZone(p.timeZone)) {
      skipped.push({ id, reason: `Unknown time zone "${p.timeZone}"` });
    } else {
      people.push({
        id: p.id,
        name: p.name,
        timeZone: p.timeZone,
        start: p.start ?? g.defaultStart,
        end: p.end ?? g.defaultEnd,
        workdays: p.workdays ?? g.defaultWorkdays,
        breaks: p.breaks ?? g.defaultBreaks,
        daysOff: p.daysOff ?? [],
      });
    }
  }
  return { people, skipped };
}

function personRef(p: ResolvedPerson) {
  return { id: p.id, name: p.name ?? null, timeZone: p.timeZone };
}

/** "HH:MM" on a clock in `timeZone` at the instant `utcMs`. */
function clockTime(utcMs: number, timeZone: string): string {
  return formatWall(utcMs, timeZone).slice(11);
}

function resolveRange(g: GlobalArgs, from: string | undefined, days: number) {
  if (!isTimeZone(g.displayTimeZone)) {
    throw new Error(`Unknown displayTimeZone "${g.displayTimeZone}"`);
  }
  const first = from ?? todayIn(g.displayTimeZone);
  const dates = dateRange(first, days);
  const range = rangeBounds(first, days, g.displayTimeZone);
  assertRange(range);
  return { first, dates, range };
}

function skipSummary(skipped: Selection["skipped"]): string {
  return skipped.map((s) => `${s.id}: ${s.reason}`).join("; ");
}

// =============================================================================
// Model Definition
// =============================================================================

/** Working-hours overlap model: group and pairwise overlap across zones. */
export const model = {
  type: "@aspec451/scheduling/working-hours-overlap",
  version: "2026.12.24.1",
  globalArguments: GlobalArgsSchema,

  upgrades: [
    {
      toVersion: "2026.12.24.1",
      description:
        "Add optional `breaks` per person and `defaultBreaks`. Both default " +
        "to no breaks, so existing instances compute the same overlap.",
      upgradeAttributes: (old: Record<string, unknown>) => old,
    },
  ],

  resources: {
    groupOverlap: {
      description:
        "Windows when every selected person is working at the same time",
      schema: GroupOverlapSchema,
      lifetime: "7d" as const,
      garbageCollection: 10,
    },
    pairwiseOverlap: {
      description: "Shared working minutes for every pair, lowest first",
      schema: PairwiseOverlapSchema,
      lifetime: "7d" as const,
      garbageCollection: 10,
    },
  },

  methods: {
    group_overlap: {
      description:
        "Find the windows in a date range when everyone selected is working " +
        "at once and no one is on a break. People without a usable time " +
        "zone are listed under `skipped` and `complete` is false.",
      arguments: GroupArgsSchema,
      execute: async (
        args: z.infer<typeof GroupArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const { first, dates, range } = resolveRange(g, args.from, args.days);
        const { people, skipped } = select(g, args.ids);
        if (people.length === 0) {
          throw new Error(
            `No one to compare. ${skipSummary(skipped) || "people is empty"}`,
          );
        }
        if (skipped.length > 0) {
          context.logger.warn("Skipped {count} people: {detail}", {
            count: skipped.length,
            detail: skipSummary(skipped),
          });
        }

        const last = dates[dates.length - 1];
        const sets = people.map((p) => workingIntervals(p, first, last, range));
        const common = groupOverlap(sets);
        const pieces = splitAtMidnights(common, dates, g.displayTimeZone)
          .filter((w) => (w.end - w.start) / 60_000 >= args.minMinutes);

        const windows = pieces.map((w) => {
          const dayEnd = rangeBounds(w.date, 1, g.displayTimeZone).end;
          return {
            date: w.date,
            start: new Date(w.start).toISOString(),
            end: new Date(w.end).toISOString(),
            minutes: Math.round((w.end - w.start) / 60_000),
            displayStart: clockTime(w.start, g.displayTimeZone),
            displayEnd: w.end >= dayEnd
              ? "24:00"
              : clockTime(w.end, g.displayTimeZone),
            local: people.map((p) => localSpan(w, p)),
          };
        });

        const handle = await context.writeResource(
          "groupOverlap",
          instanceName("group", args.label),
          {
            from: first,
            days: args.days,
            displayTimeZone: g.displayTimeZone,
            minMinutes: args.minMinutes,
            people: people.map(personRef),
            skipped,
            complete: skipped.length === 0,
            windows,
            totalMinutes: windows.reduce((s, w) => s + w.minutes, 0),
            daysWithOverlap: new Set(windows.map((w) => w.date)).size,
            computedAt: new Date().toISOString(),
          },
        );
        context.logger.info(
          "{windows} shared windows across {people} people over {days} days",
          { windows: windows.length, people: people.length, days: args.days },
        );
        return { dataHandles: [handle] };
      },
    },

    pairwise: {
      description:
        "Measure the shared working minutes of every pair in a date range, " +
        "lowest first, to show who is hardest to reach from whom.",
      arguments: PairwiseArgsSchema,
      execute: async (
        args: z.infer<typeof PairwiseArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const { first, dates, range } = resolveRange(g, args.from, args.days);
        const { people, skipped } = select(g, args.ids);
        if (people.length < 2) {
          throw new Error(
            "Pairwise overlap needs at least two people with a usable time " +
              `zone. ${skipSummary(skipped)}`.trim(),
          );
        }

        const last = dates[dates.length - 1];
        const sets = people.map((p) => workingIntervals(p, first, last, range));
        const pairs: Array<z.infer<typeof PairSchema>> = [];
        for (let i = 0; i < people.length; i++) {
          for (let j = i + 1; j < people.length; j++) {
            const shared: Interval[] = intersect(sets[i], sets[j]);
            const byDay = splitAtMidnights(shared, dates, g.displayTimeZone);
            pairs.push({
              a: people[i].id,
              b: people[j].id,
              minutes: totalMinutes(shared),
              daysWithOverlap: new Set(byDay.map((w) => w.date)).size,
            });
          }
        }
        pairs.sort((x, y) =>
          x.minutes - y.minutes || x.a.localeCompare(y.a) ||
          x.b.localeCompare(y.b)
        );
        const kept = pairs.slice(0, args.maxPairs);

        const handle = await context.writeResource(
          "pairwiseOverlap",
          instanceName("pairwise", args.label),
          {
            from: first,
            days: args.days,
            displayTimeZone: g.displayTimeZone,
            people: people.map(personRef),
            skipped,
            complete: skipped.length === 0,
            pairs: kept,
            totalPairs: pairs.length,
            truncated: kept.length < pairs.length,
            computedAt: new Date().toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },
  },
};
