/**
 * Duty Rotation — who is on duty, chairs, or hosts on a given date.
 *
 * Members take turns in order on a repeating schedule: every N days or
 * weeks, the same day each month, or the nth weekday of the month ("third
 * Thursday", "last Friday"). Several roles can be filled at once — a chair
 * and an assistant, a primary and a backup — and by default the assistant
 * at one occurrence is the next occurrence's chair.
 *
 * Absences are covered by the next available member without shifting the
 * rotation, overrides record one-off swaps, and skipped dates (holidays)
 * consume no turn. Every answer is recomputed from configuration, so
 * nothing is stored between runs.
 *
 * Methods: `schedule` (the next N occurrences), `on_duty` (the current and
 * next occurrence around a date), `next_turns` (one member's upcoming turns).
 *
 * Pure computation: no network access, no credentials, no dependencies
 * beyond zod.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import { isDate, isTimeZone, todayIn } from "./_lib/dates.ts";
import {
  assertOverridesLand,
  type Occurrence,
  occurrences,
  type Rotation,
  validate,
} from "./_lib/rotation.ts";

// =============================================================================
// Schemas
// =============================================================================

const IsoDate = z.string().refine(isDate, {
  message: 'Expected a calendar date "YYYY-MM-DD"',
});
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

const GlobalArgsSchema = z.object({
  members: z.array(z.object({
    id: z.string().min(1).describe("Identifier used everywhere else"),
    name: z.string().optional().describe("Display name"),
  })).min(1).describe("Members in rotation order"),
  roles: z.array(z.string().min(1)).min(1).default(["on-duty"]).describe(
    'Roles filled at each occurrence, e.g. ["chair", "assistant"]',
  ),
  startDate: IsoDate.describe(
    "The first occurrence on or after this date starts the rotation",
  ),
  unit: z.enum(["day", "week", "month"]).default("week").describe(
    "Unit the schedule steps in. Weekly occurrences fall on startDate's " +
      "weekday.",
  ),
  every: z.number().int().min(1).max(366).default(1).describe(
    "Step size in units: unit week, every 2 is fortnightly",
  ),
  weekday: z.number().int().min(0).max(6).optional().describe(
    "Month unit only: day of the week, 0 = Sunday … 6 = Saturday. Omit to " +
      "repeat startDate's day of the month.",
  ),
  nth: z.number().int().min(-1).max(5).refine((n) => n !== 0, {
    message: "nth is 1–5, or -1 for the last",
  }).optional().describe(
    "Month unit only: which weekday of the month, 1–5 or -1 for the last. " +
      "A month without a fifth one is skipped.",
  ),
  startIndex: z.number().int().min(0).default(0).describe(
    "Position in members of whoever holds the first role at the first " +
      "occurrence",
  ),
  advance: z.number().int().min(1).default(1).describe(
    "Places the rotation moves on per occurrence. With two roles, 1 makes " +
      "each assistant the next chair; 2 gives disjoint pairs.",
  ),
  skipDates: z.array(IsoDate).default([]).describe(
    "Dates that are not held (holidays); they consume no turn",
  ),
  away: z.array(z.object({
    memberId: z.string().min(1),
    from: IsoDate,
    to: IsoDate,
  })).default([]).describe(
    "Absences, inclusive. The next available member covers; the rotation " +
      "does not shift.",
  ),
  overrides: z.array(z.object({
    date: IsoDate,
    role: z.string().min(1),
    memberId: z.string().min(1),
  })).default([]).describe("One-off reassignments; they win over the rotation"),
  timeZone: z.string().default("UTC").describe(
    'IANA zone that decides what "today" is',
  ),
});

type GlobalArgs = z.infer<typeof GlobalArgsSchema>;

const ScheduleArgsSchema = z.object({
  from: IsoDate.optional().describe("First date to list from (default today)"),
  count: z.number().int().min(1).max(366).default(10).describe(
    "Number of occurrences to list",
  ),
  label: Label.optional().describe(
    'Suffix for the data instance name ("schedule-<label>")',
  ),
});

const OnDutyArgsSchema = z.object({
  date: IsoDate.optional().describe("Date to ask about (default today)"),
  label: Label.optional().describe(
    'Suffix for the data instance name ("on-duty-<label>")',
  ),
});

const NextTurnsArgsSchema = z.object({
  memberId: z.string().min(1).describe("Member to look up"),
  from: IsoDate.optional().describe(
    "First date to search from (default today)",
  ),
  count: z.number().int().min(1).max(50).default(3).describe(
    "Number of turns to find",
  ),
  searchLimit: z.number().int().min(1).max(10_000).default(1_000).describe(
    "Most occurrences to look through before giving up",
  ),
  label: Label.optional().describe(
    'Suffix for the data instance name ("turns-<label>"; default: the ' +
      "member id)",
  ),
});

const AssignmentSchema = z.object({
  role: z.string(),
  memberId: z.string().nullable().describe("Null when no one could take it"),
  name: z.string().nullable(),
  coveredFor: z.string().nullable().describe(
    "Whose turn it was, when someone else covers",
  ),
  override: z.boolean(),
});

const OccurrenceSchema = z.object({
  date: z.string(),
  index: z.number().describe("Position among held occurrences, from 0"),
  assignments: z.array(AssignmentSchema),
});

const ScheduleSchema = z.object({
  from: z.string(),
  occurrences: z.array(OccurrenceSchema),
  unfilled: z.number().describe("Role slots no one could take"),
  truncated: z.boolean().describe(
    "True when the schedule ran out before `count` occurrences",
  ),
  computedAt: z.string(),
});

const OnDutySchema = z.object({
  date: z.string(),
  current: OccurrenceSchema.nullable().describe(
    "The latest occurrence on or before the date",
  ),
  next: OccurrenceSchema.nullable().describe(
    "The first occurrence after the date",
  ),
  isOccurrence: z.boolean().describe("True when the date itself is held"),
  computedAt: z.string(),
});

const TurnSchema = z.object({
  date: z.string(),
  role: z.string(),
  coveringFor: z.string().nullable(),
  override: z.boolean(),
});

const NextTurnsSchema = z.object({
  memberId: z.string(),
  from: z.string(),
  turns: z.array(TurnSchema),
  searched: z.number().describe("Occurrences looked through"),
  truncated: z.boolean().describe(
    "True when fewer than `count` turns were found within searchLimit",
  ),
  computedAt: z.string(),
});

// =============================================================================
// Helpers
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
  };
}

function rotation(g: GlobalArgs): Rotation {
  const r: Rotation = {
    members: g.members,
    roles: g.roles,
    startIndex: g.startIndex,
    advance: g.advance,
    schedule: {
      startDate: g.startDate,
      unit: g.unit,
      every: g.every,
      weekday: g.weekday,
      nth: g.nth,
      skipDates: g.skipDates,
    },
    away: g.away,
    overrides: g.overrides,
  };
  validate(r);
  assertOverridesLand(r);
  return r;
}

function today(g: GlobalArgs): string {
  if (!isTimeZone(g.timeZone)) {
    throw new Error(`Unknown timeZone "${g.timeZone}"`);
  }
  return todayIn(g.timeZone);
}

function countUnfilled(list: Occurrence[]): number {
  return list.reduce(
    (n, o) => n + o.assignments.filter((a) => a.memberId === null).length,
    0,
  );
}

// =============================================================================
// Model Definition
// =============================================================================

/** Duty rotation model: turn-taking on a repeating schedule. */
export const model = {
  type: "@aspec451/scheduling/duty-rotation",
  version: "2026.12.17.1",
  globalArguments: GlobalArgsSchema,

  resources: {
    schedule: {
      description: "Upcoming occurrences and who holds each role",
      schema: ScheduleSchema,
      lifetime: "7d" as const,
      garbageCollection: 10,
    },
    onDuty: {
      description: "The current and next occurrence around a date",
      schema: OnDutySchema,
      lifetime: "1d" as const,
      garbageCollection: 10,
    },
    nextTurns: {
      description: "One member's upcoming turns",
      schema: NextTurnsSchema,
      lifetime: "7d" as const,
      garbageCollection: 10,
    },
  },

  methods: {
    schedule: {
      description:
        "List the next occurrences from a date with who holds each role, " +
        "including cover for absences and overrides.",
      arguments: ScheduleArgsSchema,
      execute: async (
        args: z.infer<typeof ScheduleArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const r = rotation(g);
        const from = args.from ?? today(g);
        const list: Occurrence[] = [];
        for (const o of occurrences(r)) {
          if (o.date < from) continue;
          list.push(o);
          if (list.length >= args.count) break;
        }
        const handle = await context.writeResource(
          "schedule",
          instanceName("schedule", args.label),
          {
            from,
            occurrences: list,
            unfilled: countUnfilled(list),
            truncated: list.length < args.count,
            computedAt: new Date().toISOString(),
          },
        );
        context.logger.info("Listed {count} occurrences from {from}", {
          count: list.length,
          from,
        });
        return { dataHandles: [handle] };
      },
    },

    on_duty: {
      description:
        "Who is on duty around a date: the latest occurrence on or before " +
        "it, and the next one after it.",
      arguments: OnDutyArgsSchema,
      execute: async (
        args: z.infer<typeof OnDutyArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const r = rotation(g);
        const date = args.date ?? today(g);
        let current: Occurrence | null = null;
        let next: Occurrence | null = null;
        for (const o of occurrences(r)) {
          if (o.date <= date) current = o;
          else {
            next = o;
            break;
          }
        }
        const handle = await context.writeResource(
          "onDuty",
          instanceName("on-duty", args.label),
          {
            date,
            current,
            next,
            isOccurrence: current?.date === date,
            computedAt: new Date().toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },

    next_turns: {
      description:
        "One member's upcoming turns from a date, in any role, after cover " +
        "and overrides.",
      arguments: NextTurnsArgsSchema,
      execute: async (
        args: z.infer<typeof NextTurnsArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const r = rotation(g);
        if (!r.members.some((m) => m.id === args.memberId)) {
          throw new Error(`No member with id "${args.memberId}"`);
        }
        const from = args.from ?? today(g);
        const turns: Array<z.infer<typeof TurnSchema>> = [];
        let searched = 0;
        for (const o of occurrences(r)) {
          if (o.date < from) continue;
          if (searched >= args.searchLimit) break;
          searched++;
          for (const a of o.assignments) {
            if (a.memberId === args.memberId) {
              turns.push({
                date: o.date,
                role: a.role,
                coveringFor: a.coveredFor,
                override: a.override,
              });
            }
          }
          if (turns.length >= args.count) break;
        }
        const kept = turns.slice(0, args.count);
        const handle = await context.writeResource(
          "nextTurns",
          instanceName("turns", args.label ?? labelFor(args.memberId)),
          {
            memberId: args.memberId,
            from,
            turns: kept,
            searched,
            truncated: kept.length < args.count,
            computedAt: new Date().toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },
  },
};

/** A data instance name derived from a member id. */
function labelFor(id: string): string {
  const slug = id.toLowerCase().replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "").slice(0, 48).replace(/-+$/, "");
  return slug || "member";
}
