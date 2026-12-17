/**
 * Cadence Tracker — keep regular touchpoints from slipping.
 *
 * Declare subjects (people for one-on-ones, customers for check-ins,
 * systems for reviews — anything that should be seen every so often), give
 * each a cadence in days, and log each touchpoint as it happens. `status`
 * then lists who has never been seen, who is overdue, and who is due soon,
 * the most urgent first.
 *
 * The log is kept as this model's own swamp data, so it is versioned, needs
 * no external store, and any workflow can read it with CEL. Methods: `log`
 * (one or many touchpoints at once), `remove` (undo a mistaken entry) and
 * `status`.
 *
 * No network access, no credentials, no dependencies beyond zod.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import { isDate, isTimeZone, todayIn } from "./_lib/dates.ts";
import { type Entry, statusOf, type Subject } from "./_lib/cadence.ts";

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

/** Instance name the touchpoint log is kept under. */
const HISTORY = "history";

const GlobalArgsSchema = z.object({
  subjects: z.array(z.object({
    id: z.string().min(1).describe("Identifier used when logging"),
    name: z.string().optional().describe("Display name"),
    group: z.string().optional().describe("Optional group, for filtering"),
    cadenceDays: z.number().int().min(1).max(3660).optional().describe(
      "Days allowed between touchpoints (default: defaultCadenceDays)",
    ),
    active: z.boolean().default(true).describe(
      "Inactive subjects keep their history but leave status",
    ),
  })).describe("Everything that should be seen regularly"),
  defaultCadenceDays: z.number().int().min(1).max(3660).default(30).describe(
    "Cadence for subjects that do not set their own",
  ),
  dueSoonDays: z.number().int().min(0).max(365).default(7).describe(
    'Days before the due date at which a subject counts as "due-soon"',
  ),
  timeZone: z.string().default("UTC").describe(
    'IANA zone that decides what "today" is',
  ),
});

type GlobalArgs = z.infer<typeof GlobalArgsSchema>;

const LogArgsSchema = z.object({
  entries: z.array(z.object({
    subjectId: z.string().min(1),
    date: IsoDate.optional().describe("When it happened (default today)"),
    note: z.string().max(2000).optional().describe("Short free-text note"),
  })).min(1).max(500).describe(
    "Touchpoints to record. One run records them all.",
  ),
});

const RemoveArgsSchema = z.object({
  subjectId: z.string().min(1).describe("Subject of the entry to remove"),
  date: IsoDate.describe("Date of the entry to remove"),
});

const StatusArgsSchema = z.object({
  asOf: IsoDate.optional().describe("Date to measure from (default today)"),
  group: z.string().optional().describe("Only subjects in this group"),
  states: z.array(z.enum(["never", "overdue", "due-soon", "ok"])).optional()
    .describe("Only subjects in these states (default: all)"),
  includeInactive: z.boolean().default(false).describe(
    "Also list subjects marked inactive",
  ),
  label: Label.optional().describe(
    'Suffix for the data instance name ("status-<label>")',
  ),
});

const EntrySchema = z.object({
  subjectId: z.string(),
  date: z.string(),
  note: z.string().nullable(),
  loggedAt: z.string(),
});

const HistorySchema = z.object({
  entries: z.array(EntrySchema).describe("Every touchpoint, oldest first"),
  updatedAt: z.string(),
});

const SubjectStatusSchema = z.object({
  id: z.string(),
  name: z.string().nullable(),
  group: z.string().nullable(),
  cadenceDays: z.number(),
  lastDate: z.string().nullable(),
  lastNote: z.string().nullable(),
  nextDue: z.string().nullable(),
  daysSince: z.number().nullable(),
  daysOverdue: z.number().nullable().describe(
    "Days past due; negative means days left",
  ),
  count: z.number(),
  state: z.enum(["never", "overdue", "due-soon", "ok"]),
});

const StatusSchema = z.object({
  asOf: z.string(),
  subjects: z.array(SubjectStatusSchema).describe("Most urgent first"),
  counts: z.object({
    never: z.number(),
    overdue: z.number(),
    dueSoon: z.number(),
    ok: z.number(),
  }),
  orphanedSubjectIds: z.array(z.string()).describe(
    "Ids in the log that are no longer in subjects",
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
  readResource: (
    name: string,
    version?: number,
  ) => Promise<Record<string, unknown> | null>;
  logger: {
    info: (msg: string, props?: Record<string, unknown>) => void;
    warn: (msg: string, props?: Record<string, unknown>) => void;
  };
}

function today(g: GlobalArgs): string {
  if (!isTimeZone(g.timeZone)) {
    throw new Error(`Unknown timeZone "${g.timeZone}"`);
  }
  return todayIn(g.timeZone);
}

function subjectIds(g: GlobalArgs): Set<string> {
  const ids = new Set<string>();
  for (const s of g.subjects) {
    if (ids.has(s.id)) throw new Error(`Duplicate subject id "${s.id}"`);
    ids.add(s.id);
  }
  return ids;
}

async function readHistory(context: Context): Promise<Entry[]> {
  const stored = await context.readResource(HISTORY);
  if (!stored) return [];
  const parsed = HistorySchema.safeParse(stored);
  if (!parsed.success) {
    throw new Error(
      `Stored ${HISTORY} does not match the expected shape: ` +
        parsed.error.issues.map((i) => i.message).join("; "),
    );
  }
  return parsed.data.entries;
}

function sortEntries(entries: Entry[]): Entry[] {
  return [...entries].sort((a, b) =>
    a.date.localeCompare(b.date) || a.subjectId.localeCompare(b.subjectId) ||
    a.loggedAt.localeCompare(b.loggedAt)
  );
}

// =============================================================================
// Model Definition
// =============================================================================

/** Cadence tracker model: log touchpoints and report who is overdue. */
export const model = {
  type: "@aspec451/scheduling/cadence-tracker",
  version: "2026.12.17.1",
  globalArguments: GlobalArgsSchema,

  resources: {
    history: {
      description: "Every logged touchpoint. Written only by log and remove.",
      schema: HistorySchema,
      lifetime: "infinite" as const,
      // Each log or remove writes a new version; older ones are kept so a
      // bad edit can be rolled back by hand.
      garbageCollection: 50,
    },
    status: {
      description: "Each subject's standing against its cadence",
      schema: StatusSchema,
      lifetime: "7d" as const,
      garbageCollection: 10,
    },
  },

  methods: {
    log: {
      description:
        "Record one or more touchpoints. Unknown subjects and future dates " +
        "are rejected; an entry already logged for the same subject and " +
        "date is skipped.",
      arguments: LogArgsSchema,
      execute: async (
        args: z.infer<typeof LogArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const ids = subjectIds(g);
        const now = today(g);
        for (const e of args.entries) {
          if (!ids.has(e.subjectId)) {
            throw new Error(`No subject with id "${e.subjectId}"`);
          }
          if (e.date && e.date > now) {
            throw new Error(
              `${e.subjectId}: ${e.date} is in the future (today is ${now})`,
            );
          }
        }

        const existing = await readHistory(context);
        const seen = new Set(existing.map((e) => `${e.subjectId}|${e.date}`));
        const loggedAt = new Date().toISOString();
        const added: Entry[] = [];
        const skipped: string[] = [];
        for (const e of args.entries) {
          const date = e.date ?? now;
          const key = `${e.subjectId}|${date}`;
          if (seen.has(key)) {
            skipped.push(key);
            continue;
          }
          seen.add(key);
          added.push({
            subjectId: e.subjectId,
            date,
            note: e.note ?? null,
            loggedAt,
          });
        }
        if (skipped.length > 0) {
          context.logger.warn("Already logged, skipped: {skipped}", {
            skipped: skipped.join(", "),
          });
        }

        const handle = await context.writeResource("history", HISTORY, {
          entries: sortEntries([...existing, ...added]),
          updatedAt: loggedAt,
        });
        context.logger.info("Logged {added} touchpoints ({skipped} skipped)", {
          added: added.length,
          skipped: skipped.length,
        });
        return { dataHandles: [handle] };
      },
    },

    remove: {
      description:
        "Remove the logged touchpoint for one subject on one date, to undo " +
        "a mistake. Fails when there is no such entry.",
      arguments: RemoveArgsSchema,
      execute: async (
        args: z.infer<typeof RemoveArgsSchema>,
        context: Context,
      ) => {
        const existing = await readHistory(context);
        const kept = existing.filter((e) =>
          !(e.subjectId === args.subjectId && e.date === args.date)
        );
        if (kept.length === existing.length) {
          throw new Error(
            `No touchpoint logged for "${args.subjectId}" on ${args.date}`,
          );
        }
        const handle = await context.writeResource("history", HISTORY, {
          entries: kept,
          updatedAt: new Date().toISOString(),
        });
        context.logger.info("Removed {n} entries", {
          n: existing.length - kept.length,
        });
        return { dataHandles: [handle] };
      },
    },

    status: {
      description:
        "List each subject's last touchpoint and next due date, the most " +
        "urgent first: never seen, then overdue (most overdue first), then " +
        "due soon, then on track.",
      arguments: StatusArgsSchema,
      execute: async (
        args: z.infer<typeof StatusArgsSchema>,
        context: Context,
      ) => {
        const g = context.globalArgs;
        const ids = subjectIds(g);
        const asOf = args.asOf ?? today(g);
        const entries = await readHistory(context);

        const subjects: Subject[] = g.subjects
          .filter((s) => args.includeInactive || s.active)
          .filter((s) => args.group === undefined || s.group === args.group)
          .map((s) => ({
            id: s.id,
            name: s.name ?? null,
            group: s.group ?? null,
            cadenceDays: s.cadenceDays ?? g.defaultCadenceDays,
          }));
        let rows = statusOf(subjects, entries, asOf, g.dueSoonDays);
        if (args.states) {
          const wanted = new Set(args.states);
          rows = rows.filter((r) => wanted.has(r.state));
        }

        const count = (state: string) =>
          rows.filter((r) => r.state === state).length;
        const orphaned = [
          ...new Set(
            entries.map((e) => e.subjectId).filter((id) => !ids.has(id)),
          ),
        ].sort();

        const handle = await context.writeResource(
          "status",
          instanceName("status", args.label),
          {
            asOf,
            subjects: rows,
            counts: {
              never: count("never"),
              overdue: count("overdue"),
              dueSoon: count("due-soon"),
              ok: count("ok"),
            },
            orphanedSubjectIds: orphaned,
            computedAt: new Date().toISOString(),
          },
        );
        return { dataHandles: [handle] };
      },
    },
  },
};
