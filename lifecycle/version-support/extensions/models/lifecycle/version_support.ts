/**
 * Version Support — what in an inventory is out of support, and what is next.
 *
 * Takes a list of things and the versions they run, matches each to a release,
 * and ranks the releases by when support ends. Dates come from endoflife.date,
 * or from the configuration for products it does not cover.
 *
 * Anything that cannot be matched to one release is listed under `unknown`
 * with the reason. It is never counted as supported.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import { fetchCatalog } from "./_lib/endoflife.ts";
import {
  findProduct,
  matchRelease,
  type ProductName,
  type Release,
  splitProduct,
} from "./_lib/match.ts";

const DAY_MS = 86_400_000;

// =============================================================================
// Schemas
// =============================================================================

const IsoDate = z.string().refine(
  (s) => {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
    const date = new Date(`${s}T00:00:00Z`);
    return !isNaN(date.getTime()) && date.toISOString().slice(0, 10) === s;
  },
  { message: 'Expected a calendar date "YYYY-MM-DD"' },
);

const CustomReleaseSchema = z.object({
  name: z.string().min(1).describe(
    'Release, e.g. "3.1". It also covers longer versions such as "3.1.2".',
  ),
  endOfSupport: IsoDate.optional().describe(
    "Last day of vendor support. Leave out when the vendor has given none: " +
      "the release is then reported as unknown, not as supported.",
  ),
  endOfExtendedSupport: IsoDate.optional().describe(
    "Last day of extended support, if you can buy it",
  ),
  latest: z.string().optional().describe("Newest version of this release"),
});

const CustomProductSchema = z.object({
  name: z.string().min(1).describe("Product name as your inventory writes it"),
  aliases: z.array(z.string().min(1)).default([]).describe(
    "Other names for the same product",
  ),
  source: z.string().optional().describe(
    "Where the dates come from, e.g. the vendor's lifecycle page",
  ),
  releases: z.array(CustomReleaseSchema).min(1),
});

const GlobalArgsSchema = z.object({
  products: z.array(CustomProductSchema).default([]).describe(
    "Products with your own dates. One named like an endoflife.date product " +
      "replaces it.",
  ),
  warnDays: z.number().int().min(0).max(3650).default(180).describe(
    "Support that ends within this many days is reported as ending",
  ),
});

const text = z.string().nullish().transform((s) => (s ?? "").trim());

const ItemSchema = z.object({
  id: z.string().min(1).describe("Host, device or service name"),
  product: text.describe(
    'Product, e.g. "debian". Leave out when `version` starts with it.',
  ),
  version: text.describe('Version, e.g. "12.4.3" or "Debian 12.4.3"'),
  owner: text.describe("Team or person who would do the upgrade"),
  extended: z.boolean().nullish().transform((b) => b ?? false).describe(
    "True when you have extended support for it",
  ),
});

const CheckArgsSchema = z.object({
  items: z.array(ItemSchema).min(1).max(20_000).describe(
    "What you run. Usually an expression over another model's data.",
  ),
  asOf: IsoDate.optional().describe(
    "Judge support on this date instead of today (UTC), to plan ahead",
  ),
  warnDays: z.number().int().min(0).max(3650).optional().describe(
    "Overrides the model's `warnDays` for this run",
  ),
  label: z.string().regex(/^[a-z0-9][a-z0-9-]{0,47}$/).optional().describe(
    "Keeps this result apart from other inventories, e.g. servers",
  ),
});

const Status = z.enum(["ended", "ending", "supported"]);

const GroupSchema = z.object({
  product: z.string(),
  release: z.string(),
  status: Status,
  endOfSupport: z.string().nullable().describe(
    "The date judged; the extended one for items with extended support",
  ),
  daysLeft: z.number().nullable().describe("Negative once support has ended"),
  extended: z.boolean().describe("Judged on extended support"),
  extendedSupportUntil: z.string().nullable().describe(
    "When extended support ends, if it is offered",
  ),
  endOfActiveSupport: z.string().nullable(),
  latest: z.string().nullable(),
  source: z.string(),
  count: z.number(),
  items: z.array(
    z.object({ id: z.string(), version: z.string(), owner: z.string() }),
  ),
});

const UnknownSchema = z.object({
  product: z.string(),
  version: z.string(),
  reason: z.string(),
  count: z.number(),
  items: z.array(z.object({ id: z.string(), owner: z.string() })),
});

const SupportSchema = z.object({
  asOf: z.string(),
  warnDays: z.number(),
  counts: z.object({
    total: z.number(),
    ended: z.number(),
    ending: z.number(),
    supported: z.number(),
    unknown: z.number(),
  }),
  groups: z.array(GroupSchema).describe("Most urgent first"),
  unknown: z.array(UnknownSchema).describe("Not judged, with the reason"),
  checkedAt: z.string(),
});

type GlobalArgs = z.infer<typeof GlobalArgsSchema>;
type Item = z.infer<typeof ItemSchema>;
type Group = z.infer<typeof GroupSchema>;
/** The stored result of one check. */
export type Support = z.infer<typeof SupportSchema>;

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

// =============================================================================
// Matching and judging
// =============================================================================

interface Source {
  product: ProductName;
  from: string;
  /** Null when endoflife.date's entry could not be understood. */
  releases: Release[] | null;
}

function customSources(products: GlobalArgs["products"]): Source[] {
  return products.map((p) => ({
    product: { name: p.name, label: p.name, aliases: p.aliases },
    from: p.source ?? "your configuration",
    releases: p.releases.map((r) => ({
      name: r.name,
      label: r.name,
      endOfSupport: r.endOfSupport ?? null,
      ended: null,
      endOfActiveSupport: null,
      endOfExtendedSupport: r.endOfExtendedSupport ?? null,
      latest: r.latest ?? null,
    })),
  }));
}

/** The source and bare version an item means, or null. */
function locate(
  item: Item,
  sources: Source[],
): { source: Source; version: string } | null {
  const names = sources.map((s) => s.product);
  const sourceOf = (p: ProductName) => sources[names.indexOf(p)];
  const split = splitProduct(item.version, names);
  if (!item.product) {
    return split &&
      { source: sourceOf(split.product), version: split.version };
  }
  const product = findProduct(item.product, names);
  if (!product) return null;
  // The version may repeat the product: debian + "Debian 12.4".
  const version = split?.product === product ? split.version : item.version;
  return { source: sourceOf(product), version };
}

/**
 * Status of a release on a day. Vendors name the last supported day, so support
 * has ended the day after. Null when nothing is published either way.
 */
function judge(
  release: Release,
  extended: boolean,
  asOf: string,
  warnDays: number,
) {
  const onExtended = extended && release.endOfExtendedSupport !== null;
  const end = onExtended ? release.endOfExtendedSupport : release.endOfSupport;
  if (end === null) {
    if (release.ended === null) return null;
    const status = release.ended ? "ended" as const : "supported" as const;
    return { status, end, daysLeft: null, onExtended };
  }
  const daysLeft = Math.round((Date.parse(end) - Date.parse(asOf)) / DAY_MS);
  const status = daysLeft < 0
    ? "ended" as const
    : daysLeft <= warnDays
    ? "ending" as const
    : "supported" as const;
  return { status, end, daysLeft, onExtended };
}

const RANK = { ended: 0, ending: 1, supported: 2 };

/** Ended before ending before supported; then soonest date, then most items. */
function byUrgency(a: Group, b: Group): number {
  return RANK[a.status] - RANK[b.status] ||
    (a.endOfSupport ?? "9999").localeCompare(b.endOfSupport ?? "9999") ||
    b.count - a.count || a.product.localeCompare(b.product) ||
    a.release.localeCompare(b.release);
}

const messageOf = (e: unknown) => e instanceof Error ? e.message : String(e);

async function check(
  args: z.infer<typeof CheckArgsSchema>,
  context: Context,
): Promise<{ dataHandles: { name: string }[] }> {
  const asOf = args.asOf ?? new Date().toISOString().slice(0, 10);
  const warnDays = args.warnDays ?? context.globalArgs.warnDays;
  const custom = customSources(context.globalArgs.products);
  context.logger.info("Checking {count} items for support on {asOf}", {
    count: args.items.length,
    asOf,
  });

  // Custom products come first, so they win over a public one of that name.
  let sources = custom;
  let catalogProblem = "";
  if (args.items.some((i) => i.version && !locate(i, custom))) {
    try {
      const catalog = await fetchCatalog();
      sources = [
        ...custom,
        ...catalog.map(({ product, releases }) => ({
          product,
          from: `https://endoflife.date/${product.name}`,
          releases,
        })),
      ];
    } catch (e) {
      catalogProblem = messageOf(e);
      context.logger.warn("Could not read the product list: {error}", {
        error: catalogProblem,
      });
    }
  }

  const located = args.items.map((item) => ({
    item,
    at: item.version ? locate(item, sources) : null,
  }));
  const groups = new Map<string, Group>();
  const unknown = new Map<string, Support["unknown"][number]>();
  const notJudged = (item: Item, reason: string) => {
    const key = JSON.stringify([item.product, item.version, reason]);
    const entry = unknown.get(key) ?? {
      product: item.product,
      version: item.version,
      reason,
      count: 0,
      items: [],
    };
    entry.count++;
    entry.items.push({ id: item.id, owner: item.owner });
    unknown.set(key, entry);
  };

  for (const { item, at } of located) {
    if (!item.version) {
      notJudged(item, "no version given");
      continue;
    }
    if (!at) {
      notJudged(item, catalogProblem || "product not recognized");
      continue;
    }
    const { source, version } = at;
    if (!source.releases) {
      notJudged(item, "endoflife.date's entry could not be read");
      continue;
    }
    const match = matchRelease(version, source.product, source.releases);
    if ("problem" in match) {
      notJudged(item, match.problem);
      continue;
    }
    const { release } = match;
    const verdict = judge(release, item.extended, asOf, warnDays);
    if (!verdict) {
      notJudged(item, "no end-of-support date is given for this release");
      continue;
    }
    const key = JSON.stringify([
      source.product.name,
      release.name,
      verdict.onExtended,
      source.from,
    ]);
    const group = groups.get(key) ?? {
      product: source.product.label,
      release: release.name,
      status: verdict.status,
      endOfSupport: verdict.end,
      daysLeft: verdict.daysLeft,
      extended: verdict.onExtended,
      extendedSupportUntil: release.endOfExtendedSupport,
      endOfActiveSupport: release.endOfActiveSupport,
      latest: release.latest,
      source: source.from,
      count: 0,
      items: [],
    };
    group.count++;
    group.items.push({
      id: item.id,
      version: item.version,
      owner: item.owner,
    });
    groups.set(key, group);
  }

  if (groups.size === 0 && catalogProblem) {
    throw new Error(`Nothing could be checked: ${catalogProblem}`);
  }

  const ranked = [...groups.values()].sort(byUrgency);
  const total = (status: Group["status"]) =>
    ranked.reduce((n, g) => g.status === status ? n + g.count : n, 0);
  const result: Support = {
    asOf,
    warnDays,
    counts: {
      total: args.items.length,
      ended: total("ended"),
      ending: total("ending"),
      supported: total("supported"),
      unknown: [...unknown.values()].reduce((n, u) => n + u.count, 0),
    },
    groups: ranked,
    unknown: [...unknown.values()].sort((a, b) => b.count - a.count),
    checkedAt: new Date().toISOString(),
  };
  const handle = await context.writeResource(
    "support",
    args.label ? `support-${args.label}` : "support",
    result,
  );
  context.logger.info(
    "{total} checked: {ended} out of support, {ending} ending within " +
      "{warnDays} days, {supported} supported, {unknown} unknown",
    { ...result.counts, warnDays },
  );
  return { dataHandles: [handle] };
}

// =============================================================================
// Model Definition
// =============================================================================

/** Version support: an inventory ranked by when vendor support ends. */
export const model = {
  type: "@aspec451/lifecycle/version-support",
  version: "2026.12.24.1",
  globalArguments: GlobalArgsSchema,
  reports: ["@aspec451/lifecycle/version-support-report"],

  resources: {
    support: {
      description: "Releases in use ranked by end of support, and unknowns",
      schema: SupportSchema,
      lifetime: "90d" as const,
      garbageCollection: 10,
    },
  },

  methods: {
    check: {
      description:
        "Match an inventory to end-of-support dates and rank what needs " +
        "upgrading first. Versions that cannot be matched are listed with " +
        "the reason. Read-only.",
      arguments: CheckArgsSchema,
      execute: check,
    },
  },
};
