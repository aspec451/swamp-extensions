/**
 * Version Support Report — the result of `check` as an upgrade list.
 *
 * Shows what is out of support and what ends soon, by owner, then every other
 * release and everything that could not be judged.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
import type { Support } from "../../models/lifecycle/version_support.ts";

/** Most item names listed for one owner before the rest are only counted. */
const MAX_NAMES = 25;

interface Handle {
  name: string;
  specName?: string;
  version?: number;
}

interface ReportContext {
  modelType: unknown;
  modelId: string;
  executionStatus?: string;
  errorMessage?: string;
  dataHandles?: Handle[];
  dataRepository: {
    getContent(
      type: unknown,
      id: string,
      name: string,
      version?: number,
    ): Promise<Uint8Array | null>;
  };
}

type Group = Support["groups"][number];

/** Inventory text is data: keep it from breaking tables or adding markup. */
const safe = (s: string) =>
  s.replace(/\s+/g, " ").replace(/[\\|<>*_`\[\]]/g, "\\$&") || "—";

function names(items: { id: string }[]): string {
  const shown = items.slice(0, MAX_NAMES).map((i) => safe(i.id)).join(", ");
  const rest = items.length - MAX_NAMES;
  return rest > 0 ? `${shown} and ${rest} more` : shown;
}

function when(g: Group): string {
  if (g.endOfSupport === null) {
    return g.status === "ended" ? "ended, no date given" : "none announced";
  }
  return g.endOfSupport + (g.extended ? " (extended)" : "");
}

function table(groups: Group[]): string[] {
  return [
    "| Product | Release | Items | Support ends | Days left | Extended support until |",
    "|---|---|---:|---|---:|---|",
    ...groups.map((g) =>
      `| ${safe(g.product)} | ${safe(g.release)} | ${g.count} | ${when(g)} | ` +
      `${g.daysLeft ?? "—"} | ${g.extendedSupportUntil ?? "—"} |`
    ),
    "",
  ];
}

function details(groups: Group[]): string[] {
  return groups.flatMap((g) => {
    const owners = Map.groupBy(g.items, (i) => i.owner);
    return [
      `**${safe(g.product)} ${safe(g.release)}** (${g.count})`,
      "",
      ...[...owners].sort((a, b) => b[1].length - a[1].length).map((
        [owner, items],
      ) =>
        owner || owners.size > 1
          ? `- ${owner ? safe(owner) : "No owner"} (${items.length}): ${
            names(items)
          }`
          : `- ${names(items)}`
      ),
      "",
    ];
  });
}

/** Renders one stored result. */
export function render(s: Support): string {
  const of = (status: Group["status"]) =>
    s.groups.filter((g) => g.status === status);
  const c = s.counts;
  const lines = [
    `# Version support on ${s.asOf}`,
    "",
    `${c.total} checked: **${c.ended} out of support**, ${c.ending} ending ` +
    `within ${s.warnDays} days, ${c.supported} supported, ${c.unknown} unknown.`,
    "",
  ];
  for (
    const [title, groups] of [
      ["Out of support", of("ended")],
      [`Ending within ${s.warnDays} days`, of("ending")],
    ] as const
  ) {
    if (!groups.length) continue;
    lines.push(`## ${title}`, "", ...table(groups), ...details(groups));
  }
  const supported = of("supported");
  if (supported.length) lines.push("## Supported", "", ...table(supported));
  if (s.unknown.length) {
    lines.push(
      "## Unknown",
      "",
      "Not judged, so do not read these as supported.",
      "",
      "| Version | Items | Why | Which |",
      "|---|---:|---|---|",
      ...s.unknown.map((u) =>
        `| ${safe(`${u.product} ${u.version}`.trim())} | ${u.count} | ` +
        `${safe(u.reason)} | ${names(u.items)} |`
      ),
      "",
    );
  }
  const sources = [...new Set(s.groups.map((g) => g.source))].sort();
  if (sources.length) {
    lines.push("Dates from:", "", ...sources.map((x) => `- ${safe(x)}`), "");
  }
  return lines.join("\n");
}

/** Markdown report on a version-support check. */
export const report = {
  name: "@aspec451/lifecycle/version-support-report",
  description:
    "What is out of support, what ends soon and who owns it, from a check run",
  scope: "method" as const,
  labels: ["lifecycle", "end-of-support"],
  execute: async (
    context: ReportContext,
  ): Promise<{ markdown: string; json: Record<string, unknown> }> => {
    const handle = context.dataHandles?.find((h) =>
      h.specName === "support" || /^support(-|$)/.test(h.name)
    );
    const raw = handle && await context.dataRepository.getContent(
      context.modelType,
      context.modelId,
      handle.name,
      handle.version,
    );
    if (!raw) {
      const why = context.errorMessage ?? "The run stored no result.";
      return {
        markdown: `# Version support\n\nNothing to report. ${safe(why)}\n`,
        json: { found: false, reason: why },
      };
    }
    const support = JSON.parse(new TextDecoder().decode(raw)) as Support;
    const { counts, asOf, warnDays, groups, unknown } = support;
    return {
      markdown: render(support),
      json: { found: true, asOf, warnDays, counts, groups, unknown },
    };
  },
};
