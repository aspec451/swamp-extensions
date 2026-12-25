// Version Support Report Tests
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { assert, assertEquals, assertStringIncludes } from "jsr:@std/assert@1";
import { model, type Support } from "../../models/lifecycle/version_support.ts";
import { render, report } from "./version_support_report.ts";

const group = {
  product: "Debian",
  release: "12.10",
  status: "ended" as const,
  endOfSupport: "2023-07-25",
  daysLeft: -1248,
  extended: false,
  extendedSupportUntil: null,
  endOfActiveSupport: null,
  latest: "12.10",
  source: "https://endoflife.date/debian",
  count: 2,
  items: [
    { id: "a|b", version: "12.10", owner: "Team <A>" },
    { id: "c", version: "12.10", owner: "" },
  ],
};
const SUPPORT: Support = {
  asOf: "2026-12-24",
  warnDays: 180,
  counts: { total: 32, ended: 2, ending: 0, supported: 0, unknown: 30 },
  groups: [group],
  unknown: [{
    product: "",
    version: "",
    reason: "no version given",
    count: 30,
    items: Array.from({ length: 30 }, (_, i) => ({ id: `n${i}`, owner: "" })),
  }],
  checkedAt: "2026-12-24T00:00:00.000Z",
};

const context = (content: Uint8Array | null, errorMessage?: string) => ({
  modelType: model.type,
  modelId: "m",
  errorMessage,
  dataHandles: content ? [{ name: "support-servers", version: 1 }] : [],
  dataRepository: { getContent: () => Promise.resolve(content) },
});

Deno.test("lists owners, unknowns and sources, and escapes text", () => {
  const md = render(SUPPORT);
  assertStringIncludes(md, "**2 out of support**");
  assertStringIncludes(md, "- Team \\<A\\> (1): a\\|b");
  assertStringIncludes(md, "- No owner (1): c");
  assertStringIncludes(md, "and 5 more");
  assertStringIncludes(md, "do not read these as supported");
  assertStringIncludes(md, "https://endoflife.date/debian");
  assert(!md.includes("## Supported"));
  assert(!md.includes("## Ending"));
});

Deno.test("reads the stored result", async () => {
  const bytes = new TextEncoder().encode(JSON.stringify(SUPPORT));
  const { markdown, json } = await report.execute(context(bytes));
  assertEquals(markdown, render(SUPPORT));
  assertEquals(json.counts, SUPPORT.counts);
});

Deno.test("says why when the run stored nothing", async () => {
  const { markdown, json } = await report.execute(context(null, "it broke"));
  assertStringIncludes(markdown, "it broke");
  assertEquals(json.found, false);
});

Deno.test("the model runs this report by default", () => {
  assertEquals(model.reports, [report.name]);
});
