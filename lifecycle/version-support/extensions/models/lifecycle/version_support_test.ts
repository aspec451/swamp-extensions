// Version Support Model Tests
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix no-explicit-any

import {
  assertEquals,
  assertRejects,
  assertStringIncludes,
  assertThrows,
} from "jsr:@std/assert@1";
import {
  createModelTestContext,
  withMockedFetch,
} from "@systeminit/swamp-testing";
import { fetchCatalog } from "./_lib/endoflife.ts";
import {
  matchRelease,
  normalize,
  type ProductName,
  type Release,
  splitProduct,
} from "./_lib/match.ts";
import { model } from "./version_support.ts";

const rel = (
  name: string,
  eolFrom: string | null,
  more: Record<string, unknown> = {},
) => ({
  name,
  label: name,
  isEol: false,
  eolFrom,
  eoasFrom: null,
  eoesFrom: null,
  latest: { name: `${name}.9` },
  ...more,
});

const CATALOG = [
  { name: "debian", label: "Debian", aliases: ["debian-linux"] },
  { name: "example-server", label: "Microsoft Example Server", aliases: [] },
  {
    name: "example-server-core",
    label: "Microsoft Example Server Core",
    aliases: [],
  },
  { name: "python", label: "Python", aliases: [] },
];
const PRODUCTS: Record<string, unknown[]> = {
  debian: [
    rel("14.2", "2029-05-20", {
      label: "14.2 'Example Name' (LTS)",
      eoesFrom: "2034-04-20",
    }),
    rel("12.10", "2023-07-25"),
    rel("12.4", "2027-06-10", { eoesFrom: "2032-04-25" }),
    rel("6.10", "2009-05-01"),
  ],
  "example-server": [
    rel("7", "2031-10-20", { label: "Example Server 7 (LTSC)" }),
    rel("5-r2", "2023-10-15", {
      label: "Example Server 5 R2 (LTSC)",
      eoesFrom: "2026-10-20",
    }),
    rel("5", "2023-10-15", { label: "Example Server 5 (LTSC)" }),
    rel("4-r2-sp1", "2020-01-20"),
    rel("4-sp2", "2019-01-20"),
  ],
  "example-server-core": [rel("7", "2026-01-01")],
  python: [
    rel("8.0", null),
    rel("7.0", null, { isEol: true }),
    rel("6.0", null, { isEol: null }),
  ],
};

const FULL = CATALOG.map((p) => ({ ...p, releases: PRODUCTS[p.name] }));

const CUSTOM = [{
  name: "ExampleOS",
  aliases: ["Example Operating System"],
  source: "https://vendor.example.com/lifecycle",
  releases: [
    { name: "3.1", endOfSupport: "2030-01-01" },
    { name: "4.0" },
  ],
}];

async function run(
  items: Record<string, unknown>[],
  args: Record<string, unknown> = {},
  globals: Record<string, unknown> = {},
  respond?: () => Response,
) {
  const { context, getWrittenResources } = createModelTestContext({
    globalArgs: model.globalArguments.parse(globals),
  } as any);
  const requests: Request[] = [];
  const method = model.methods.check;
  const parsed = method.arguments.parse({
    items,
    asOf: "2026-12-24",
    ...args,
  });
  await withMockedFetch((req: Request) => {
    requests.push(req);
    return respond?.() ?? Response.json({ result: FULL });
  }, () => method.execute(parsed, context as any));
  const [written] = getWrittenResources();
  // The stored data must satisfy the declared schema.
  const data = model.resources.support.schema.parse(written.data);
  return { data, requests, name: written.name };
}

const ids = (g: { items: { id: string }[] }) => g.items.map((i) => i.id);

Deno.test("ranks ended, then ending, then supported, soonest first", async () => {
  const { data, name } = await run([
    { id: "a", version: "Debian 14.2" },
    { id: "b", version: "Example Server 7" },
    { id: "c", version: "Debian 12.4.3" },
    { id: "d", version: "Example Server 5 R2 Standard" },
    { id: "e", version: "Debian 12.10" },
  ]);
  assertEquals(name, "support");
  assertEquals(data.groups.map((g) => [g.release, g.status]), [
    ["12.10", "ended"],
    ["5-r2", "ended"],
    ["12.4", "ending"],
    ["14.2", "supported"],
    ["7", "supported"],
  ]);
  assertEquals(data.counts, {
    total: 5,
    ended: 2,
    ending: 1,
    supported: 2,
    unknown: 0,
  });
  assertEquals(data.groups[2].daysLeft, 168);
  assertEquals(data.groups[2].source, "https://endoflife.date/debian");
});

Deno.test("the last supported day still counts as supported time", async () => {
  const items = [{ id: "a", version: "Debian 12.4" }];
  const on = await run(items, { asOf: "2027-06-10", warnDays: 0 });
  assertEquals(on.data.groups[0].status, "ending");
  assertEquals(on.data.groups[0].daysLeft, 0);
  const after = await run(items, { asOf: "2027-06-11", warnDays: 0 });
  assertEquals(after.data.groups[0].status, "ended");
  const before = await run(items, { asOf: "2027-06-09", warnDays: 0 });
  assertEquals(before.data.groups[0].status, "supported");
});

Deno.test("extended support is used only for items that have it", async () => {
  const { data } = await run([
    { id: "paid", version: "Debian 12.4", extended: true },
    { id: "free", version: "Debian 12.4" },
    { id: "none", version: "Debian 12.10", extended: true },
  ], { asOf: "2028-01-01" });
  const by = Object.fromEntries(data.groups.map((g) => [ids(g)[0], g]));
  assertEquals(by.paid.status, "supported");
  assertEquals(by.paid.endOfSupport, "2032-04-25");
  assertEquals(by.free.status, "ended");
  assertEquals(by.free.extendedSupportUntil, "2032-04-25");
  assertEquals([by.none.status, by.none.extended], ["ended", false]);
});

Deno.test("releases without a date follow the published statement", async () => {
  const { data } = await run([
    { id: "a", product: "python", version: "8.0.1" },
    { id: "b", product: "python", version: "7.0.1" },
    { id: "c", product: "python", version: "6.0.1" },
  ]);
  assertEquals(data.groups.map((g) => [g.release, g.status, g.daysLeft]), [
    ["7.0", "ended", null],
    ["8.0", "supported", null],
  ]);
  assertStringIncludes(data.unknown[0].reason, "no end-of-support date");
});

Deno.test("custom products need no request and never read as supported undated", async () => {
  const { data, requests } = await run(
    [
      { id: "x1", version: "ExampleOS 3.1b2-x5", owner: "team-x" },
      { id: "x2", product: "example operating system", version: "4.0b1" },
    ],
    {},
    { products: CUSTOM },
  );
  assertEquals(requests.length, 0);
  assertEquals(data.groups.length, 1);
  assertEquals(data.groups[0].source, "https://vendor.example.com/lifecycle");
  assertEquals(data.groups[0].items[0].owner, "team-x");
  assertEquals(data.counts.unknown, 1);
});

Deno.test("a custom product replaces the public one of that name", async () => {
  const { data } = await run(
    [{ id: "a", version: "Debian 12.4" }, { id: "b", version: "Python 8.0" }],
    {},
    {
      products: [{
        name: "debian",
        releases: [{ name: "12.4", endOfSupport: "2040-01-01" }],
      }],
    },
  );
  const debian = data.groups.find((g) => g.product === "debian")!;
  assertEquals(debian.endOfSupport, "2040-01-01");
  assertEquals(debian.source, "your configuration");
});

Deno.test("the request is the same whatever is checked", async () => {
  const seen = [];
  for (const version of ["Debian 12.4", "Python 8.0", "SecretApp 9.9"]) {
    const { requests } = await run([
      { id: "secret-host", version, owner: "secret-team" },
    ]);
    seen.push(requests.map((r) => [
      r.method,
      r.url,
      r.body,
      [...r.headers],
    ]));
  }
  assertEquals(seen[0].length, 1);
  assertEquals(seen[0][0].slice(0, 3), [
    "GET",
    "https://endoflife.date/api/v1/products/full",
    null,
  ]);
  assertEquals(seen[1], seen[0]);
  assertEquals(seen[2], seen[0]);
});

Deno.test("what cannot be matched is unknown, with the reason", async () => {
  const { data } = await run([
    { id: "a", version: null },
    { id: "b", version: "SecretApp 9.9" },
    { id: "c", version: "Debian 99.4" },
    { id: "d", version: "Debian 12" },
    { id: "e", version: "Python agent 6.0" },
    { id: "f", version: "Debian 99.4" },
  ]);
  assertEquals(data.groups, []);
  assertEquals(data.counts.unknown, 6);
  const reasons = Object.fromEntries(
    data.unknown.map((u) => [ids(u).join(), u.reason]),
  );
  assertEquals(reasons["a"], "no version given");
  assertEquals(reasons["b"], "product not recognized");
  assertEquals(reasons["c,f"], "no Debian release matches");
  assertEquals(reasons["d"], "matches several releases: 12.10, 12.4");
  assertEquals(reasons["e"], "product not recognized");
});

Deno.test("one unreadable product leaves the others judged", async () => {
  const { data } = await run(
    [{ id: "a", version: "Debian 12.4" }, { id: "b", version: "Python 8.0" }],
    {},
    {},
    () =>
      Response.json({
        result: FULL.map((p) =>
          p.name === "python" ? { ...p, releases: [{ name: 1 }] } : p
        ),
      }),
  );
  assertEquals(data.groups.length, 1);
  assertStringIncludes(data.unknown[0].reason, "could not be read");
});

Deno.test("fails when nothing could be read", async () => {
  await assertRejects(
    () =>
      run(
        [{ id: "a", version: "Debian 12.4" }],
        {},
        {},
        () => new Response("", { status: 403 }),
      ),
    Error,
    "Nothing could be checked",
  );
});

Deno.test("retries a busy service, not a refusal", async () => {
  for (const [status, expected] of [[503, 3], [429, 3], [404, 1]]) {
    let calls = 0;
    await withMockedFetch(() => {
      calls++;
      return new Response("", { status });
    }, () => assertRejects(() => fetchCatalog(0), Error, `HTTP ${status}`));
    assertEquals(calls, expected);
  }
  let calls = 0;
  let products = 0;
  await withMockedFetch(() => {
    calls++;
    return calls === 1
      ? new Response("", { status: 500 })
      : Response.json({ result: FULL });
  }, async () => {
    products = (await fetchCatalog(0)).length;
  });
  assertEquals([calls, products], [2, FULL.length]);
});

Deno.test("an unexpected reply is an error, not an empty answer", async () => {
  for (const reply of [{ result: [] }, { products: [] }, []]) {
    await withMockedFetch(
      () => Response.json(reply),
      () => assertRejects(() => fetchCatalog(0), Error, "unexpected reply at"),
    );
  }
});

Deno.test("release matching", () => {
  const product: ProductName = {
    name: "example-server",
    label: "Microsoft Example Server",
    aliases: [],
  };
  const releases = (names: string[]): Release[] =>
    names.map((name, i) => ({
      name,
      label: `Example Server ${name.replace("-", " ")} (LTSC)`,
      endOfSupport: `20${30 + i}-01-01`,
      ended: false,
      endOfActiveSupport: null,
      endOfExtendedSupport: null,
      latest: null,
    }));
  const match = (version: string, names: string[]) => {
    const m = matchRelease(version, product, releases(names));
    return "release" in m ? m.release.name : null;
  };
  const names = ["5-r2", "5", "4-r2-sp1", "4-sp2"];
  assertEquals(match("5", names), "5");
  assertEquals(match("5 R2", names), "5-r2");
  assertEquals(match("5 Datacenter", names), "5");
  assertEquals(match("4 R2", names), "4-r2-sp1");
  assertEquals(match("4", names), null);
  // A shorter form of a listed release beats a bare release of another.
  assertEquals(match("4 R2", ["4", "4-r2-sp1"]), "4-r2-sp1");
  // "5.6" is 5-6 when that is how it is named, not a longer form of 5.
  assertEquals(match("5.6", ["5", "5-6"]), "5-6");
  // A full label wins over the same text without its brackets.
  const labelled = releases(["1", "1-b"]);
  labelled[0].label = "1";
  labelled[1].label = "1 (Type B)";
  const full = matchRelease("1 (Type B)", product, labelled);
  assertEquals("release" in full && full.release.name, "1-b");
  // Whole numbers only.
  assertEquals(match("6.1", ["6.10"]), null);
  assertEquals(match("6.10", ["6.1"]), null);
  assertEquals(match("v3.11.4", ["3.1", "3.11"]), "3.11");
  assertEquals(match("8.3.1.4", ["8", "8.3"]), "8.3");
  assertEquals(match("5.6b1 (build 12)", ["5.6"]), "5.6");
});

Deno.test("product names: longest wins and a digit must follow", () => {
  const split = (s: string) => splitProduct(s, CATALOG)?.product.name;
  assertEquals(split("Example Server 7"), "example-server");
  assertEquals(split("Microsoft Example Server 7"), "example-server");
  assertEquals(split("Example Server Core 7"), "example-server-core");
  assertEquals(split("debian-linux 12.4"), "debian");
  assertEquals(split("Python agent 6.0"), undefined);
  assertEquals(split("Debian"), undefined);
  assertEquals(normalize("14.2 'Example Name' (LTS)"), "14.2");
});

Deno.test("arguments: bad input is refused", () => {
  const args = model.methods.check.arguments;
  const items = [{ id: "a", version: "1" }];
  assertThrows(() => args.parse({ items: [] }));
  assertThrows(() => args.parse({ items, asOf: "2027-02-30" }));
  assertThrows(() => args.parse({ items, label: "No Spaces" }));
  assertThrows(() => args.parse({ items: [{ version: "1" }] }));
});

Deno.test("label keeps inventories apart", async () => {
  const { name } = await run([{ id: "a", version: "Debian 12.4" }], {
    label: "servers",
  });
  assertEquals(name, "support-servers");
});
