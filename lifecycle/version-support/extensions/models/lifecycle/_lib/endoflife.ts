/**
 * Reads products and release dates from the public endoflife.date API.
 * It always downloads the whole list in one request, so the request is the same
 * for everyone and does not show which products you run.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0
// deno-lint-ignore-file no-import-prefix
import { z } from "npm:zod@4";
import type { ProductName, Release } from "./match.ts";

const API = "https://endoflife.date/api/v1";
const TIMEOUT_MS = 20_000;
const ATTEMPTS = 3;

const CatalogSchema = z.object({
  result: z.array(z.object({
    name: z.string(),
    label: z.string(),
    aliases: z.array(z.string()).default([]),
    releases: z.unknown(),
  })).min(1),
});

const day = z.string().regex(/^\d{4}-\d{2}-\d{2}/).transform((s) =>
  s.slice(0, 10)
).nullish();

const ReleasesSchema = z.array(z.object({
  name: z.string(),
  label: z.string(),
  isEol: z.boolean().nullish(),
  eolFrom: day,
  eoasFrom: day,
  eoesFrom: day,
  latest: z.object({ name: z.string().nullish() }).nullish(),
}));

/** A product and its releases; null when its entry could not be understood. */
export interface CatalogProduct {
  product: ProductName;
  releases: Release[] | null;
}

async function getJson(path: string, retryDelayMs: number): Promise<unknown> {
  for (let attempt = 1;; attempt++) {
    let problem: string;
    let retry = true;
    try {
      const response = await fetch(`${API}${path}`, {
        headers: {
          Accept: "application/json",
          "User-Agent": "swamp-version-support",
        },
        signal: AbortSignal.timeout(TIMEOUT_MS),
      });
      if (response.ok) return await response.json();
      await response.body?.cancel();
      problem = `HTTP ${response.status}`;
      retry = response.status === 429 || response.status >= 500;
    } catch (e) {
      problem = e instanceof Error ? e.message : String(e);
    }
    if (!retry || attempt >= ATTEMPTS) {
      throw new Error(`endoflife.date${path}: ${problem}`);
    }
    await new Promise((done) => setTimeout(done, retryDelayMs * attempt));
  }
}

/** Every product endoflife.date knows, with its releases. */
export async function fetchCatalog(
  retryDelayMs = 1000,
): Promise<CatalogProduct[]> {
  const path = "/products/full";
  const reply = CatalogSchema.safeParse(await getJson(path, retryDelayMs));
  if (!reply.success) {
    const issue = reply.error.issues[0];
    throw new Error(
      `endoflife.date${path}: unexpected reply at ` +
        `${issue.path.join(".") || "the top"}: ${issue.message}`,
    );
  }
  return reply.data.result.map(({ name, label, aliases, releases }) => {
    // One odd entry must not cost the other products their answer.
    const parsed = ReleasesSchema.safeParse(releases);
    return {
      product: { name, label, aliases },
      releases: !parsed.success ? null : parsed.data.map((r) => ({
        name: r.name,
        label: r.label,
        endOfSupport: r.eolFrom ?? null,
        ended: r.isEol ?? null,
        endOfActiveSupport: r.eoasFrom ?? null,
        endOfExtendedSupport: r.eoesFrom ?? null,
        latest: r.latest?.name ?? null,
      })),
    };
  });
}
