/**
 * Which product and release a version string means. Pure: no I/O.
 *
 * A wrong match would report something unsupported as supported, so anything
 * short of one clear answer is returned as a problem instead of a guess.
 *
 * @module
 */
// SPDX-License-Identifier: Apache-2.0

/** One release of a product, from endoflife.date or the configuration. */
export interface Release {
  name: string;
  label: string;
  /** YYYY-MM-DD, or null when no date is published. */
  endOfSupport: string | null;
  /** The publisher's own statement, for use when there is no date. */
  ended: boolean | null;
  endOfActiveSupport: string | null;
  /** End of paid or opt-in extended support. */
  endOfExtendedSupport: string | null;
  latest: string | null;
}

/** A product's names, without its releases. */
export interface ProductName {
  name: string;
  label: string;
  aliases: string[];
}

/** Lowercase, brackets and quotes dropped, words joined with "-". */
export function normalize(text: string): string {
  return text.toLowerCase()
    .replace(/\([^)]*\)|'[^']*'|"[^"]*"/g, " ")
    .replace(/[\s_-]+/g, "-")
    .replace(/^-+|-+$/g, "");
}

function namesOf(p: ProductName): string[] {
  const names = [p.name, p.label, ...p.aliases].map(normalize);
  // Inventories rarely write the vendor: "Example Server 2022".
  const short = normalize(p.label).replace(/^microsoft-/, "");
  return [...new Set([...names, short])].filter((n) => n !== "");
}

/** The product with this name, label or alias. Earlier products win. */
export function findProduct(
  text: string,
  products: ProductName[],
): ProductName | null {
  const wanted = normalize(text);
  return products.find((p) => normalize(p.name) === wanted) ??
    products.find((p) => namesOf(p).includes(wanted)) ?? null;
}

/**
 * Splits "Debian 12.4" into a product and a version. The longest product name
 * wins, and a digit must follow it, so "Python agent 6.0" is not Python 6.0.
 */
export function splitProduct(
  text: string,
  products: ProductName[],
): { product: ProductName; version: string } | null {
  const whole = normalize(text);
  let best: { product: ProductName; version: string; length: number } | null =
    null;
  for (const product of products) {
    for (const name of namesOf(product)) {
      if (name.length <= (best?.length ?? 0) || !whole.startsWith(`${name}-`)) {
        continue;
      }
      const version = whole.slice(name.length + 1);
      if (/^v?\d/.test(version)) {
        best = { product, version, length: name.length };
      }
    }
  }
  return best && { product: best.product, version: best.version };
}

/** True when `longer` continues `shorter` at the end of a whole number. */
function continues(longer: string, shorter: string): boolean {
  return longer.startsWith(shorter) &&
    !(/\d$/.test(shorter) && /^\d/.test(longer.slice(shorter.length)));
}

/** The names a release can be written as, without its product's name. */
function keysOf(release: Release, product: ProductName): string[] {
  const label = normalize(release.label);
  const prefix = namesOf(product).find((n) => label.startsWith(`${n}-`));
  const bare = prefix ? label.slice(prefix.length + 1) : label;
  return [...new Set([normalize(release.name), bare])].filter((k) => k !== "");
}

/**
 * The release a version belongs to: an exact name, else the one release it is
 * a shorter form of ("4 R2" for "4 R2 SP1"), else the longest release
 * name it starts with ("12.4.3" is 12.4).
 */
export function matchRelease(
  version: string,
  product: ProductName,
  releases: Release[],
): { release: Release } | { problem: string } {
  const wanted = normalize(version).replace(/^v(?=\d)/, "");
  if (!wanted) return { problem: "no version given" };
  const keyed = releases.map((release) => ({
    release,
    keys: keysOf(release, product),
  }));

  // The full label can say more than its key, e.g. "3.1 (Extended)".
  const plain = version.trim().toLowerCase();
  let found = keyed.filter((k) => k.release.label.toLowerCase() === plain);
  if (!found.length) {
    found = keyed.filter((k) => normalize(k.release.name) === wanted);
  }
  if (!found.length) found = keyed.filter((k) => k.keys.includes(wanted));
  if (!found.length) {
    // Some releases are named "5-6" for version 5.6.
    const dashed = wanted.replaceAll(".", "-");
    found = keyed.filter((k) =>
      k.keys.some((key) => key.replaceAll(".", "-") === dashed)
    );
  }
  if (!found.length) {
    found = keyed.filter((k) =>
      k.keys.some((key) =>
        key.startsWith(wanted) && /^[-.]/.test(key.slice(wanted.length))
      )
    );
  }
  if (!found.length) {
    let longest = 0;
    for (const k of keyed) {
      for (const key of k.keys) {
        if (!continues(wanted, key) || key.length < longest) continue;
        if (key.length > longest) found = [];
        longest = key.length;
        if (!found.includes(k)) found.push(k);
      }
    }
  }
  if (!found.length) return { problem: `no ${product.label} release matches` };
  const dates = new Set(
    found.map(({ release: r }) =>
      `${r.endOfSupport}|${r.ended}|${r.endOfExtendedSupport}`
    ),
  );
  if (dates.size > 1) {
    const names = found.map((k) => k.release.name);
    const more = names.length > 6 ? ` and ${names.length - 6} more` : "";
    return {
      problem: `matches several releases: ${
        names.slice(0, 6).join(", ")
      }${more}`,
    };
  }
  return { release: found[0].release };
}
