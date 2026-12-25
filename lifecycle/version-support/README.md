# @aspec451/lifecycle/version-support

Turn an inventory into an upgrade list.

You probably already have a list of servers and versions. This model matches
each version to the date its support ends, and ranks what to upgrade first:

1. **Out of support**, oldest first.
2. **Ending soon**, within 180 days unless you choose otherwise.
3. **Supported**.
4. **Unknown**, with the reason. These are never counted as supported.

Dates come from [endoflife.date](https://endoflife.date) for about 490 products.
For anything it does not cover, you supply the vendor's dates.

It is **read-only** and needs no credentials. It downloads endoflife.date's
whole list in one request, so nothing about what you run leaves your machine:
not host names, versions, owners or even product names.

## Quick start

```bash
swamp extension pull @aspec451/lifecycle/version-support
swamp model create @aspec451/lifecycle/version-support support
swamp model method run support check --input '{
  "items": [
    { "id": "web1", "version": "Debian 12.4", "owner": "Web team" },
    { "id": "app1", "version": "Python 3.11.4" },
    { "id": "db1", "product": "postgresql", "version": "14.2" }
  ] }'
swamp report get @aspec451/lifecycle/version-support-report --model support --markdown
```

Each item has:

| Field      | Meaning                                                      |
| ---------- | ------------------------------------------------------------ |
| `id`       | Host, device or service name                                 |
| `version`  | `12.4`, or `Debian 12.4` to name the product too             |
| `product`  | endoflife.date's name or label. Needed if `version` lacks it |
| `owner`    | Optional. The report groups upgrades by it                   |
| `extended` | Optional. `true` if you have extended support                |

## Use your own inventory

In a workflow, build `items` from data another model has stored:

```yaml
- name: check-support
  task:
    type: model_method
    modelIdOrName: support
    methodName: check
    inputs:
      label: servers
      items: >-
        ${{ data.latest("inventory", "servers").attributes.rows.map(r,
        {"id": r.name, "product": r.product, "version": r.version}) }}
```

`label` keeps results apart when you check more than one inventory.

## Products endoflife.date does not cover

Add them with `swamp model edit support`:

```yaml
globalArguments:
  warnDays: 365
  products:
    - name: ExampleOS
      aliases: [Example Operating System]
      source: https://vendor.example.com/lifecycle
      releases:
        - { name: "3.1", endOfSupport: "2025-06-30" }
        - { name: "4.0", endOfSupport: "2030-01-31" }
```

`3.1` also covers `3.1b2`. A product named like a public one replaces it. Your
dates do not update themselves, so record the `source` and check it now and
then.

## Plan ahead

What will be out of support at the start of 2028?

```bash
swamp model method run support check --input-file items.yaml --input asOf=2028-01-01
```

## How to read the result

- The end date is treated as the last supported day.
- Extended support is shown but only counted for items marked `extended`.
- `unknown` reasons: the product is not recognized, no release matches, several
  releases with different dates match, no date is published, or the list could
  not be read.
- If one product's entry cannot be read, the rest are still judged. If the list
  cannot be downloaded and nothing else can be judged, the run fails.

## Limits

- It judges releases, not patches. A supported release can still be missing
  security updates; `latest` shows the newest version for comparison.
- Distributions often support a package longer than its own project does. Check
  the operating system, not every package on it.
- endoflife.date is run by volunteers. Confirm a date with the vendor before you
  spend money on it.

## License

Apache-2.0. Release dates are from endoflife.date, under its own license.
