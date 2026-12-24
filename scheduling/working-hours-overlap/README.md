# @aspec451/scheduling/working-hours-overlap

Find when people spread across time zones are all at work at the same time.

Each person declares an IANA time zone, a start and end time, and the days they
work, plus any daily breaks such as lunch. The model turns that into real UTC
intervals over a date range and intersects them. Daylight-saving changes, half-hour zones (India, Newfoundland)
and shifts that run past midnight are handled by the arithmetic itself rather
than by special cases.

- **`group_overlap`** — the windows when *everyone* selected is working at once.
  This is a true group intersection: three people who each overlap pairwise can
  still share no time as a group, and this method says so.
- **`pairwise`** — shared working minutes for every pair over the range, lowest
  first, so the hardest-to-reach pairs are at the top.

It is pure computation: no network access, no credentials, no vault.

## Install

```bash
swamp extension pull @aspec451/scheduling/working-hours-overlap
```

## Configure

Create a model, then set its global arguments in the definition file swamp
writes (`models/@aspec451/scheduling/working-hours-overlap/team-hours.yaml`):

```bash
swamp model create @aspec451/scheduling/working-hours-overlap team-hours
```

Anything a person leaves out falls back to the `default*` values
(09:00–17:00, Monday–Friday, no breaks).

```yaml
globalArguments:
  displayTimeZone: America/New_York
  defaultStart: "09:00"
  defaultEnd: "17:00"
  defaultBreaks: [{ start: "12:00", end: "13:00" }]
  people:
    - id: alice
      name: Alice Example
      timeZone: America/New_York
    - id: bob
      name: Bob Example
      timeZone: Europe/London
      start: "08:00"
      end: "16:00"
      breaks: [{ start: "12:30", end: "13:00" }] # instead of defaultBreaks
    - id: chen
      timeZone: Asia/Kolkata
      workdays: [1, 2, 3, 4] # Monday–Thursday
      daysOff: ["2026-01-26"]
    - id: dana
      timeZone: UTC
      start: "22:00" # ends at or before start → runs past midnight
      end: "06:00"
      breaks: [{ start: "02:00", end: "02:30" }]
```

`workdays` uses 0 = Sunday … 6 = Saturday. `daysOff` are dates on the person's
own calendar.

`breaks` are times on the person's own clock, taken out of every day they work,
so a window that runs across someone's lunch is split in two, and `minMinutes`
applies to each piece. A person's
`breaks` replace `defaultBreaks` rather than adding to them; set `breaks: []`
for someone who takes none. In a shift that runs past midnight, a break falls on
whichever side of midnight its time belongs to. A break outside working hours
has no effect. Unknown keys on a person are ignored, so check the spelling of
`breaks` if a break does not show up in the result.

The people list can also come from another model's data with a CEL expression,
for example
`people: ${{ data.latest("roster", "people").attributes.people }}`.

## Run

```bash
# When are all of them free together over the next week?
swamp model method run team-hours group_overlap --json

# Just three people, two weeks from a fixed date, windows of an hour or more
swamp model method run team-hours group_overlap \
  --input 'ids=["alice","bob","chen"]' \
  --input from=2026-01-12 --input days=14 --input minMinutes=60 \
  --input label=core --json   # writes "group-core"

# Which pairs barely overlap?
swamp model method run team-hours pairwise --input days=5 --json
```

| Argument     | Default             | Meaning                                         |
| ------------ | ------------------- | ----------------------------------------------- |
| `ids`        | everyone            | People to include                               |
| `from`       | today (display zone)| First date of the range                         |
| `days`       | 7                   | Length of the range, 1–31                       |
| `label`      | none                | Suffix for the data name, to keep groups apart  |
| `minMinutes` | 30                  | `group_overlap` only: shortest window kept      |
| `maxPairs`   | 500                 | `pairwise` only: most pairs kept                |

## Output

`group_overlap` writes a `groupOverlap` resource named `group` (or
`group-<label>`):

```json
{
  "from": "2026-01-12",
  "days": 1,
  "displayTimeZone": "America/New_York",
  "people": [
    { "id": "alice", "name": "Alice Example", "timeZone": "America/New_York" },
    { "id": "bob", "name": "Bob Example", "timeZone": "Europe/London" }
  ],
  "skipped": [{ "id": "erin", "reason": "No timeZone set" }],
  "complete": false,
  "windows": [
    {
      "date": "2026-01-12",
      "start": "2026-01-12T14:00:00.000Z",
      "end": "2026-01-12T16:00:00.000Z",
      "minutes": 120,
      "displayStart": "09:00",
      "displayEnd": "11:00",
      "local": [
        { "id": "alice", "start": "2026-01-12 09:00", "end": "2026-01-12 11:00" },
        { "id": "bob", "start": "2026-01-12 14:00", "end": "2026-01-12 16:00" }
      ]
    }
  ],
  "totalMinutes": 120,
  "daysWithOverlap": 1
}
```

A person with no `timeZone`, an unrecognised one, or an id that is not in the
list is reported under `skipped` and `complete` is `false`. The overlap is still
computed for everyone else, so one bad entry does not hide the result, but a
`complete: false` result should not be read as "no one is missing".

Windows are split at midnight in the display zone, so each window belongs to
exactly one `date`; `displayEnd` of `24:00` means it runs to midnight.

`pairwise` writes a `pairwiseOverlap` resource named `pairwise` (or
`pairwise-<label>`) with `pairs` sorted by
`minutes` ascending, plus `totalPairs` and `truncated`.

Read the latest result from a workflow or another model with CEL:

```yaml
${{ data.latest("team-hours", "group").attributes.windows }}
```

## Notes

- Time-zone rules come from the Deno runtime's ICU data, so they are as current
  as the swamp binary running the model.
- A start time that a spring-forward jump skips (02:30 on the night clocks go
  forward) is read with the new offset, i.e. as 03:30.
- The range is at most 31 days; ask again with a later `from` for more.

## License

Apache-2.0 — see [LICENSE.md](LICENSE.md).
