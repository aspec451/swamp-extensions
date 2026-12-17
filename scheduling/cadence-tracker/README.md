# @aspec451/scheduling/cadence-tracker

Keep regular touchpoints from slipping.

Declare subjects, give each a cadence in days, and log each touchpoint as it
happens. Subjects can be people for one-on-ones, customers for check-ins,
services for quarterly reviews, or anything else you want to look at every so
often. `status` then answers "who have I not seen in too long?":

- **`log`** — record one or many touchpoints in a single run.
- **`remove`** — undo a mistaken entry.
- **`status`** — every subject's last touchpoint and next due date. Subjects
  never seen come first, then overdue (most overdue first), then due soon, then
  on track.

The log is the model's own swamp data (a `history` resource), so it is
versioned, needs no database or spreadsheet, and any workflow can read it with
CEL. There is no network access, no credentials and no vault.

## Install

```bash
swamp extension pull @aspec451/scheduling/cadence-tracker
```

## Configure

Create a model, then set its global arguments in the definition file swamp
writes (`models/@aspec451/scheduling/cadence-tracker/one-on-ones.yaml`):

```bash
swamp model create @aspec451/scheduling/cadence-tracker one-on-ones
```

```yaml
globalArguments:
  timeZone: Europe/Berlin # decides what "today" means
  defaultCadenceDays: 30
  dueSoonDays: 7
  subjects:
    - id: ana
      name: Ana Example
      group: platform
    - id: ben
      name: Ben Example
      group: platform
      cadenceDays: 14 # new to the team: every two weeks
    - id: cy
      group: support
    - id: dee
      active: false # keeps history, leaves status
```

The subject list can also come from another model's data with a CEL
expression, for example
`subjects: ${{ data.latest("roster", "people").attributes.people }}`.

## Run

```bash
# Log a touchpoint today
swamp model method run one-on-ones log \
  --input 'entries=[{"subjectId":"ana","note":"career goals"}]' --json

# Back-fill several at once (one run, one new history version)
swamp model method run one-on-ones log --input 'entries=[
  {"subjectId":"ben","date":"2026-01-08"},
  {"subjectId":"cy","date":"2026-01-12","note":"handover"}
]' --json

# Oops: wrong date
swamp model method run one-on-ones remove \
  --input subjectId=cy --input date=2026-01-12 --json

# Who is overdue or never seen in the platform group?
swamp model method run one-on-ones status \
  --input group=platform --input 'states=["never","overdue"]' --json
```

`log` rejects an unknown subject id or a date after today, so a typo cannot
create a phantom subject. Logging the same subject and date twice is skipped
with a warning, which makes re-running a back-fill safe.

## Output

`status` writes a `status` resource named `status` (or `status-<label>`):

```json
{
  "asOf": "2026-01-27",
  "subjects": [
    { "id": "cy", "name": null, "group": "support", "cadenceDays": 30,
      "lastDate": null, "lastNote": null, "nextDue": null,
      "daysSince": null, "daysOverdue": null, "count": 0, "state": "never" },
    { "id": "ben", "name": "Ben Example", "group": "platform", "cadenceDays": 14,
      "lastDate": "2026-01-08", "lastNote": null, "nextDue": "2026-01-22",
      "daysSince": 19, "daysOverdue": 5, "count": 1, "state": "overdue" },
    { "id": "ana", "name": "Ana Example", "group": "platform", "cadenceDays": 30,
      "lastDate": "2026-01-02", "lastNote": "career goals", "nextDue": "2026-02-01",
      "daysSince": 25, "daysOverdue": -5, "count": 2, "state": "due-soon" }
  ],
  "counts": { "never": 1, "overdue": 1, "dueSoon": 1, "ok": 0 },
  "orphanedSubjectIds": []
}
```

`daysOverdue` is negative while there is time left. `orphanedSubjectIds` lists
ids that have log entries but are no longer in `subjects`; their history is
kept, so adding them back restores it.

The raw log is the `history` resource, named `history` (`entries`, oldest
first). Each `log`
or `remove` writes a new version, and the last 50 are kept, so a bad edit can
be rolled back by hand.

Use the result in a workflow, for example to send a weekly reminder:

```yaml
${{ data.latest("one-on-ones", "status").attributes.subjects.filter(s, s.state == "overdue").map(s, s.id) }}
```

## Notes

- Notes are stored as plain swamp data. Keep them short and leave anything
  sensitive out: this is a reminder log, not a record system.
- Runs against one model are serialised by swamp's per-model lock, so two
  `log` runs cannot overwrite each other's entries.

## License

Apache-2.0 — see [LICENSE.md](LICENSE.md).
