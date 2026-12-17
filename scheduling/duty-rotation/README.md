# @aspec451/scheduling/duty-rotation

Work out who is on duty, chairs the meeting, or hosts on a given date.

Members take turns in order on a repeating schedule. The model answers three
questions:

- **`schedule`** — the next N occurrences and who holds each role.
- **`on_duty`** — the latest occurrence on or before a date, and the next one.
- **`next_turns`** — one member's upcoming turns, in any role.

Every answer is recomputed from the configuration, so nothing is stored between
runs and changing an absence or override only affects the occurrences it
touches. It is pure computation: no network access, no credentials, no vault.

## Install

```bash
swamp extension pull @aspec451/scheduling/duty-rotation
```

## Configure

Create a model, then set its global arguments in the definition file swamp
writes (`models/@aspec451/scheduling/duty-rotation/meeting-chairs.yaml`):

```bash
swamp model create @aspec451/scheduling/duty-rotation meeting-chairs
```

A monthly meeting held on the third Thursday, with a chair and an assistant:

```yaml
globalArguments:
  timeZone: America/Chicago # decides what "today" means
  members:
    - id: ana
      name: Ana Example
    - id: ben
      name: Ben Example
    - id: cy
    - id: dee
  roles: [chair, assistant]
  startDate: "2026-01-01"
  unit: month
  weekday: 4 # Thursday (0 = Sunday … 6 = Saturday)
  nth: 3 # third; -1 means the last
  skipDates: ["2026-12-17"] # not held, uses no turn
  away:
    - { memberId: ben, from: "2026-03-01", to: "2026-03-31" }
  overrides:
    - { date: "2026-05-21", role: chair, memberId: dee }
```

Other schedules:

```yaml
# Weekly on-call, starting Monday 2026-01-05 (weekly occurrences keep
# startDate's weekday)
startDate: "2026-01-05"
unit: week
every: 1

# Fortnightly
unit: week
every: 2

# Same day every month (31st clamps to the month's last day)
unit: month
startDate: "2026-01-31"

# Every day, e.g. a daily stand-up host
unit: day
```

### How turns are assigned

Members are in rotation order. At occurrence number `i` (counting only held
occurrences, from 0), role number `r` goes to member
`(startIndex + i × advance + r) mod members`.

- With two roles and `advance: 1` (the default), each assistant chairs the
  next occurrence: `ana+ben`, `ben+cy`, `cy+dee`, `dee+ana`.
- With `advance: 2` the pairs are disjoint: `ana+ben`, `cy+dee`, `ana+ben`.
- `startIndex` picks who goes first, which lets you keep the rotation's phase
  when you start a new model for an existing rota.

**Cover:** when the member due is away, or already holds an earlier role that
day, the next member in order covers, and `coveredFor` names whose turn it was.
The rotation does **not** shift, so the absent member's own next turn falls
where it always would. A role no one can take comes back with
`memberId: null` and is counted in `unfilled`.

**Overrides** are applied last and win outright, so they can reassign anyone,
including someone who is away. An override date that is not an occurrence is
an error, so a mistyped date can't be silently ignored.

Adding or removing a member changes everyone's later turns, because the
positions shift. Add new members at the end, and adjust `startIndex` if you
need a particular person to go next.

## Run

```bash
# The next six meetings
swamp model method run meeting-chairs schedule --input count=6 --json

# Who is chairing this month, and who is next?
swamp model method run meeting-chairs on_duty --json

# When is Cy up next?
swamp model method run meeting-chairs next_turns \
  --input memberId=cy --input count=2 --json
```

## Output

`on_duty` writes an `onDuty` resource named `on-duty`:

```json
{
  "date": "2026-02-02",
  "current": {
    "date": "2026-01-15",
    "index": 0,
    "assignments": [
      { "role": "chair", "memberId": "ana", "name": "Ana Example", "coveredFor": null, "override": false },
      { "role": "assistant", "memberId": "ben", "name": "Ben Example", "coveredFor": null, "override": false }
    ]
  },
  "next": {
    "date": "2026-02-19",
    "index": 1,
    "assignments": [
      { "role": "chair", "memberId": "ben", "name": "Ben Example", "coveredFor": null, "override": false },
      { "role": "assistant", "memberId": "cy", "name": null, "coveredFor": null, "override": false }
    ]
  },
  "isOccurrence": false
}
```

`schedule` writes a `schedule` resource named `schedule` (`occurrences`,
`unfilled`, `truncated`) and `next_turns` writes a `nextTurns` resource named
`turns-<memberId>` (`turns`, `searched`, `truncated`). Pass `label` to any
method to keep a separate copy, e.g. `label=q1` writes `schedule-q1`. `truncated` is true when fewer results were found
than asked for, either because the schedule ran out or because `next_turns` hit
`searchLimit`.

Use the result in a workflow, for example to address a reminder:

```yaml
${{ data.latest("meeting-chairs", "on-duty").attributes.next.assignments[0].memberId }}
```

## License

Apache-2.0 — see [LICENSE.md](LICENSE.md).
