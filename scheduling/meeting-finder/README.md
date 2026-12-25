# @aspec451/scheduling/meeting-finder

Find a meeting time everyone can really attend, and a room for it.

Free/busy alone gets this wrong: an empty calendar shows 19:00 and lunch as
free. This model checks, in order:

1. **Working hours** on each person's own clock, with breaks and days off.
2. **Outlook free/busy** for each person, through Microsoft Graph.
3. **Rooms** that are free at that time.

When nothing works, it lists the times that lose the fewest people and why.

It is **read-only**. It never books, invites or notifies anyone.

## Methods

- **`find_times`** searches up to 31 days and returns the best times first,
  none overlapping another.
- **`check_time`** tests one time, or every date of a series. A series keeps
  its display-zone time when clocks change, so a slot that lands on someone's
  lunch in March shows up now.
- **`bootstrap`** signs you in once with a device code.

## Setup

You need an Entra app registration with **Allow public client flows** on and
the delegated permissions `Calendars.ReadBasic`, `User.Read` and
`offline_access`. There is no client secret. Calls run as you, and see only what
each calendar's owner already shows you.

You also need a swamp vault, because swamp refuses to keep a sign-in token as
plain text. A placeholder is enough to start.

```bash
swamp extension pull @aspec451/scheduling/meeting-finder
swamp vault put my-vault meetings-token   # type any word when asked
swamp model create @aspec451/scheduling/meeting-finder meetings \
  --global-arg tenantId=aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee \
  --global-arg clientId=11111111-2222-3333-4444-555555555555 \
  --global-arg 'refreshToken=${{ vault.get("my-vault", "meetings-token") }}'
swamp model edit meetings   # add the people and rooms below
swamp model method run meetings bootstrap
```

`bootstrap` shows a web address and a code. Once you sign in, later runs use that
sign-in and renew it themselves. Run it again to switch accounts, after changing
`scopes`, or if the model goes unused for 90 days.

```yaml
globalArguments:
  # tenantId, clientId and refreshToken as created above
  displayTimeZone: America/New_York
  people:
    - id: alice
      address: alice@example.com
      timeZone: America/New_York
    - id: bob
      address: bob@example.com
      timeZone: Europe/London
      hours:
        - { days: [1, 2, 3, 4], start: "08:00", end: "17:00" }
        - { days: [5], start: "08:00", end: "12:00" }
      breaks:
        - { start: "12:30", end: "13:00" }
  rooms:
    - id: small
      address: room-small@example.com
      capacity: 4
```

## Use

```bash
# A 50-minute meeting in the next two weeks, with a room
swamp model method run meetings find_times --input '{
  "required": ["alice"], "optional": ["bob"],
  "minutes": 50, "days": 14, "needRoom": true }'

# Does every other Tuesday at 09:00 work until June?
swamp model method run meetings check_time --input '{
  "required": ["alice", "bob"], "at": "2027-01-12 09:00",
  "everyWeeks": 2, "until": "2027-06-30" }'
```

When moving a meeting, say when it is now and who and which room are already in
it. Otherwise they look busy because of the meeting itself:

```json
"moving": { "from": "2027-01-12 09:00", "people": ["alice"], "roomId": "small" }
```

Leave out anyone newly invited, so their own bookings at that time still count.

## How to read the result

- `works` covers required people, and a room when `needRoom` is set.
  `unavailable` also lists optional people.
- `calendar: unknown` means the calendar could not be read. It never counts as
  free. `unreadable` gives the reason.
- `tentative` rules a person out unless `allowTentative` is set. It always rules
  a room out.
- `assumedMoved` names people and rooms booked at that time by what looks like the
  meeting being moved. Free/busy does not name meetings, so confirm those.
- `assumedHours` and `assumedBreaks` name people judged on the defaults:
  Monday–Friday 09:00–17:00, with a break 12:00–13:00. Confirm those.

## Limits

- A free room can still decline an invitation, for example when it is booked too
  far ahead. Check its reply after booking.
- Free/busy is a snapshot. Check the exact time again just before you book.
- Results hold people's availability, so they expire after one day. Event
  subjects and locations are dropped and never stored.
- A series check covers up to 53 dates. Work or school accounts only.

## License

Apache-2.0. The Graph sign-in and request helpers are adapted from
@webframp/microsoft/teams by Sean Escriva; see the file headers.
