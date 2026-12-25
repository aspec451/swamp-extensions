// Judging and ranking meeting slots.
// SPDX-License-Identifier: Apache-2.0

import { formatWall, MINUTE_MS, offsetMs } from "./dates.ts";
import {
  type Calendar,
  type CalendarStatus,
  statusDuring,
} from "./freebusy.ts";
import {
  type HoursVerdict,
  type Interval,
  judgeHours,
  overlaps,
  type Person,
  type Timetable,
} from "./hours.ts";

/** A bookable room. */
export interface Room {
  /** Identifier the caller selects by. */
  id: string;
  /** Display name, or null. */
  name: string | null;
  /** SMTP address of the room mailbox. */
  address: string;
  /** Seats, or null when not known. */
  capacity: number | null;
}

/** Someone invited, and whether the meeting needs them. */
export interface Attendee {
  /** Who. */
  person: Person;
  /** Their hours over the range being judged. */
  timetable: Timetable;
  /** False for optional attendees. */
  required: boolean;
}

/** How a slot looks for one attendee. */
export interface AttendeeVerdict {
  id: string;
  required: boolean;
  available: boolean;
  hours: HoursVerdict;
  calendar: CalendarStatus;
}

/** A slot with everything known about it. */
export interface Slot extends Interval {
  works: boolean;
  attendees: AttendeeVerdict[];
  unavailable: string[];
  freeRooms: Room[];
  unknownRooms: string[];
  assumedMoved: string[];
}

/** Everything a slot is judged against. */
export interface Setting {
  attendees: Attendee[];
  rooms: Room[];
  needRoom: boolean;
  calendars: Map<string, Calendar>;
  allowTentative: boolean;
  /** Times ignored as the meeting being moved, by person or room id. */
  moved: { id: string; times: Interval[] }[];
}

/** Judge one slot for every attendee and room. */
export function judgeSlot(span: Interval, s: Setting): Slot {
  const calendar = (address: string) =>
    statusDuring(s.calendars.get(address.toLowerCase()), span);
  const attendees = s.attendees.map(({ person, timetable, required }) => {
    const hours = judgeHours(timetable, span);
    const status = calendar(person.address);
    return {
      id: person.id,
      required,
      available: hours === "ok" &&
        (status === "free" || (status === "tentative" && s.allowTentative)),
      hours,
      calendar: status,
    };
  });
  const freeRooms: Room[] = [];
  const unknownRooms: string[] = [];
  for (const room of s.rooms) {
    const status = calendar(room.address);
    if (status === "free") freeRooms.push(room);
    else if (status === "unknown") unknownRooms.push(room.id);
  }
  // Smallest known room first; rooms of unknown size last.
  freeRooms.sort((a, b) =>
    (a.capacity ?? Infinity) === (b.capacity ?? Infinity)
      ? a.id.localeCompare(b.id)
      : (a.capacity ?? Infinity) - (b.capacity ?? Infinity)
  );
  return {
    start: span.start,
    end: span.end,
    works: attendees.every((a) => a.available || !a.required) &&
      (!s.needRoom || freeRooms.length > 0),
    attendees,
    unavailable: attendees.filter((a) => !a.available).map((a) => a.id),
    freeRooms,
    unknownRooms,
    assumedMoved: s.moved.filter((m) => m.times.some((t) => overlaps(t, span)))
      .map((m) => m.id),
  };
}

/** A slot as it is stored, with its times written out for every clock. */
export function describeSlot(
  slot: Slot,
  attendees: Attendee[],
  displayTimeZone: string,
) {
  return {
    ...slot,
    start: new Date(slot.start).toISOString(),
    end: new Date(slot.end).toISOString(),
    displayStart: formatWall(slot.start, displayTimeZone),
    displayEnd: formatWall(slot.end, displayTimeZone),
    attendees: slot.attendees.map((a, n) => ({
      ...a,
      localStart: formatWall(slot.start, attendees[n].person.timeZone),
      localEnd: formatWall(slot.end, attendees[n].person.timeZone),
    })),
  };
}

/**
 * Every slot of `minutes` in the range whose start is a multiple of `step`
 * minutes on the display clock.
 */
export function candidates(
  range: Interval,
  minutes: number,
  step: number,
  timeZone: string,
): Interval[] {
  const out: Interval[] = [];
  const length = minutes * MINUTE_MS;
  // Every current zone offset is a multiple of 15 minutes, so stepping in
  // 5-minute units and testing the wall clock never misses a start.
  const unit = 5 * MINUTE_MS;
  for (
    let t = Math.ceil(range.start / unit) * unit;
    t + length <= range.end;
    t += unit
  ) {
    const wall = t + offsetMs(t, timeZone);
    if (wall % (step * MINUTE_MS) === 0) {
      out.push({ start: t, end: t + length });
    }
  }
  return out;
}

/** What a slot costs, most important first; lower is better. */
function cost(slot: Slot, needRoom: boolean): number[] {
  const lost = slot.attendees.filter((a) => !a.available);
  return [
    lost.filter((a) => a.required).length +
    (needRoom && slot.freeRooms.length === 0 ? 1 : 0),
    lost.length,
    lost.filter((a) => a.hours !== "ok").length,
    slot.attendees.filter((a) => a.calendar === "tentative").length,
    slot.start,
  ];
}

/**
 * Best slots first, never two that overlap, so the list offers different
 * times instead of one time shifted by a few minutes.
 */
export function pickBest(
  slots: Slot[],
  needRoom: boolean,
  limit: number,
): { picked: Slot[]; truncated: boolean } {
  const ranked = slots.map((slot) => ({ slot, cost: cost(slot, needRoom) }))
    .sort((a, b) => {
      const n = a.cost.findIndex((c, i) => c !== b.cost[i]);
      return n < 0 ? 0 : a.cost[n] - b.cost[n];
    });
  const picked: Slot[] = [];
  for (const { slot } of ranked) {
    if (picked.some((p) => overlaps(p, slot))) continue;
    if (picked.length === limit) return { picked, truncated: true };
    picked.push(slot);
  }
  return { picked, truncated: false };
}
