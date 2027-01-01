/**
 * Writes iCalendar data for create_event and update_event. An existing event is edited in place
 * with ical.js, so every property these tools do not know about is kept.
 */
import { createHash } from 'node:crypto';
import ICAL from 'ical.js';
import { MailError } from '../errors.js';
import { addDays, type CalendarDate } from '../format.js';
import { attendeesOf, organizerOf } from './ical.js';

type Component = InstanceType<typeof ICAL.Component>;
type Time = InstanceType<typeof ICAL.Time>;

/** All-day: first and last day, inclusive. Timed: instants. */
export type When = { allDay: true; first: CalendarDate; last: CalendarDate } | { allDay: false; startMs: number; endMs: number };

/** undefined = leave as it is; an empty string or list clears the field. */
export interface EventFields {
  title?: string | undefined;
  when?: When | undefined;
  location?: string | undefined;
  notes?: string | undefined;
  /** Minutes before the start; negative = after it (e.g. 9:00 on the day of an all-day event is -540). */
  alerts?: number[] | undefined;
  guests?: string[] | undefined;
}

/** Plain text with normal line breaks and no control characters (ical.js escapes the rest). */
export function cleanText(s: string): string {
  return s
    .replace(/\r\n?|[\u0085\u2028\u2029]/g, '\n')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b-\u001f\u007f]/g, '')
    .trim();
}

export const normalizeTitle = (t: string): string => t.normalize('NFKC').replace(/\s+/g, ' ').trim().toLowerCase();

function utc(ms: number): Time {
  return ICAL.Time.fromJSDate(new Date(ms), true);
}
function dateOnly(d: CalendarDate): Time {
  return new ICAL.Time({ year: d.year, month: d.month, day: d.day, isDate: true }, undefined as never);
}

function setWhen(ev: Component, when: When): void {
  for (const name of ['dtstart', 'dtend', 'duration']) ev.removeAllProperties(name);
  const [start, end] = when.allDay ? [dateOnly(when.first), dateOnly(addDays(when.last, 1))] : [utc(when.startMs), utc(when.endMs)];
  ev.addPropertyWithValue('dtstart', start);
  ev.addPropertyWithValue('dtend', end);
}

function setText(ev: Component, name: string, value: string): void {
  ev.removeAllProperties(name);
  const text = cleanText(value);
  if (text) ev.addPropertyWithValue(name, text);
}

function setAlerts(ev: Component, minutes: number[], title: string): void {
  ev.removeAllSubcomponents('valarm');
  for (const m of new Set(minutes)) {
    const alarm = new ICAL.Component('valarm');
    alarm.addPropertyWithValue('action', 'DISPLAY');
    alarm.addPropertyWithValue('description', title || 'Reminder');
    alarm.addPropertyWithValue('trigger', ICAL.Duration.fromSeconds(-m * 60));
    ev.addSubcomponent(alarm);
  }
}

/** Make the guest list exactly `guests`; people already invited keep their entry and their reply. */
function setGuests(ev: Component, guests: string[], owner: string): void {
  if (guests.length === 0) {
    ev.removeAllProperties('attendee');
    ev.removeAllProperties('organizer');
    return;
  }
  const wanted = new Map(guests.map((g) => [g.toLowerCase(), g]));
  wanted.delete(owner.toLowerCase());
  const people = attendeesOf(ev);
  ev.getAllProperties('attendee').forEach((p, i) => {
    const address = (people[i]?.email ?? '').toLowerCase();
    if (address !== owner.toLowerCase() && !wanted.delete(address)) ev.removeProperty(p);
  });
  if (!organizerOf(ev)) ev.addPropertyWithValue('organizer', `mailto:${owner}`);
  const add = (address: string, params: Record<string, string>): void => {
    const p = new ICAL.Property('attendee');
    for (const [k, v] of Object.entries(params)) p.setParameter(k, v);
    p.setValue(`mailto:${address}`);
    ev.addProperty(p);
  };
  if (!attendeesOf(ev).some((a) => (a.email ?? '').toLowerCase() === owner.toLowerCase())) add(owner, { cutype: 'INDIVIDUAL', role: 'CHAIR', partstat: 'ACCEPTED' });
  for (const g of wanted.values()) add(g, { cutype: 'INDIVIDUAL', role: 'REQ-PARTICIPANT', partstat: 'NEEDS-ACTION', rsvp: 'TRUE' });
}

export function applyFields(ev: Component, f: EventFields, owner: string): void {
  if (f.title !== undefined) setText(ev, 'summary', f.title.replace(/\s+/g, ' '));
  if (f.when) setWhen(ev, f.when);
  if (f.location !== undefined) setText(ev, 'location', f.location.replace(/\s+/g, ' '));
  if (f.notes !== undefined) setText(ev, 'description', f.notes);
  if (f.alerts) setAlerts(ev, f.alerts, String(ev.getFirstPropertyValue('summary') ?? ''));
  if (f.guests) setGuests(ev, f.guests, owner);
}

/** The same calendar, title and start always give the same UID, so creating twice cannot duplicate. */
export function eventUid(calendarId: string, title: string, when: When): string {
  const start = when.allDay ? dateOnly(when.first).toString() : String(when.startMs);
  return `claude-${createHash('sha256').update([calendarId, normalizeTitle(title), start].join('\u0000')).digest('hex').slice(0, 40)}`;
}

export function newEventData(uid: string, f: EventFields, owner: string, nowMs: number): string {
  const cal = new ICAL.Component('vcalendar');
  cal.addPropertyWithValue('version', '2.0');
  cal.addPropertyWithValue('prodid', '-//icloud-mail-mcp//calendar//EN');
  cal.addPropertyWithValue('calscale', 'GREGORIAN');
  const ev = new ICAL.Component('vevent');
  ev.addPropertyWithValue('uid', uid);
  ev.addPropertyWithValue('dtstamp', utc(nowMs));
  ev.addPropertyWithValue('created', utc(nowMs));
  // All-day entries (no school, a test) should not block the day as busy.
  if (f.when?.allDay) ev.addPropertyWithValue('transp', 'TRANSPARENT');
  cal.addSubcomponent(ev);
  applyFields(ev, f, owner);
  return `${cal.toString()}\r\n`;
}

/** The object's data with the fields applied to its main event (the series, when it repeats). */
export function editedEventData(data: string, f: EventFields, owner: string, nowMs: number): string {
  const cal = new ICAL.Component(ICAL.parse(data) as unknown as unknown[]);
  const ev = cal.getAllSubcomponents('vevent').find((v) => !v.hasProperty('recurrence-id'));
  if (!ev) throw new MailError('FORBIDDEN', 'This is an invitation to a single date of someone else\'s repeating event; change it in the Calendar app.');
  applyFields(ev, f, owner);
  ev.updatePropertyWithValue('dtstamp', utc(nowMs));
  ev.updatePropertyWithValue('last-modified', utc(nowMs));
  ev.updatePropertyWithValue('sequence', Number(ev.getFirstPropertyValue('sequence') ?? 0) + 1);
  return `${cal.toString()}\r\n`;
}
