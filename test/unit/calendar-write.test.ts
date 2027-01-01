/** create_event, update_event, delete_event: what reaches the server, and what must be refused. */
import { Client } from '@modelcontextprotocol/client';
import { InMemoryTransport } from '@modelcontextprotocol/server';
import { afterAll, describe, expect, it } from 'vitest';
import { loadConfig } from '../../src/config.js';
import { clearSecrets, createLogger } from '../../src/log.js';
import { buildServer } from '../../src/server.js';
import { MailService } from '../../src/service.js';
import { FAKE_BASE, fakeCalDav, type FakeCalDavOptions } from '../helpers/fake-caldav.js';

const quiet = createLogger({ level: 'error', sink: () => undefined });
const USER = 'me@icloud.com';
const PASSWORD = 'abcd-efgh-ijkl-mnop';
const HOME = '/123456/calendars/home/';
const WRITE = ['create_event', 'update_event', 'delete_event'];
const NOW = Date.UTC(2027, 0, 2, 2, 0, 0);
afterAll(() => clearSecrets());

function ics(...lines: string[]): string {
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Apple Inc.//iOS//EN', 'BEGIN:VEVENT', 'UID:u1', 'DTSTAMP:20261201T000000Z', ...lines, 'END:VEVENT', 'END:VCALENDAR', ''].join('\r\n');
}
const DENTIST = ics('DTSTART;TZID=America/Chicago:20270112T150000', 'DTEND;TZID=America/Chicago:20270112T154500', 'SUMMARY:Dentist', 'LOCATION:Main St', 'X-APPLE-TRAVEL-ADVISORY-BEHAVIOR:AUTOMATIC', 'BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT30M', 'END:VALARM');

async function setup(env: Record<string, string> = {}, fake: Partial<FakeCalDavOptions> = {}, data: Record<string, string> = {}) {
  const objects = Object.entries(data).map(([file, d]) => ({ calendar: file.startsWith('work-') ? 'work' : 'home', file, data: d })) as FakeCalDavOptions['objects'];
  const f = fakeCalDav({ user: USER, password: PASSWORD, objects, ...fake });
  const config = loadConfig(
    { ICLOUD_EMAIL: USER, ICLOUD_APP_PASSWORD: PASSWORD, MAIL_AUDIT_LOG: 'off', MAIL_TIMEZONE: 'America/Chicago', CALDAV_URL: FAKE_BASE, CALENDAR_WRITE_TO: 'Home', ...env },
    { platform: 'linux', home: '/tmp' },
  );
  const service = new MailService(config, { logger: quiet, platform: 'linux', calendarHttp: f.http, now: () => NOW });
  const [a, b] = InMemoryTransport.createLinkedPair();
  await buildServer(service).connect(a);
  const client = new Client({ name: 't', version: '1' });
  await client.connect(b);
  const call = async (name: string, args: Record<string, unknown>) => {
    const r = await client.callTool({ name, arguments: args });
    const text = (r.content as Array<{ text: string }>)[0]?.text ?? '';
    return { isError: r.isError === true, text, json: r.isError ? null : (JSON.parse(text.slice(text.indexOf('{'))) as { result: string; event: Record<string, unknown> }) };
  };
  return {
    call,
    objects,
    data: (i = 0) => (objects[i]?.data ?? '').replace(/\r\n[ \t]/g, ''),
    writes: () => f.requests.filter((r) => r.method === 'PUT' || r.method === 'DELETE'),
    names: async () => (await client.listTools()).tools.map((t) => t.name),
  };
}

describe('calendar write tools', () => {
  it('exist only with a chosen calendar, calendars on and read-only mode off', async () => {
    expect(await (await setup()).names()).toEqual(expect.arrayContaining(WRITE));
    const off: Array<Record<string, string>> = [{ CALENDAR_WRITE_TO: '' }, { MAIL_READ_ONLY: 'true' }, { CALENDAR_ENABLED: 'false' }];
    for (const env of off) expect((await (await setup(env)).names()).filter((n) => WRITE.includes(n))).toEqual([]);
  });
});

describe('create_event', () => {
  it('adds a plain all-day event with no time, alert or guests', async () => {
    const s = await setup();
    const r = await s.call('create_event', { title: 'Isla: Spelling test', start: '2027-01-08' });
    expect(r.json).toMatchObject({ result: 'created', event: { calendar: 'Home', title: 'Isla: Spelling test', start: '2027-01-08', end: '2027-01-08', all_day: true } });
    expect(s.data()).toContain('DTSTART;VALUE=DATE:20270108\r\nDTEND;VALUE=DATE:20270109\r\n');
    expect(s.data()).not.toMatch(/VALARM|ATTENDEE|ORGANIZER|RRULE/);
    expect(s.writes()[0]?.headers['If-None-Match']).toBe('*');
  });

  it('adds a timed event in the user zone with place, notes, alerts and guests', async () => {
    const s = await setup();
    const r = await s.call('create_event', { title: 'Conference', start: '2027-07-08T15:00', end: '2027-07-08T15:30', location: 'Room 4', notes: 'Bring; list,\nplease', alerts: [0, 1440], guests: ['kid@x.org'] });
    expect(r.json).toMatchObject({ event: { start: '2027-07-08T15:00:00-05:00', end: '2027-07-08T15:30:00-05:00', all_day: false, location: 'Room 4' } });
    for (const part of ['DTSTART:20270708T200000Z', 'DTEND:20270708T203000Z', 'DESCRIPTION:Bring\\; list\\,\\nplease', 'ORGANIZER:mailto:me@icloud.com', 'TRIGGER:-P1D']) expect(s.data()).toContain(part);
    expect(s.data().match(/BEGIN:VALARM/g)).toHaveLength(2);
    expect(s.data()).toMatch(/ATTENDEE;[^\r]*RSVP=TRUE[^\r]*:mailto:kid@x\.org/);
  });

  it('never adds the same event twice, and leaves one that was changed since alone', async () => {
    const s = await setup();
    await s.call('create_event', { title: 'No school', start: '2027-01-18' });
    expect((await s.call('create_event', { title: ' no  SCHOOL', start: '2027-01-18' })).json?.result).toBe('already there');
    s.objects[0]!.data = s.objects[0]!.data.replace('SUMMARY:No school', 'SUMMARY:Renamed');
    expect((await s.call('create_event', { title: 'No school', start: '2027-01-18' })).json).toMatchObject({ result: 'already there', event: { title: 'Renamed' } });
    expect(s.objects).toHaveLength(1);
  });

  it('cannot be used to inject properties, and folds long lines without breaking them', async () => {
    const s = await setup();
    const long = 'é🎉'.repeat(60);
    await s.call('create_event', { title: 'Fun\r\nATTENDEE:mailto:a@b.c', start: '2027-01-08', notes: `END:VEVENT\r\nBEGIN:VALARM\r${long}` });
    const lines = s.data().split('\r\n');
    expect(lines.filter((l) => /^(ATTENDEE|BEGIN:VALARM)/.test(l))).toEqual([]);
    expect(lines.filter((l) => l === 'END:VEVENT')).toHaveLength(1);
    expect(s.data()).toContain(long);
  });

  it('refuses bad input, unknown and read-only calendars without writing', async () => {
    const s = await setup();
    for (const args of [
      { title: 'x', start: '2027-02-30' },
      { title: 'x', start: 'friday' },
      { title: 'x', start: '2027-01-08', end: '2027-01-07' },
      { title: 'x', start: '2027-01-08', end: '2027-01-08T10:00' },
      { title: '\u200b', start: '2027-01-08' },
      { title: 'x', start: '2027-01-08', guests: ['not an address'] },
      { title: 'x', start: '2027-01-08', calendar: 'Work' },
    ])
      expect((await s.call('create_event', args)).isError, JSON.stringify(args)).toBe(true);
    const ro = await setup({}, { readOnlyCalendars: ['home'] });
    expect((await ro.call('create_event', { title: 'x', start: '2027-01-08' })).text).toMatch(/read-only/);
    const unknown = await setup({ CALENDAR_WRITE_TO: 'Nope' });
    expect((await unknown.call('create_event', { title: 'x', start: '2027-01-08' })).text).toMatch(/Unknown calendar/);
    expect([...s.writes(), ...ro.writes(), ...unknown.writes()]).toEqual([]);
  });
});

describe('update_event', () => {
  const href = `${HOME}d.ics`;
  it('moves an event, keeping its length and everything else', async () => {
    const s = await setup({}, {}, { 'd.ics': DENTIST });
    const r = await s.call('update_event', { href, current_title: 'Dentist', start: '2027-01-13T09:00' });
    expect(r.json).toMatchObject({ result: 'updated', event: { start: '2027-01-13T09:00:00-06:00', end: '2027-01-13T09:45:00-06:00', location: 'Main St' } });
    for (const part of ['X-APPLE-TRAVEL-ADVISORY-BEHAVIOR:AUTOMATIC', 'TRIGGER:-PT30M', 'UID:u1', 'SEQUENCE:1']) expect(s.data()).toContain(part);
    expect(s.writes()[0]?.headers['If-Match']).toBe('"d.ics-1"');
  });

  it('replaces alerts, clears fields, and turns a timed event into an all-day one', async () => {
    const s = await setup({}, {}, { 'd.ics': DENTIST });
    await s.call('update_event', { href, current_title: 'dentist', title: 'Orthodontist', start: '2027-01-14', alerts: [], location: '' });
    expect(s.data()).toContain('DTSTART;VALUE=DATE:20270114\r\nDTEND;VALUE=DATE:20270115');
    expect(s.data()).toContain('SUMMARY:Orthodontist');
    expect(s.data()).not.toMatch(/VALARM|LOCATION/);
  });

  it('adds and removes guests, keeping the replies of those who stay', async () => {
    const withGuests = DENTIST.replace('LOCATION:Main St', 'ORGANIZER:mailto:me@icloud.com\r\nATTENDEE;PARTSTAT=ACCEPTED:mailto:me@icloud.com\r\nATTENDEE;PARTSTAT=ACCEPTED:mailto:stay@x.org\r\nATTENDEE:mailto:go@x.org');
    const s = await setup({}, {}, { 'd.ics': withGuests });
    await s.call('update_event', { href, current_title: 'Dentist', guests: ['Stay@x.org', 'new@x.org'] });
    expect(s.data()).toContain('ATTENDEE;PARTSTAT=ACCEPTED:mailto:stay@x.org');
    expect(s.data()).toContain('mailto:new@x.org');
    expect(s.data()).not.toContain('go@x.org');
    expect(s.data().match(/^ATTENDEE/gm)).toHaveLength(3);
    await s.call('update_event', { href, current_title: 'Dentist', guests: [] });
    expect(s.data()).not.toMatch(/ATTENDEE|ORGANIZER/);
  });

  it('refuses other calendars, wrong titles, other organizers, empty changes and lost races', async () => {
    const foreign = DENTIST.replace('LOCATION:Main St', 'ORGANIZER:mailto:boss@x.org');
    const s = await setup({}, {}, { 'd.ics': DENTIST, 'f.ics': foreign, 'work-d.ics': DENTIST });
    const change = { current_title: 'Dentist', title: 'New' };
    expect((await s.call('update_event', { href: '/123456/calendars/work/work-d.ics', ...change })).text).toMatch(/only calendar that may be changed/);
    expect((await s.call('update_event', { href, ...change, current_title: 'Lunch' })).text).toMatch(/is "Dentist", not "Lunch"/);
    expect((await s.call('update_event', { href: `${HOME}f.ics`, ...change })).text).toMatch(/Someone else organizes/);
    expect((await s.call('update_event', { href, current_title: 'Dentist' })).text).toMatch(/Say what to change/);
    expect((await s.call('update_event', { href: 'https://evil.example/d.ics', ...change })).isError).toBe(true);
    expect(s.writes()).toEqual([]);
    const race = await setup({}, { changedMeanwhile: true }, { 'd.ics': DENTIST });
    expect((await race.call('update_event', { href, ...change })).text).toMatch(/changed this event in the meantime/);
    expect(race.data()).toContain('SUMMARY:Dentist');
  });
});

describe('delete_event', () => {
  const href = `${HOME}d.ics`;
  it('deletes exactly the named event, with the version check', async () => {
    const s = await setup({}, {}, { 'd.ics': DENTIST, 'e.ics': DENTIST });
    expect((await s.call('delete_event', { href, current_title: 'Lunch' })).isError).toBe(true);
    expect(s.objects).toHaveLength(2);
    expect((await s.call('delete_event', { href, current_title: 'Dentist' })).json).toMatchObject({ result: 'deleted', event: { title: 'Dentist', start: '2027-01-12T15:00:00-06:00' } });
    expect(s.objects.map((o) => o.file)).toEqual(['e.ics']);
    const race = await setup({}, { changedMeanwhile: true }, { 'd.ics': DENTIST });
    expect((await race.call('delete_event', { href, current_title: 'Dentist' })).isError).toBe(true);
    expect(race.objects).toHaveLength(1);
  });

  it('touches a repeating event only as a whole series and only when told to', async () => {
    const weekly = DENTIST.replace('SUMMARY:Dentist', 'SUMMARY:Piano\r\nRRULE:FREQ=WEEKLY');
    const s = await setup({}, {}, { 'd.ics': weekly });
    expect((await s.call('delete_event', { href, current_title: 'Piano' })).text).toMatch(/whole_series/);
    expect((await s.call('update_event', { href, current_title: 'Piano', title: 'Drums' })).text).toMatch(/whole_series/);
    expect((await s.call('update_event', { href, current_title: 'Piano', whole_series: true, start: '2027-01-12T16:00' })).isError).toBe(true);
    expect(s.writes()).toEqual([]);
    expect((await s.call('update_event', { href, current_title: 'Piano', whole_series: true, title: 'Drums' })).json?.result).toBe('updated');
    expect(s.data()).toContain('RRULE:FREQ=WEEKLY');
    expect((await s.call('delete_event', { href, current_title: 'Drums', whole_series: true })).json?.result).toBe('deleted');
  });
});
