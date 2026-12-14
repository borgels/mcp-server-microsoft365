import { describe, expect, it } from 'vitest';
import { createMicrosoft365Gateway, microsoft365ToolCatalog, type GatewayJsonObject } from '../src/gateway.js';
import {
  eventListSchema,
  formatInZone,
  MAX_EVENT_PAGES,
  meetingTimesSchema,
  offsetMinutes,
  wallToInstant,
  type EventList,
  type MeetingTimes,
} from '../src/graph/calendar.js';

const TOKEN = 'delegated-token-0123456789abcdef';

/** An event as Microsoft Graph gives it in calendarView, asked for in Europe/Copenhagen (made-up data). */
function graphEvent(overrides: Record<string, unknown> = {}): Record<string, unknown> {
  return {
    id: 'evt-1',
    subject: 'Ugemøde',
    start: { dateTime: '2026-12-07T09:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    end: { dateTime: '2026-12-07T10:30:00.0000000', timeZone: 'Europe/Copenhagen' },
    isAllDay: false,
    location: { displayName: 'Mødelokale 2' },
    organizer: { emailAddress: { name: 'Mette Holm', address: 'mette@example.com' } },
    attendees: [
      { type: 'required', status: { response: 'accepted' }, emailAddress: { name: 'Jonas Berg', address: 'jonas@example.com' } },
      { type: 'optional', status: { response: 'none' }, emailAddress: { name: 'Sara Lind', address: 'sara@example.com' } },
    ],
    isOrganizer: false,
    isCancelled: false,
    isOnlineMeeting: true,
    onlineMeeting: { joinUrl: 'https://teams.example.com/join/1' },
    responseStatus: { response: 'accepted' },
    showAs: 'busy',
    sensitivity: 'normal',
    bodyPreview: 'Dagsorden følger',
    webLink: 'https://outlook.example.com/evt-1',
    seriesMasterId: null,
    type: 'singleInstance',
    ...overrides,
  };
}

const WEEK: Record<string, unknown>[] = [
  graphEvent(),
  graphEvent({
    id: 'evt-2',
    subject: 'Fokustid',
    attendees: [],
    isOrganizer: true,
    isOnlineMeeting: false,
    onlineMeeting: null,
    responseStatus: { response: 'organizer' },
    location: { displayName: '' },
    start: { dateTime: '2026-12-08T13:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    end: { dateTime: '2026-12-08T15:00:00.0000000', timeZone: 'Europe/Copenhagen' },
  }),
  graphEvent({
    id: 'evt-3',
    subject: 'Julefrokost',
    isAllDay: true,
    start: { dateTime: '2026-12-11T00:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    end: { dateTime: '2026-12-12T00:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    showAs: 'aNewCode',
  }),
  graphEvent({
    id: 'evt-4',
    subject: 'Leverandørmøde',
    responseStatus: { response: 'notResponded' },
    start: { dateTime: '2026-12-09T08:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    end: { dateTime: '2026-12-09T08:45:00.0000000', timeZone: 'Europe/Copenhagen' },
  }),
  graphEvent({
    id: 'evt-5',
    subject: 'Aflyst status',
    isCancelled: true,
    start: { dateTime: '2026-12-10T11:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    end: { dateTime: '2026-12-10T12:00:00.0000000', timeZone: 'Europe/Copenhagen' },
  }),
];

function gatewayWith(handler: (req: Request) => Response | Promise<Response>) {
  const requests: Request[] = [];
  const bodies: string[] = [];
  const gateway = createMicrosoft365Gateway({
    accessToken: TOKEN,
    policy: { access: 'delegated' },
    fetchImpl: async (input, init) => {
      const req = new Request(input, init);
      requests.push(req);
      bodies.push(typeof init?.body === 'string' ? init.body : '');
      return handler(req);
    },
  });
  return { gateway, requests, bodies };
}

/** calendarView in pages of `size`, linked by @odata.nextLink as Graph does. */
function pagedCalendar(events: Record<string, unknown>[], size: number) {
  return (req: Request): Response => {
    const url = new URL(req.url);
    const skip = Number(url.searchParams.get('$skip') ?? 0);
    const page = events.slice(skip, skip + size);
    const next = skip + size < events.length ? `https://graph.microsoft.com/v1.0/me/calendarView?$skip=${skip + size}` : undefined;
    return Response.json({ value: page, ...(next ? { '@odata.nextLink': next } : {}) });
  };
}

const week: GatewayJsonObject = { start: '2026-12-07', end: '2026-12-14', timeZone: 'Europe/Copenhagen' };

describe('time zones', () => {
  it('gives offsets for winter and summer, and finds the instant of a wall time', () => {
    expect(offsetMinutes(Date.parse('2026-12-07T12:00:00Z'), 'Europe/Copenhagen')).toBe(60);
    expect(offsetMinutes(Date.parse('2026-07-07T12:00:00Z'), 'Europe/Copenhagen')).toBe(120);
    expect(offsetMinutes(Date.parse('2026-07-07T12:00:00Z'), 'America/New_York')).toBe(-240);
    expect(new Date(wallToInstant('2026-07-07T09:00:00.0000000', 'Europe/Copenhagen')).toISOString()).toBe('2026-07-07T07:00:00.000Z');
    expect(new Date(wallToInstant('2026-03-29T03:30:00', 'Europe/Copenhagen')).toISOString()).toBe('2026-03-29T01:30:00.000Z');
    expect(formatInZone(Date.parse('2026-12-07T08:00:00Z'), 'Europe/Copenhagen')).toBe('2026-12-07T09:00:00+01:00');
    expect(formatInZone(Date.parse('2026-12-07T08:00:00Z'), 'UTC')).toBe('2026-12-07T08:00:00Z');
  });
});

describe('list_events in its fixed form', () => {
  it('has the form in the catalog, as JSON Schema with an object root', () => {
    for (const name of ['list_events', 'find_meeting_times']) {
      const entry = microsoft365ToolCatalog.find(tool => tool.name === name)!;
      const schema = entry.outputSchema as { type?: string; additionalProperties?: boolean; required?: string[] };
      expect(schema.type).toBe('object');
      expect(schema.additionalProperties).toBe(false);
      expect(JSON.stringify(schema)).not.toContain('"format"');
    }
    const events = microsoft365ToolCatalog.find(tool => tool.name === 'list_events')!.outputSchema as { required?: string[] };
    expect(events.required).toEqual(['period', 'timeZone', 'complete', 'total', 'totals', 'events']);
    // Only the tools with a form carry one.
    expect(microsoft365ToolCatalog.filter(tool => tool.outputSchema).map(tool => tool.name).sort()).toEqual(['find_meeting_times', 'list_events']);
  });

  it('reads every page of the period, counts over all of it and lists the first rows', async () => {
    const { gateway, requests } = gatewayWith(pagedCalendar(WEEK, 2));
    const result = await gateway.callTool('list_events', { ...week, top: 3 });
    expect(result.isError).toBeUndefined();
    const data = result.structuredContent as EventList;
    expect(eventListSchema.safeParse(data).success).toBe(true);
    expect(requests).toHaveLength(3);
    // A date without an offset is in the zone asked for.
    const first = new URL(requests[0]!.url);
    expect(first.searchParams.get('startDateTime')).toBe('2026-12-06T23:00:00.000Z');
    expect(first.searchParams.get('endDateTime')).toBe('2026-12-13T23:00:00.000Z');
    for (const req of requests) expect(req.headers.get('prefer')).toBe('outlook.timezone="Europe/Copenhagen"');

    expect(data.period).toEqual({ from: '2026-12-07T00:00:00+01:00', to: '2026-12-14T00:00:00+01:00' });
    expect(data.timeZone).toBe('Europe/Copenhagen');
    expect(data.complete).toBe(true);
    expect(data.total).toBe(5);
    expect(data.totals).toEqual({ events: 5, meetings: 2, meetingMinutes: 135, allDay: 1, cancelled: 1, notResponded: 1 });
    expect(data.events.map(row => row.id)).toEqual(['evt-1', 'evt-2', 'evt-4']);
    expect(data.events[0]).toEqual({
      id: 'evt-1',
      subject: 'Ugemøde',
      start: '2026-12-07T09:00:00+01:00',
      end: '2026-12-07T10:30:00+01:00',
      allDay: false,
      minutes: 90,
      isMeeting: true,
      location: 'Mødelokale 2',
      isOnlineMeeting: true,
      joinUrl: 'https://teams.example.com/join/1',
      organizer: { name: 'Mette Holm', address: 'mette@example.com' },
      isOrganizer: false,
      attendeeCount: 2,
      attendees: [
        { name: 'Jonas Berg', address: 'jonas@example.com', type: 'required', response: 'accepted' },
        { name: 'Sara Lind', address: 'sara@example.com', type: 'optional', response: 'none' },
      ],
      response: 'accepted',
      showAs: 'busy',
      isCancelled: false,
      sensitivity: 'normal',
      type: 'singleInstance',
      seriesMasterId: null,
      bodyPreview: 'Dagsorden følger',
      webLink: 'https://outlook.example.com/evt-1',
    });
    // An appointment without attendees is not a meeting; an empty location is null.
    expect(data.events[1]).toMatchObject({ isMeeting: false, location: null, joinUrl: null, attendeeCount: 0 });
  });

  it('gives a whole-day event as dates, and a code Graph adds later as unknown', async () => {
    const { gateway } = gatewayWith(pagedCalendar(WEEK, 100));
    const data = (await gateway.callTool('list_events', week)).structuredContent as EventList;
    const party = data.events.find(row => row.id === 'evt-3')!;
    expect(party).toMatchObject({ start: '2026-12-11', end: '2026-12-12', allDay: true, minutes: 1440, isMeeting: false, showAs: 'unknown' });
    expect(data.events.map(row => row.id)).toEqual(['evt-1', 'evt-2', 'evt-4', 'evt-5', 'evt-3']);
  });

  it('counts only the part of a meeting inside the period', async () => {
    const long = graphEvent({
      start: { dateTime: '2026-12-06T23:00:00.0000000', timeZone: 'Europe/Copenhagen' },
      end: { dateTime: '2026-12-07T01:00:00.0000000', timeZone: 'Europe/Copenhagen' },
    });
    const { gateway } = gatewayWith(pagedCalendar([long], 100));
    const data = (await gateway.callTool('list_events', week)).structuredContent as EventList;
    expect(data.events[0]!.minutes).toBe(120);
    expect(data.totals.meetingMinutes).toBe(60);
  });

  it('says it is not complete when the period has more pages than it reads', async () => {
    const many = Array.from({ length: MAX_EVENT_PAGES + 1 }, (_, i) => graphEvent({ id: `evt-${i}` }));
    const { gateway, requests } = gatewayWith(pagedCalendar(many, 1));
    const data = (await gateway.callTool('list_events', week)).structuredContent as EventList;
    expect(requests).toHaveLength(MAX_EVENT_PAGES);
    expect(data.complete).toBe(false);
    expect(data.total).toBe(MAX_EVENT_PAGES);
  });

  it('answers what it read, not complete, when a later page fails', async () => {
    const paged = pagedCalendar(WEEK, 2);
    const { gateway } = gatewayWith(req =>
      new URL(req.url).searchParams.get('$skip') === '4' ? Response.json({ error: { code: 'ServiceUnavailable' } }, { status: 400 }) : paged(req),
    );
    const result = await gateway.callTool('list_events', week);
    const data = result.structuredContent as EventList;
    expect(result.isError).toBeUndefined();
    expect(data).toMatchObject({ complete: false, total: 4 });
  });

  it('leaves out an event without a readable time, and says it is not complete', async () => {
    const { gateway } = gatewayWith(pagedCalendar([graphEvent(), graphEvent({ id: 'evt-x', start: null })], 100));
    const data = (await gateway.callTool('list_events', week)).structuredContent as EventList;
    expect(data.total).toBe(1);
    expect(data.complete).toBe(false);
  });

  it('answers in UTC for a zone it cannot compute offsets for, and keeps an offset given', async () => {
    const { gateway, requests } = gatewayWith(req => {
      expect(req.headers.get('prefer')).toBe('outlook.timezone="UTC"');
      return Response.json({ value: [graphEvent({ start: { dateTime: '2026-12-07T08:00:00.0000000', timeZone: 'UTC' }, end: { dateTime: '2026-12-07T09:00:00.0000000', timeZone: 'UTC' } })] });
    });
    const data = (await gateway.callTool('list_events', { start: '2026-12-07T00:00:00+01:00', end: '2026-12-14', timeZone: 'Romance Standard Time' }))
      .structuredContent as EventList;
    expect(data.timeZone).toBe('UTC');
    expect(data.period).toEqual({ from: '2026-12-06T23:00:00Z', to: '2026-12-14T00:00:00Z' });
    expect(data.events[0]!.start).toBe('2026-12-07T08:00:00Z');
    expect(new URL(requests[0]!.url).searchParams.get('startDateTime')).toBe('2026-12-06T23:00:00.000Z');
  });

  it('says it is not complete for a page without its list, a row that is not an event, or a broken time', async () => {
    const broken = graphEvent({ id: 'evt-b', start: { dateTime: '2026-12-07T09:00:broken', timeZone: 'Europe/Copenhagen' } });
    for (const body of [{}, { value: ['not an event', graphEvent()] }, { value: [broken, graphEvent()] }]) {
      const { gateway } = gatewayWith(() => Response.json(body));
      const result = await gateway.callTool('list_events', week);
      expect(result.isError).toBeUndefined();
      expect((result.structuredContent as EventList).complete).toBe(false);
    }
  });

  it('says there is nothing in an empty period', async () => {
    const { gateway } = gatewayWith(() => Response.json({ value: [] }));
    const data = (await gateway.callTool('list_events', week)).structuredContent as EventList;
    expect(data).toMatchObject({ complete: true, total: 0, events: [], totals: { events: 0, meetings: 0, meetingMinutes: 0 } });
  });

  it('refuses a time that is not ISO 8601 before asking Graph', async () => {
    const { gateway, requests } = gatewayWith(() => Response.json({ value: [] }));
    const result = await gateway.callTool('list_events', { start: 'næste uge', end: '2026-12-14' });
    expect(result.isError).toBe(true);
    expect(requests).toHaveLength(0);
  });
});

describe('find_meeting_times in its fixed form', () => {
  const slot = (start: string, end: string) => ({
    start: { dateTime: start, timeZone: 'Europe/Copenhagen' },
    end: { dateTime: end, timeZone: 'Europe/Copenhagen' },
  });
  const availability = (...states: string[]) =>
    states.map((availability, i) => ({ attendee: { type: 'required', emailAddress: { address: `kollega${i + 1}@example.com` } }, availability }));
  const answer = {
    emptySuggestionsReason: '',
    meetingTimeSuggestions: [
      { confidence: 50, organizerAvailability: 'free', attendeeAvailability: availability('free', 'busy'), locations: [], meetingTimeSlot: slot('2026-12-08T09:00:00.0000000', '2026-12-08T09:30:00.0000000'), suggestionReason: 'Some attendees are busy.' },
      { confidence: 100, organizerAvailability: 'free', attendeeAvailability: availability('free', 'free'), locations: [{ displayName: 'Mødelokale 1' }], meetingTimeSlot: slot('2026-12-09T13:00:00.0000000', '2026-12-09T13:30:00.0000000'), suggestionReason: 'All attendees are free.' },
      { confidence: 100, organizerAvailability: 'free', attendeeAvailability: availability('free', 'free'), locations: [], meetingTimeSlot: slot('2026-12-08T14:00:00.0000000', '2026-12-08T14:30:00.0000000'), suggestionReason: 'All attendees are free.' },
    ],
  };

  it('lists the times with most attendees free first, and how many can', async () => {
    const { gateway, requests, bodies } = gatewayWith(() => Response.json(answer));
    const result = await gateway.callTool('find_meeting_times', {
      attendees: ['kollega1@example.com', 'kollega2@example.com'],
      durationMinutes: 30,
      start: '2026-12-08T08:00:00',
      end: '2026-12-10T16:00:00',
      timeZone: 'Europe/Copenhagen',
    });
    const data = result.structuredContent as MeetingTimes;
    expect(meetingTimesSchema.safeParse(data).success).toBe(true);
    expect(requests[0]!.headers.get('prefer')).toBe('outlook.timezone="Europe/Copenhagen"');
    expect(JSON.parse(bodies[0]!).timeConstraint.timeslots[0].start).toEqual({ dateTime: '2026-12-08T08:00:00', timeZone: 'Europe/Copenhagen' });
    expect(data).toMatchObject({
      period: { from: '2026-12-08T08:00:00+01:00', to: '2026-12-10T16:00:00+01:00' },
      timeZone: 'Europe/Copenhagen',
      durationMinutes: 30,
      complete: true,
      total: 3,
      emptySuggestionsReason: null,
    });
    expect(data.suggestions.map(s => [s.start, s.availableCount, s.attendeeCount])).toEqual([
      ['2026-12-08T14:00:00+01:00', 2, 2],
      ['2026-12-09T13:00:00+01:00', 2, 2],
      ['2026-12-08T09:00:00+01:00', 1, 2],
    ]);
    expect(data.suggestions[1]).toMatchObject({ locations: ['Mødelokale 1'], confidence: 100, organizerAvailability: 'free', reason: 'All attendees are free.' });
  });

  it('says it is not complete when it found as many times as were asked for', async () => {
    const { gateway } = gatewayWith(() => Response.json(answer));
    const ask = { attendees: ['kollega1@example.com'], durationMinutes: 30, timeZone: 'Europe/Copenhagen' };
    expect(((await gateway.callTool('find_meeting_times', { ...ask, maxCandidates: 3 })).structuredContent as MeetingTimes).complete).toBe(false);
    expect(((await gateway.callTool('find_meeting_times', { ...ask, maxCandidates: 5 })).structuredContent as MeetingTimes).complete).toBe(true);
  });

  it('says why there is no time, and has no period without a window', async () => {
    const { gateway } = gatewayWith(() => Response.json({ emptySuggestionsReason: 'attendeesUnavailable', meetingTimeSuggestions: [] }));
    const data = (await gateway.callTool('find_meeting_times', { attendees: ['kollega1@example.com'], durationMinutes: 60 })).structuredContent as MeetingTimes;
    expect(data).toEqual({ period: null, timeZone: 'UTC', durationMinutes: 60, complete: true, total: 0, emptySuggestionsReason: 'attendeesUnavailable', suggestions: [] });
  });
});
