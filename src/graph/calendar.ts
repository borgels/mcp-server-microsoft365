/**
 * The calendar reads with a fixed answer (MCP outputSchema): list_events and find_meeting_times.
 *
 * Each maps Microsoft Graph's answer to one form, checked by its zod schema, so a host can show it as it is: times as
 * ISO 8601 with the offset of the zone the answer is in (dates `YYYY-MM-DD` for a whole-day event), Graph's own codes
 * for statuses (a code Graph adds later reads as its `unknown` value), `null` for what Graph did not give, and totals
 * over everything the call read, with `complete` false when not all of it could be read. Nothing is kept between calls.
 */
import { z } from 'zod/v4';
import type { GraphClient } from './client.js';
import { RefusedError } from './personal.js';
import { pathSegment } from './path.js';

/** Events read per request, and the most requests one list_events call makes (so at most 1,000 events). */
export const EVENTS_PAGE_SIZE = 100;
export const MAX_EVENT_PAGES = 10;
/** Rows list_events returns when `top` is not given. */
export const DEFAULT_EVENT_ROWS = 50;

const EVENT_FIELDS = [
  'id',
  'subject',
  'start',
  'end',
  'isAllDay',
  'location',
  'organizer',
  'attendees',
  'isOrganizer',
  'isCancelled',
  'isOnlineMeeting',
  'onlineMeeting',
  'responseStatus',
  'showAs',
  'sensitivity',
  'bodyPreview',
  'webLink',
  'seriesMasterId',
  'type',
].join(',');

// ------------------------------------------------------------------------------------------------------- the forms

const RESPONSES = ['none', 'organizer', 'tentativelyAccepted', 'accepted', 'declined', 'notResponded'] as const;
const SHOW_AS = ['free', 'tentative', 'busy', 'oof', 'workingElsewhere', 'unknown'] as const;
const SENSITIVITY = ['normal', 'personal', 'private', 'confidential'] as const;
const EVENT_TYPES = ['singleInstance', 'occurrence', 'exception', 'seriesMaster'] as const;
const ATTENDEE_TYPES = ['required', 'optional', 'resource'] as const;
const AVAILABILITY = ['free', 'tentative', 'busy', 'oof', 'workingElsewhere', 'unknown'] as const;
const EMPTY_REASONS = ['attendeesUnavailable', 'attendeesUnavailableOrUnknown', 'locationsUnavailable', 'organizerUnavailable', 'unknown'] as const;

const text = z.string().nullable();
const count = z.number().int().min(0);
const period = z.strictObject({ from: z.string(), to: z.string() });
const person = z.strictObject({ name: text, address: text });

export const eventRowSchema = z.strictObject({
  id: z.string(),
  subject: text,
  /** ISO 8601 with offset; for a whole-day event the date (YYYY-MM-DD). */
  start: z.string(),
  /** ISO 8601 with offset; for a whole-day event the day after the last day (YYYY-MM-DD), as Graph gives it. */
  end: z.string(),
  allDay: z.boolean(),
  minutes: count,
  /** Not cancelled, not whole-day, and with attendees. */
  isMeeting: z.boolean(),
  location: text,
  isOnlineMeeting: z.boolean(),
  joinUrl: text,
  organizer: person.nullable(),
  isOrganizer: z.boolean(),
  attendeeCount: count,
  attendees: z.array(z.strictObject({ name: text, address: text, type: z.enum(ATTENDEE_TYPES), response: z.enum(RESPONSES) })),
  response: z.enum(RESPONSES),
  showAs: z.enum(SHOW_AS),
  isCancelled: z.boolean(),
  sensitivity: z.enum(SENSITIVITY),
  type: z.enum(EVENT_TYPES),
  seriesMasterId: text,
  bodyPreview: text,
  webLink: text,
});

export const eventListSchema = z.strictObject({
  period,
  timeZone: z.string(),
  complete: z.boolean(),
  /** Every event in the period that was read; `events` has the first `top` of them. */
  total: count,
  totals: z.strictObject({
    events: count,
    meetings: count,
    /** The meetings' time inside the period, in minutes (overlapping meetings both count). */
    meetingMinutes: count,
    allDay: count,
    cancelled: count,
    /** Meetings the person was invited to and has not answered. */
    notResponded: count,
  }),
  events: z.array(eventRowSchema),
});

export const meetingTimesSchema = z.strictObject({
  /** The window searched, when one was given and its offset is known. */
  period: period.nullable(),
  timeZone: z.string(),
  durationMinutes: count,
  complete: z.boolean(),
  total: count,
  emptySuggestionsReason: z.enum(EMPTY_REASONS).nullable(),
  /** Most attendees free first, then Graph's confidence, then the earliest. */
  suggestions: z.array(
    z.strictObject({
      start: z.string(),
      end: z.string(),
      confidence: z.number().min(0).max(100).nullable(),
      organizerAvailability: z.enum(AVAILABILITY),
      availableCount: count,
      attendeeCount: count,
      attendees: z.array(z.strictObject({ name: text, address: text, type: z.enum(ATTENDEE_TYPES), availability: z.enum(AVAILABILITY) })),
      locations: z.array(z.string()),
      reason: text,
    }),
  ),
});

export type EventList = z.infer<typeof eventListSchema>;
export type EventRow = z.infer<typeof eventRowSchema>;
export type MeetingTimes = z.infer<typeof meetingTimesSchema>;

// ---------------------------------------------------------------------------------------------------- time zones

/** True when the zone is one the runtime can compute offsets for (IANA names and UTC). */
export function knownZone(zone: string): boolean {
  try {
    new Intl.DateTimeFormat('en-US', { timeZone: zone });
    return true;
  } catch {
    return false;
  }
}

/** The zone's offset from UTC at an instant, in minutes. */
export function offsetMinutes(ms: number, zone: string): number {
  const name =
    new Intl.DateTimeFormat('en-US', { timeZone: zone, timeZoneName: 'longOffset' })
      .formatToParts(new Date(ms))
      .find(part => part.type === 'timeZoneName')?.value ?? 'GMT';
  const match = /^GMT([+-])(\d{1,2})(?::?(\d{2}))?$/.exec(name);
  if (!match) return 0;
  const minutes = Number(match[2]) * 60 + Number(match[3] ?? 0);
  return match[1] === '-' ? -minutes : minutes;
}

/**
 * A wall-clock time in a zone (no offset), as an instant. In the hour that repeats when summer time ends, the later
 * (standard time) instant is chosen: Graph's local time does not say which, and whole-day events need local times.
 */
export function wallToInstant(wall: string, zone: string): number {
  const asUtc = Date.parse(`${normalWall(wall)}Z`);
  const first = asUtc - offsetMinutes(asUtc, zone) * 60_000;
  const second = asUtc - offsetMinutes(first, zone) * 60_000;
  return second;
}

/** An instant as ISO 8601 in the zone, with its offset ("Z" for UTC). */
export function formatInZone(ms: number, zone: string): string {
  const offset = offsetMinutes(ms, zone);
  const local = new Date(ms + offset * 60_000).toISOString().slice(0, 19);
  if (zone === 'UTC' || zone === 'Etc/UTC') return `${local}Z`;
  const sign = offset < 0 ? '-' : '+';
  const abs = Math.abs(offset);
  return `${local}${sign}${String(Math.floor(abs / 60)).padStart(2, '0')}:${String(abs % 60).padStart(2, '0')}`;
}

/** "2026-12-01" or "2026-12-01T09:00" or "2026-12-01T09:00:00.0000000" as "YYYY-MM-DDTHH:mm:ss". */
function normalWall(value: string): string {
  const [date, time = '00:00:00'] = value.split('T') as [string, string?];
  const [h = '00', m = '00', s = '00'] = time.split('.')[0]!.split(':');
  return `${date}T${h.padStart(2, '0')}:${m.padStart(2, '0')}:${s.padStart(2, '0')}`;
}

const ISO_INPUT = /^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(Z|[+-]\d{2}:\d{2})?)?$/;
const HAS_OFFSET = /(Z|[+-]\d{2}:\d{2})$/;

/**
 * A time from the input as an instant: with its own offset as given, without one in the zone (when the zone is known)
 * or in UTC.
 */
function inputInstant(value: string, zone: string | undefined): number {
  if (!ISO_INPUT.test(value)) throw new RefusedError('invalid_value');
  if (value.length > 10 && HAS_OFFSET.test(value)) return Date.parse(value);
  return zone ? wallToInstant(value, zone) : Date.parse(`${normalWall(value)}Z`);
}

/** The zone the answer is in: the one asked for when its offsets are known, else UTC. */
function answerZone(timeZone: string | undefined): string {
  if (timeZone === undefined) return 'UTC';
  if (!/^[\x20-\x7e]{1,100}$/.test(timeZone) || /["\\]/.test(timeZone)) throw new RefusedError('invalid_value');
  return knownZone(timeZone) ? timeZone : 'UTC';
}

/** A Graph dateTimeTimeZone in the answer's zone (Graph was asked for that zone) as an instant. */
function graphInstant(value: unknown, zone: string): number | undefined {
  const dateTime = record(value)?.dateTime;
  if (typeof dateTime !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?$/.test(dateTime)) return undefined;
  if (!Number.isFinite(Date.parse(`${normalWall(dateTime)}Z`))) return undefined;
  const graphZone = record(value)?.timeZone;
  return wallToInstant(dateTime, typeof graphZone === 'string' && knownZone(graphZone) ? graphZone : zone);
}

function preferZone(zone: string): Record<string, string> {
  return { Prefer: `outlook.timezone="${zone}"` };
}

// ------------------------------------------------------------------------------------------------- list_events

export interface ListEventsInput {
  start: string;
  end: string;
  calendarId?: string;
  top?: number;
  timeZone?: string;
}

/**
 * The events of a period, recurring ones as single occurrences, earliest first: every page Graph has for the period
 * (up to MAX_EVENT_PAGES), totals over all of them, and the first `top` as rows.
 */
export async function listEventsInForm(client: GraphClient, input: ListEventsInput): Promise<EventList> {
  const zone = answerZone(input.timeZone);
  // A time without an offset is in the zone asked for (as the tool says); UTC when that zone is not known here.
  const inputZone = input.timeZone !== undefined && zone === input.timeZone ? zone : undefined;
  const from = inputInstant(input.start, inputZone);
  const to = inputInstant(input.end, inputZone);
  if (!Number.isFinite(from) || !Number.isFinite(to)) throw new RefusedError('invalid_value');
  const path = input.calendarId ? `/me/calendars/${pathSegment(input.calendarId, 'calendarId')}/calendarView` : '/me/calendarView';
  const headers = preferZone(zone);

  const raw: Record<string, unknown>[] = [];
  let complete = true;
  let response = await client.request<{ value?: unknown[] }>({
    method: 'GET',
    path,
    query: {
      startDateTime: new Date(from).toISOString(),
      endDateTime: new Date(to).toISOString(),
      $select: EVENT_FIELDS,
      $orderby: 'start/dateTime',
      $top: EVENTS_PAGE_SIZE,
    },
    headers,
  });
  for (let page = 1; ; page += 1) {
    const value = response.data?.value;
    if (!Array.isArray(value)) complete = false;
    for (const entry of Array.isArray(value) ? value : []) {
      const event = record(entry);
      if (event) raw.push(event);
      else complete = false;
    }
    if (!response.nextLink) break;
    if (page >= MAX_EVENT_PAGES) {
      complete = false;
      break;
    }
    try {
      response = await client.request<{ value?: unknown[] }>({ method: 'GET', path: response.nextLink, headers });
    } catch {
      // A later page that cannot be read: what was read is answered, marked as not complete.
      complete = false;
      break;
    }
  }

  const rows: EventRow[] = [];
  for (const event of raw) {
    const row = eventRow(event, zone);
    if (row) rows.push(row);
    else complete = false;
  }
  rows.sort((a, b) => (startMs(a, zone) ?? 0) - (startMs(b, zone) ?? 0));

  let meetingMinutes = 0;
  for (const row of rows) {
    if (!row.isMeeting) continue;
    const start = Date.parse(row.start);
    const end = Date.parse(row.end);
    meetingMinutes += Math.max(0, Math.round((Math.min(end, to) - Math.max(start, from)) / 60_000));
  }
  const meetings = rows.filter(row => row.isMeeting);
  return {
    period: { from: formatInZone(from, zone), to: formatInZone(to, zone) },
    timeZone: zone,
    complete,
    total: rows.length,
    totals: {
      events: rows.length,
      meetings: meetings.length,
      meetingMinutes,
      allDay: rows.filter(row => row.allDay).length,
      cancelled: rows.filter(row => row.isCancelled).length,
      notResponded: meetings.filter(row => !row.isOrganizer && (row.response === 'none' || row.response === 'notResponded')).length,
    },
    events: rows.slice(0, input.top ?? DEFAULT_EVENT_ROWS),
  };
}

function startMs(row: EventRow, zone: string): number | undefined {
  return row.allDay ? wallToInstant(row.start, zone) : Date.parse(row.start);
}

/** One Graph event in the form; undefined when it has no id or no readable start and end. */
function eventRow(event: Record<string, unknown>, zone: string): EventRow | undefined {
  const id = event.id;
  if (typeof id !== 'string' || !id) return undefined;
  const allDay = event.isAllDay === true;
  const startAt = graphInstant(event.start, zone);
  const endAt = graphInstant(event.end, zone);
  if (startAt === undefined || endAt === undefined) return undefined;
  const startDate = String(record(event.start)?.dateTime).slice(0, 10);
  const endDate = String(record(event.end)?.dateTime).slice(0, 10);
  const attendees = (Array.isArray(event.attendees) ? event.attendees : []).map(entry => {
    const attendee = record(entry);
    return {
      ...personOf(attendee?.emailAddress),
      type: oneOf(ATTENDEE_TYPES, attendee?.type, 'required'),
      response: oneOf(RESPONSES, record(attendee?.status)?.response, 'none'),
    };
  });
  const isCancelled = event.isCancelled === true;
  const organizer = record(event.organizer)?.emailAddress === undefined ? null : personOf(record(event.organizer)?.emailAddress);
  return {
    id,
    subject: nonEmpty(event.subject),
    start: allDay ? startDate : formatInZone(startAt, zone),
    end: allDay ? endDate : formatInZone(endAt, zone),
    allDay,
    minutes: allDay
      ? Math.max(0, Math.round((Date.parse(`${endDate}T00:00:00Z`) - Date.parse(`${startDate}T00:00:00Z`)) / 60_000))
      : Math.max(0, Math.round((endAt - startAt) / 60_000)),
    isMeeting: !isCancelled && !allDay && attendees.length > 0,
    location: nonEmpty(record(event.location)?.displayName),
    isOnlineMeeting: event.isOnlineMeeting === true,
    joinUrl: nonEmpty(record(event.onlineMeeting)?.joinUrl),
    organizer,
    isOrganizer: event.isOrganizer === true,
    attendeeCount: attendees.length,
    attendees,
    response: oneOf(RESPONSES, record(event.responseStatus)?.response, 'none'),
    showAs: oneOf(SHOW_AS, event.showAs, 'unknown'),
    isCancelled,
    sensitivity: oneOf(SENSITIVITY, event.sensitivity, 'normal'),
    type: oneOf(EVENT_TYPES, event.type, 'singleInstance'),
    seriesMasterId: nonEmpty(event.seriesMasterId),
    bodyPreview: nonEmpty(event.bodyPreview),
    webLink: nonEmpty(event.webLink),
  };
}

// ------------------------------------------------------------------------------------------- find_meeting_times

export interface FindMeetingTimesInput {
  attendees: string[];
  durationMinutes: number;
  start?: string;
  end?: string;
  timeZone?: string;
  maxCandidates?: number;
}

/** Suggested times when the person and the attendees are free, most attendees free first. Changes nothing. */
export async function findMeetingTimesInForm(client: GraphClient, input: FindMeetingTimesInput): Promise<MeetingTimes> {
  const zone = answerZone(input.timeZone);
  // The window is sent as Graph takes it: the local times in the zone asked for (any zone Graph knows).
  const requestZone = input.timeZone ?? 'UTC';
  for (const value of [input.start, input.end]) if (value !== undefined && !ISO_INPUT.test(value)) throw new RefusedError('invalid_value');
  const timeConstraint =
    input.start && input.end
      ? { timeslots: [{ start: { dateTime: input.start, timeZone: requestZone }, end: { dateTime: input.end, timeZone: requestZone } }] }
      : undefined;
  const durationMinutes = Math.round(input.durationMinutes);
  const data = (await client.request<Record<string, unknown>>({
    method: 'POST',
    path: '/me/findMeetingTimes',
    body: {
      attendees: input.attendees.map(address => ({ type: 'required', emailAddress: { address } })),
      meetingDuration: `PT${durationMinutes}M`,
      ...(timeConstraint ? { timeConstraint } : {}),
      ...(input.maxCandidates !== undefined ? { maxCandidates: input.maxCandidates } : {}),
      returnSuggestionReasons: true,
    },
    headers: preferZone(zone),
  })).data;

  // The window's offset is known when the input gave it, or when the zone asked for is the answer's zone.
  const windowZone = input.timeZone === undefined ? 'UTC' : zone === input.timeZone ? zone : undefined;
  const windowAt = (value: string) =>
    value.length > 10 && HAS_OFFSET.test(value) ? Date.parse(value) : windowZone ? wallToInstant(value, windowZone) : undefined;
  const fromAt = input.start && input.end ? windowAt(input.start) : undefined;
  const toAt = input.start && input.end ? windowAt(input.end) : undefined;

  let complete = true;
  const suggestions: MeetingTimes['suggestions'] = [];
  if (!Array.isArray(record(data)?.meetingTimeSuggestions)) complete = false;
  for (const entry of Array.isArray(record(data)?.meetingTimeSuggestions) ? (record(data)!.meetingTimeSuggestions as unknown[]) : []) {
    const suggestion = record(entry);
    const slot = record(suggestion?.meetingTimeSlot);
    const startAt = graphInstant(slot?.start, zone);
    const endAt = graphInstant(slot?.end, zone);
    if (!suggestion || startAt === undefined || endAt === undefined) {
      complete = false;
      continue;
    }
    const attendees = (Array.isArray(suggestion.attendeeAvailability) ? suggestion.attendeeAvailability : []).map(item => {
      const availability = record(item);
      const attendee = record(availability?.attendee);
      return {
        ...personOf(attendee?.emailAddress),
        type: oneOf(ATTENDEE_TYPES, attendee?.type, 'required'),
        availability: oneOf(AVAILABILITY, availability?.availability, 'unknown'),
      };
    });
    const confidence = typeof suggestion.confidence === 'number' && Number.isFinite(suggestion.confidence) ? Math.min(100, Math.max(0, suggestion.confidence)) : null;
    suggestions.push({
      start: formatInZone(startAt, zone),
      end: formatInZone(endAt, zone),
      confidence,
      organizerAvailability: oneOf(AVAILABILITY, suggestion.organizerAvailability, 'unknown'),
      availableCount: attendees.filter(attendee => attendee.availability === 'free').length,
      attendeeCount: attendees.length,
      attendees,
      locations: (Array.isArray(suggestion.locations) ? suggestion.locations : [])
        .map(location => nonEmpty(record(location)?.displayName))
        .filter((name): name is string => name !== null),
      reason: nonEmpty(suggestion.suggestionReason),
    });
  }
  suggestions.sort(
    (a, b) => b.availableCount - a.availableCount || (b.confidence ?? -1) - (a.confidence ?? -1) || Date.parse(a.start) - Date.parse(b.start),
  );
  // As many as were asked for: there may be more free times.
  if (input.maxCandidates !== undefined && suggestions.length >= input.maxCandidates) complete = false;
  const reason = nonEmpty(record(data)?.emptySuggestionsReason);
  return {
    period: fromAt !== undefined && toAt !== undefined && Number.isFinite(fromAt) && Number.isFinite(toAt) ? { from: formatInZone(fromAt, zone), to: formatInZone(toAt, zone) } : null,
    timeZone: zone,
    durationMinutes,
    complete,
    total: suggestions.length,
    emptySuggestionsReason: reason === null ? null : oneOf(EMPTY_REASONS, reason, 'unknown'),
    suggestions,
  };
}

// ------------------------------------------------------------------------------------------------------- helpers

function record(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? (value as Record<string, unknown>) : undefined;
}

function nonEmpty(value: unknown): string | null {
  return typeof value === 'string' && value.trim() !== '' ? value : null;
}

function personOf(value: unknown): { name: string | null; address: string | null } {
  const email = record(value);
  return { name: nonEmpty(email?.name), address: nonEmpty(email?.address) };
}

function oneOf<const T extends readonly string[]>(codes: T, value: unknown, fallback: T[number]): T[number] {
  return typeof value === 'string' && (codes as readonly string[]).includes(value) ? (value as T[number]) : fallback;
}

/**
 * A form as the JSON Schema a gateway catalog carries (an object root). `format` is dropped: validators such as Ajv
 * reject unknown formats in strict mode, and zod checks the values before an answer is sent.
 */
export function outputJsonSchema(schema: z.ZodObject): Record<string, unknown> {
  const { $schema: _ignored, ...json } = z.toJSONSchema(schema, {
    io: 'output',
    override: ctx => {
      delete (ctx.jsonSchema as Record<string, unknown>).format;
    },
  }) as Record<string, unknown>;
  return json;
}
