/**
 * Changes in batch (src/batch.ts) through Microsoft Graph's JSON batching (`POST /$batch`): many rows in one tool call,
 * up to 20 requests per batch request, each with its own status in the answer.
 *
 * Every row is checked twice before it is written, exactly as its single tool checks it:
 *
 * 1. `check` (no request): the form of the row, and rows that repeat each other. One bad row and nothing is sent.
 * 2. The row's own lookups, just before its chunk is sent: the privileged-target guard for a user or a group (every
 *    change to an existing user or a group membership), an existing login name, the licence and its free seats, the
 *    checks of a move. A row refused here is `failed` (nothing was written for it); the others are sent.
 *
 * Then the writes of a chunk go in one `$batch` request, and each sub-response decides its row: a 2xx is `ok`, a refused
 * 4xx other than 408 is `failed`, anything else (a 408, a 5xx, no sub-response for the row) is `unknown`. No row's
 * request depends on another's, so Graph may run them in any order.
 *
 * The reasons are our own fixed texts, never Microsoft Graph's text or the input: a host shows them as they are.
 */
import {
  BatchRowNotSentError,
  BatchRowWriteError,
  errorStatus,
  MAX_BATCH_ITEMS,
  notSentAfter,
  rowOutcomeOfError,
  rowWrite,
  runBatch,
  type BatchOutcome,
  type BatchRowAnswer,
} from '../batch.js';
import type { GatewayJsonObject } from '../gateway.js';
import type { GraphClient } from './client.js';
import { resolveSkuId, type SubscribedSku } from './licenses.js';
import {
  defaultMailNickname,
  generateTempPassword,
  getUserUsageLocation,
  isDirectMember,
  listSubscribedSkus,
  UPDATE_USER_FIELDS,
  upnExists,
  type UpdateUserInput,
} from './operations.js';
import { assertSafePathParam, pathSegment } from './path.js';
import { eventRequest, markFields, newMoveLookups, prepareMove, RefusedError, REFUSAL_TEXT, type EventInput } from './personal.js';
import { assertGroupNotProtected, assertUserNotPrivileged, ProtectedTargetError, type ProtectionPolicy } from './protection.js';

/** Requests per `$batch` request: Microsoft Graph's own limit. */
export const GRAPH_BATCH_LIMIT = 20;

/**
 * Requests per `$batch` request against the person's own mailbox or calendar. Exchange runs at most four requests to
 * one mailbox at a time and answers the rest with 429, so a chunk never holds more.
 */
export const MAILBOX_BATCH_LIMIT = 4;

/** Rows whose lookups run at the same time before a chunk is sent. */
const LOOKUP_CONCURRENCY = 4;

const NO_ROW_OUTCOME = "Microsoft Graph's answer did not give this row's outcome; it may have been carried out.";

/** One row's write, as a request inside `$batch`. */
interface SubRequest {
  method: 'POST' | 'PATCH' | 'DELETE';
  /** The request's path under the Graph version, starting with "/". */
  url: string;
  body?: unknown;
  /** What an `ok` row answers, from the sub-response's body. */
  result: (body: unknown) => unknown;
  /** The row's outcome from its sub-response, when the default (2xx ok, refused 4xx failed, else unknown) is not it. */
  answer?: (status: number, body: unknown) => BatchRowAnswer | Promise<BatchRowAnswer>;
  /**
   * Called once when the row's write certainly did not happen (not sent, or refused): what its lookups held for it is
   * given back (a licence seat). Returns a sentence added to the reason, or undefined.
   */
  notCarriedOut?: () => string | undefined;
}

/** HTTP statuses after which nothing more is sent (as in src/batch.ts): the key, its rights or the rate limit. */
const STOP_STATUSES: ReadonlySet<number> = new Set([401, 403, 429]);

/** Our text for an error that ended a row. Fixed texts only: never Microsoft Graph's text, never the input. */
export function describeBatchError(error: unknown): string {
  if (error instanceof RefusedError) return REFUSAL_TEXT[error.code];
  if (error instanceof BatchRowNotSentError) return error.message;
  if (error instanceof ProtectedTargetError) {
    // The guard's own message names the target; only its kind is passed on.
    if (error.status !== undefined || /^Refusing: could not (verify|resolve)/.test(error.message)) {
      const answered = error.status === undefined ? '' : ` (Microsoft Graph answered HTTP ${error.status})`;
      return `Refused: the target is protected, or whether it is could not be verified${answered}. Nothing was sent for it.`;
    }
    return 'Refused: the target is protected (an administrator, a member of a role-assignable group, a role-assignable group, or listed as protected).';
  }
  const status = errorStatus(error);
  if (status !== undefined) return `Microsoft Graph request failed with HTTP ${status}.`;
  return 'The Microsoft 365 call could not be completed.';
}

/** A row's outcome from its sub-response: 2xx ok, a refused 4xx (not 408) failed, anything else unknown. */
function subAnswer(status: number, body: unknown, result: (body: unknown) => unknown): BatchRowAnswer {
  if (status >= 200 && status < 300) return { status: 'ok', result: result(body) };
  if (status >= 400 && status < 500 && status !== 408) {
    return { status: 'failed', reason: `Microsoft Graph refused the row with HTTP ${status}.`, httpStatus: status };
  }
  return { status: 'unknown', reason: `Microsoft Graph answered the row with HTTP ${status}; it may have been carried out.`, httpStatus: status };
}

/**
 * A row that ended before its write was sent. `failed`: nothing was written, unless the error came from a write made
 * during the lookups (wrapped in rowWrite), which tells its own outcome. The HTTP status stays, so a 401, 403 or 429
 * stops the chunks after it.
 */
function lookupOutcome(error: unknown): BatchRowAnswer {
  if (error instanceof BatchRowWriteError) return rowOutcomeOfError(error, describeBatchError);
  const httpStatus = errorStatus(error);
  return { status: 'failed', reason: describeBatchError(error), ...(httpStatus === undefined ? {} : { httpStatus }) };
}

async function eachLimited<T>(values: readonly T[], limit: number, run: (value: T, index: number) => Promise<void>): Promise<void> {
  let next = 0;
  const worker = async () => {
    while (next < values.length) {
      const index = next++;
      await run(values[index] as T, index);
    }
  };
  await Promise.all(Array.from({ length: Math.min(limit, values.length) }, worker));
}

/**
 * One chunk: each row's lookups (`prepare`, a few at a time), then the writes of the rows that passed in one `$batch`
 * request, and one answer per row, in the order of `rows`.
 */
async function sendChunk<I>(
  client: GraphClient,
  rows: readonly I[],
  prepare: (row: I, stopped: () => number | undefined) => Promise<SubRequest>,
): Promise<BatchRowAnswer[]> {
  const answers: BatchRowAnswer[] = new Array(rows.length);
  const pending: Array<{ offset: number; request: SubRequest }> = [];
  /** A failed answer for a row whose write did not happen, with what its lookups gave back. */
  const notCarriedOut = (request: SubRequest, answer: BatchRowAnswer): BatchRowAnswer => {
    if (answer.status !== 'failed') return answer;
    const note = request.notCarriedOut?.();
    return note ? { ...answer, reason: `${answer.reason} ${note}` } : answer;
  };
  // A 401, 403 or 429 to a row's lookups (or to a write among them) stops the chunk: no more lookups, and no batch.
  let stoppedBy: number | undefined;
  await eachLimited(rows, LOOKUP_CONCURRENCY, async (row, offset) => {
    if (stoppedBy !== undefined) {
      answers[offset] = { status: 'failed', reason: notSentAfter(stoppedBy) };
      return;
    }
    try {
      pending.push({ offset, request: await prepare(row, () => stoppedBy) });
    } catch (error) {
      const answer = lookupOutcome(error);
      answers[offset] = answer;
      if (stoppedBy === undefined && answer.status !== 'ok' && answer.httpStatus !== undefined && STOP_STATUSES.has(answer.httpStatus)) {
        stoppedBy = answer.httpStatus;
      }
    }
  });
  if (stoppedBy !== undefined) {
    // Rows that passed their lookups before the stop are not sent either.
    for (const { offset, request } of pending) {
      answers[offset] = notCarriedOut(request, { status: 'failed', reason: notSentAfter(stoppedBy) });
    }
    return answers;
  }
  if (pending.length === 0) return answers;
  pending.sort((a, b) => a.offset - b.offset);

  let data: unknown;
  try {
    data = (
      await rowWrite(
        client.post('/$batch', {
          requests: pending.map(({ request }, k) => ({
            id: String(k + 1),
            method: request.method,
            url: request.url,
            ...(request.body === undefined ? {} : { body: request.body, headers: { 'Content-Type': 'application/json' } }),
          })),
        }),
      )
    ).data;
  } catch (error) {
    // The batch request itself was answered with an error: refused (4xx) or unknown, for every row in it.
    const answer = rowOutcomeOfError(error, describeBatchError);
    for (const { offset, request } of pending) answers[offset] = notCarriedOut(request, answer);
    return answers;
  }

  const responses = (data as { responses?: unknown } | null)?.responses;
  const byId = new Map<string, { status?: unknown; body?: unknown }>();
  if (Array.isArray(responses)) {
    for (const response of responses) {
      if (typeof response === 'object' && response !== null && typeof (response as { id?: unknown }).id === 'string') {
        byId.set((response as { id: string }).id, response as { status?: unknown; body?: unknown });
      }
    }
  }
  await Promise.all(
    pending.map(async ({ offset, request }, k) => {
      const response = byId.get(String(k + 1));
      const status = response?.status;
      if (typeof status !== 'number' || !Number.isInteger(status) || status < 100 || status > 599) {
        answers[offset] = { status: 'unknown', reason: NO_ROW_OUTCOME };
        return;
      }
      try {
        answers[offset] = notCarriedOut(
          request,
          request.answer ? await request.answer(status, response?.body) : subAnswer(status, response?.body, request.result),
        );
      } catch {
        answers[offset] = { status: 'unknown', reason: NO_ROW_OUTCOME, httpStatus: status };
      }
    }),
  );
  return answers;
}

/** Runs a batch through `$batch`: check every row, then send the chunks. */
function runGraphBatch<I>(
  client: GraphClient,
  rows: readonly I[],
  options: { check: (row: I, index: number) => string | undefined; prepare: (row: I, stopped: () => number | undefined) => Promise<SubRequest>; chunkSize: number },
): Promise<BatchOutcome> {
  return runBatch(rows, {
    check: options.check,
    sendAll: chunk => sendChunk(client, chunk, options.prepare),
    chunkSize: options.chunkSize,
    describeError: describeBatchError,
  });
}

// ------------------------------------------------------------------------------------------------------------- checks

const COUNTRY = /^[A-Za-z]{2}$/;

/** Why an id that goes into a path cannot be used, or undefined. */
function badId(value: string | undefined, what: string): string | undefined {
  if (value === undefined || value === '') return `${what} is missing`;
  try {
    assertSafePathParam(value, what);
    return undefined;
  } catch {
    return `${what} is not a valid id`;
  }
}

/** Why a row repeats an earlier one (by `key`), or undefined. */
function repeats<I>(rows: readonly I[], key: (row: I) => string, what: string) {
  const first = new Map<string, number>();
  rows.forEach((row, index) => {
    const value = key(row);
    if (!first.has(value)) first.set(value, index);
  });
  return (row: I, index: number) => (first.get(key(row)) !== index ? `the same ${what} as an earlier row` : undefined);
}

/** The first problem of a row, of those given. */
function firstProblem(...problems: Array<string | undefined>): string | undefined {
  return problems.find(problem => problem !== undefined);
}

/** A lookup shared by the rows of one call, made once: a user's or a group's guard, the tenant's licences. */
function memo<T>(make: (key: string) => Promise<T>): (key: string) => Promise<T> {
  const found = new Map<string, Promise<T>>();
  return key => {
    let value = found.get(key);
    if (!value) {
      value = make(key);
      // Each row awaits it; a failure is the row's, never an unhandled rejection.
      value.catch(() => undefined);
      found.set(key, value);
    }
    return value;
  };
}

// --------------------------------------------------------------------------------------------------- directory tools

export interface CreateUserRow {
  displayName?: string;
  userPrincipalName?: string;
  mailNickname?: string;
  password?: string;
  usageLocation?: string;
  accountEnabled?: boolean;
  forceChangePasswordNextSignIn?: boolean;
}

/** create_users: new accounts, each with a temporary password. A login name that exists already is not sent. */
export function createUsers(client: GraphClient, rows: readonly CreateUserRow[]): Promise<BatchOutcome> {
  const sameUpn = repeats(rows, row => (row.userPrincipalName ?? '').toLowerCase(), 'userPrincipalName');
  return runGraphBatch(client, rows, {
    check: (row, index) =>
      firstProblem(
        row.displayName ? undefined : 'displayName is missing',
        badId(row.userPrincipalName, 'userPrincipalName'),
        row.userPrincipalName && !/^[^@\s]+@[^@\s]+$/.test(row.userPrincipalName) ? 'userPrincipalName is not a login name (name@domain)' : undefined,
        row.usageLocation !== undefined && !COUNTRY.test(row.usageLocation) ? 'usageLocation is not a two-letter country code' : undefined,
        row.password !== undefined && row.password.length < 8 ? 'password is shorter than 8 characters' : undefined,
        sameUpn(row, index),
      ),
    chunkSize: GRAPH_BATCH_LIMIT,
    prepare: async row => {
      const userPrincipalName = row.userPrincipalName as string;
      if (await upnExists(client, userPrincipalName)) {
        throw new BatchRowNotSentError('Not sent: a user with this userPrincipalName already exists.');
      }
      const generatedPassword = !row.password;
      const password = row.password ?? generateTempPassword();
      return {
        method: 'POST',
        url: '/users',
        body: {
          accountEnabled: row.accountEnabled ?? true,
          displayName: row.displayName,
          mailNickname: row.mailNickname || defaultMailNickname(userPrincipalName),
          userPrincipalName,
          passwordProfile: { password, forceChangePasswordNextSignIn: row.forceChangePasswordNextSignIn ?? true },
          ...(row.usageLocation ? { usageLocation: row.usageLocation } : {}),
        },
        result: body => {
          const created = (body ?? {}) as { id?: unknown; userPrincipalName?: unknown; displayName?: unknown };
          return {
            id: created.id,
            userPrincipalName: created.userPrincipalName ?? userPrincipalName,
            displayName: created.displayName ?? row.displayName,
            ...(row.usageLocation ? { usageLocation: row.usageLocation } : {}),
            temporaryPassword: password,
            generatedPassword,
          };
        },
      };
    },
  });
}

export type UpdateUserRow = UpdateUserInput & { user?: string };

/** update_users: the same fields as update_user, on many users. Each user passes the privileged-target guard first. */
export function updateUsers(client: GraphClient, rows: readonly UpdateUserRow[], policy: ProtectionPolicy): Promise<BatchOutcome> {
  const fieldsOf = (row: UpdateUserRow) => {
    const body: Record<string, unknown> = {};
    for (const key of UPDATE_USER_FIELDS) if (row[key] !== undefined) body[key] = row[key];
    return body;
  };
  const sameUser = repeats(rows, row => (row.user ?? '').toLowerCase(), 'user');
  const guard = memo(user => assertUserNotPrivileged(client, user, policy));
  return runGraphBatch(client, rows, {
    check: (row, index) =>
      firstProblem(
        badId(row.user, 'user'),
        Object.keys(fieldsOf(row)).length === 0 ? 'no field to change' : undefined,
        row.usageLocation !== undefined && !COUNTRY.test(row.usageLocation) ? 'usageLocation is not a two-letter country code' : undefined,
        sameUser(row, index),
      ),
    chunkSize: GRAPH_BATCH_LIMIT,
    prepare: async row => {
      const objectId = await guard((row.user as string).trim());
      const body = fieldsOf(row);
      return {
        method: 'PATCH',
        url: `/users/${pathSegment(objectId, 'userId')}`,
        body,
        result: () => ({ user: row.user, updated: Object.keys(body) }),
      };
    },
  });
}

export interface AssignLicenseRow {
  user?: string;
  license?: string;
  usageLocation?: string;
  disabledPlans?: string[];
}

/**
 * assign_licenses: one licence per row, as assign_license: the user passes the guard, the licence must be one the
 * tenant has with a free seat (counted across the call), and the user needs a usage location (set first when given).
 */
export function assignLicenses(client: GraphClient, rows: readonly AssignLicenseRow[], policy: ProtectionPolicy): Promise<BatchOutcome> {
  const samePair = repeats(rows, row => `${(row.user ?? '').toLowerCase()}\n${(row.license ?? '').toLowerCase()}`, 'user and license');
  const guard = memo(user => assertUserNotPrivileged(client, user, policy));
  const skus = memo<SubscribedSku[]>(() => listSubscribedSkus(client));
  const reserved = new Map<string, number>();
  return runGraphBatch(client, rows, {
    check: (row, index) =>
      firstProblem(
        badId(row.user, 'user'),
        row.license ? undefined : 'license is missing',
        row.usageLocation !== undefined && !COUNTRY.test(row.usageLocation) ? 'usageLocation is not a two-letter country code' : undefined,
        samePair(row, index),
      ),
    chunkSize: GRAPH_BATCH_LIMIT,
    prepare: async (row, stopped) => {
      const objectId = await guard((row.user as string).trim());
      const resolved = resolveSkuId(await skus('all'), row.license as string);
      if (!resolved) throw new BatchRowNotSentError('Not sent: the license is not one the tenant subscribes to (see list_subscribed_skus).');
      const taken = reserved.get(resolved.skuId) ?? 0;
      if (resolved.available - taken <= 0) throw new BatchRowNotSentError('Not sent: no free seats are left for the license.');
      // The seat is held for this row from here; a row stopped before its write gives it back.
      reserved.set(resolved.skuId, taken + 1);
      // The usage location last: it is the only write before the row's own, and nothing after it can stop the row.
      let usageLocation = row.usageLocation;
      const setUsageLocation = usageLocation !== undefined;
      try {
        if (usageLocation) {
          // A stop in another row of the chunk (401, 403, 429) while this row was checked: no write of its own either.
          const stop = stopped();
          if (stop !== undefined) throw new BatchRowNotSentError(notSentAfter(stop));
          await rowWrite(client.patch(`/users/${pathSegment(objectId, 'userId')}`, { usageLocation }));
        } else {
          usageLocation = await getUserUsageLocation(client, objectId);
          if (!usageLocation) throw new BatchRowNotSentError('Not sent: the user has no usage location; give usageLocation in the row.');
        }
      } catch (error) {
        reserved.set(resolved.skuId, (reserved.get(resolved.skuId) ?? 1) - 1);
        throw error;
      }
      const result = () => ({ user: row.user, license: resolved.skuPartNumber, skuId: resolved.skuId, usageLocation });
      return {
        method: 'POST',
        url: `/users/${pathSegment(objectId, 'userId')}/assignLicense`,
        body: { addLicenses: [{ skuId: resolved.skuId, disabledPlans: row.disabledPlans ?? [] }], removeLicenses: [] },
        result,
        notCarriedOut: () => {
          // The licence was not assigned: its seat is free again for a later row of the call.
          reserved.set(resolved.skuId, (reserved.get(resolved.skuId) ?? 1) - 1);
          return setUsageLocation ? "The user's usage location was set before." : undefined;
        },
      };
    },
  });
}

export interface GroupMemberRow {
  groupId?: string;
  userId?: string;
}

const ALREADY_MEMBER = /already exist|already a member|added object references already exist/i;

function errorMessageOf(body: unknown): string {
  const message = (body as { error?: { message?: unknown } } | null | undefined)?.error?.message;
  return typeof message === 'string' ? message : '';
}

function groupMemberRows(client: GraphClient, rows: readonly GroupMemberRow[], policy: ProtectionPolicy) {
  const samePair = repeats(rows, row => `${(row.groupId ?? '').toLowerCase()}\n${(row.userId ?? '').toLowerCase()}`, 'group and user');
  const groupGuard = memo(group => assertGroupNotProtected(client, group, policy));
  const userGuard = memo(user => assertUserNotPrivileged(client, user, policy));
  return {
    check: (row: GroupMemberRow, index: number) => firstProblem(badId(row.groupId, 'groupId'), badId(row.userId, 'userId'), samePair(row, index)),
    /** The group and the user as their guards found them, by object id. */
    targets: async (row: GroupMemberRow) => {
      const groupObjectId = await groupGuard((row.groupId as string).trim());
      const userObjectId = await userGuard((row.userId as string).trim());
      return { groupObjectId, userObjectId };
    },
  };
}

/** add_group_members: users into groups, as add_group_member: the group and the user pass their guards first. */
export function addGroupMembers(client: GraphClient, rows: readonly GroupMemberRow[], policy: ProtectionPolicy): Promise<BatchOutcome> {
  const members = groupMemberRows(client, rows, policy);
  return runGraphBatch(client, rows, {
    check: members.check,
    chunkSize: GRAPH_BATCH_LIMIT,
    prepare: async row => {
      const { groupObjectId, userObjectId } = await members.targets(row);
      const result = (alreadyMember: boolean) => () => ({ groupId: row.groupId, userId: row.userId, added: !alreadyMember, alreadyMember });
      return {
        method: 'POST',
        url: `/groups/${pathSegment(groupObjectId, 'groupId')}/members/$ref`,
        body: { '@odata.id': client.directoryObjectUrl(userObjectId) },
        result: result(false),
        answer: (status, body) =>
          status === 400 && ALREADY_MEMBER.test(errorMessageOf(body)) ? { status: 'ok', result: result(true)() } : subAnswer(status, body, result(false)),
      };
    },
  });
}

/**
 * remove_group_members: users out of groups, as remove_group_member. A 404 counts as already removed only when the
 * group's own member list shows the user is not in it; otherwise the row failed.
 */
export function removeGroupMembers(client: GraphClient, rows: readonly GroupMemberRow[], policy: ProtectionPolicy): Promise<BatchOutcome> {
  const members = groupMemberRows(client, rows, policy);
  return runGraphBatch(client, rows, {
    check: members.check,
    chunkSize: GRAPH_BATCH_LIMIT,
    prepare: async row => {
      const { groupObjectId, userObjectId } = await members.targets(row);
      const result = (alreadyAbsent: boolean) => () => ({ groupId: row.groupId, userId: row.userId, removed: !alreadyAbsent, alreadyAbsent });
      return {
        method: 'DELETE',
        url: `/groups/${pathSegment(groupObjectId, 'groupId')}/members/${pathSegment(userObjectId, 'userId')}/$ref`,
        result: result(false),
        answer: async (status, body) => {
          const answer = subAnswer(status, body, result(false));
          if (status !== 404) return answer;
          // The write was refused, so nothing was removed by it; only whether the user was a member at all is open.
          const member = await isDirectMember(client, groupObjectId, userObjectId).catch(() => true);
          return member ? answer : { status: 'ok', result: result(true)() };
        },
      };
    },
  });
}

// ---------------------------------------------------------------------------------------------- the person's own data

export interface MoveMessageRow {
  messageId?: string;
  destination?: string;
}

/** move_messages: messages to other folders, with every check of move_message, each just before its chunk is sent. */
export function moveMessages(client: GraphClient, rows: readonly MoveMessageRow[]): Promise<BatchOutcome> {
  const sameMessage = repeats(rows, row => row.messageId ?? '', 'messageId');
  const lookups = newMoveLookups();
  return runGraphBatch(client, rows, {
    check: (row, index) =>
      firstProblem(
        badId(row.messageId, 'messageId'),
        badId(row.destination, 'destination'),
        row.destination && /^recoverableitems/i.test(row.destination.trim()) ? REFUSAL_TEXT.recoverable_items : undefined,
        sameMessage(row, index),
      ),
    chunkSize: MAILBOX_BATCH_LIMIT,
    prepare: async row => {
      const move = await prepareMove(client, row.messageId as string, row.destination as string, lookups);
      return {
        method: 'POST',
        url: move.path,
        body: move.body,
        result: body => {
          const moved = (body ?? {}) as { id?: unknown; parentFolderId?: unknown };
          return { messageId: row.messageId, id: moved.id, parentFolderId: moved.parentFolderId };
        },
      };
    },
  });
}

export interface MarkMessageRow {
  messageId?: string;
  isRead?: boolean;
  flag?: string;
  categories?: string[];
}

/** The refusal text of a RefusedError thrown by `make`, or undefined when it does not throw. */
function refusalOf(make: () => unknown): string | undefined {
  try {
    make();
    return undefined;
  } catch (error) {
    return error instanceof RefusedError ? REFUSAL_TEXT[error.code] : 'a value is not one the tool takes';
  }
}

/** mark_messages: read or unread, flag, categories on many messages, as mark_message. */
export function markMessages(client: GraphClient, rows: readonly MarkMessageRow[]): Promise<BatchOutcome> {
  const sameMessage = repeats(rows, row => row.messageId ?? '', 'messageId');
  return runGraphBatch(client, rows, {
    check: (row, index) => firstProblem(badId(row.messageId, 'messageId'), refusalOf(() => markFields(row)), sameMessage(row, index)),
    chunkSize: MAILBOX_BATCH_LIMIT,
    prepare: async row => ({
      method: 'PATCH',
      url: `/me/messages/${pathSegment(row.messageId as string, 'messageId')}`,
      body: markFields(row),
      result: () => ({ messageId: row.messageId }),
    }),
  });
}

export type CreateEventRow = EventInput & { calendarId?: string };

/** create_events: new events in the person's calendar, as create_event. With attendees, each sends invitations at once. */
export function createEvents(client: GraphClient, rows: readonly CreateEventRow[]): Promise<BatchOutcome> {
  return runGraphBatch(client, rows, {
    check: row =>
      firstProblem(
        row.calendarId === undefined ? undefined : badId(row.calendarId, 'calendarId'),
        refusalOf(() => eventRequest(row)),
      ),
    chunkSize: MAILBOX_BATCH_LIMIT,
    prepare: async row => {
      const request = eventRequest(row);
      return {
        method: 'POST',
        url: request.path,
        body: request.body,
        result: body => {
          const created = (body ?? {}) as { id?: unknown; webLink?: unknown };
          return { id: created.id, webLink: created.webLink };
        },
      };
    },
  });
}

// --------------------------------------------------------------------------------------------------- gateway schemas

/** The input schema of a batch tool in the gateway: `items`, 1 to `maxItems` rows of `row`. */
export function batchInputSchema(row: GatewayJsonObject, maxItems: number = MAX_BATCH_ITEMS): GatewayJsonObject {
  return {
    type: 'object',
    required: ['items'],
    properties: {
      items: {
        type: 'array',
        minItems: 1,
        maxItems,
        items: row,
        description: `The rows, 1 to ${maxItems} per call. Every row is checked before anything is sent, and the answer has one outcome per row (ok, failed or unknown), by its index.`,
      },
    },
    additionalProperties: false,
  };
}
