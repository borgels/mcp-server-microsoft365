import { describe, expect, it } from 'vitest';
import {
  BATCH_RESULT_WITHHELD,
  MAX_BATCH_ITEMS,
  createMicrosoft365Gateway,
  microsoft365GatewayTools,
  microsoft365ToolCatalog,
  type GatewayJsonObject,
} from '../src/gateway.js';
import { batchedRequests, withGraphBatch } from './graph-batch.js';

const BASE = 'https://graph.example.test/v1.0';
const PERMISSIVE = { allowPasswordReset: false, allowTap: false, protectedUsers: [], protectedGroups: [] };

type Answer = { total: number; ok: number; failed: number; unknown: number; items: Array<{ index: number; status: string; reason?: string; httpStatus?: number; result?: Record<string, unknown> }> };

/** An ordinary directory and mailbox: every guard lookup passes, every write succeeds. */
function ordinary(req: Request): Response {
  const url = new URL(req.url);
  const path = url.pathname.replace(/^\/v1\.0/, '');
  if (req.method === 'GET') {
    if (path.endsWith('/transitiveMemberOf') || path === '/roleManagement/directory/roleAssignments') return Response.json({ value: [] });
    if (path === '/subscribedSkus') return Response.json({ value: [{ skuId: 'sku-e3', skuPartNumber: 'SPE_E3', prepaidUnits: { enabled: 5 }, consumedUnits: 3 }] });
    if (path.startsWith('/groups/') && path.endsWith('/members')) return Response.json({ value: [] });
    if (path.startsWith('/groups/')) return Response.json({ id: decodeURIComponent(path.split('/')[2]!), isAssignableToRole: false });
    if (path.startsWith('/users/') && decodeURIComponent(path).includes('new')) return Response.json({ error: { code: 'Request_ResourceNotFound' } }, { status: 404 });
    if (path.startsWith('/users/')) return Response.json({ id: decodeURIComponent(path.split('/')[2]!), userPrincipalName: 'x@example.com', usageLocation: 'DK' });
    if (path === '/me') return Response.json({ id: 'me-1', mail: 'person@example.com', userPrincipalName: 'person@example.com' });
    if (path.startsWith('/me/mailFolders/')) return Response.json({ id: `folder-${path.split('/').pop()}` });
    if (path.startsWith('/me/messages/')) {
      const id = path.split('/').pop()!;
      return Response.json(
        id.startsWith('sent')
          ? { id, isDraft: false, parentFolderId: 'folder-inbox', from: { emailAddress: { address: 'person@example.com' } } }
          : { id, isDraft: false, parentFolderId: 'folder-inbox', from: { emailAddress: { address: 'kunde@example.net' } } },
      );
    }
    return Response.json({ value: [] });
  }
  if (req.method === 'POST' && path === '/users') return Response.json({ id: 'new-id', userPrincipalName: 'new@example.com', displayName: 'Ny' }, { status: 201 });
  if (req.method === 'POST' && path.endsWith('/move')) return Response.json({ id: `${path.split('/')[3]}-moved`, parentFolderId: 'folder-archive' }, { status: 201 });
  if (req.method === 'POST' && path.endsWith('/events')) return Response.json({ id: 'ev-1', webLink: 'https://outlook.example.test/ev-1' }, { status: 201 });
  return new Response(null, { status: 204 });
}

function gateway(
  options: {
    answer?: (req: Request) => Response | Promise<Response>;
    alter?: (responses: Array<{ id: string; status: number; body: unknown }>) => unknown;
    batchStatus?: number;
  } = {},
) {
  const requests: Request[] = [];
  const sub: Request[] = [];
  const answer = options.answer ?? ordinary;
  const instance = createMicrosoft365Gateway({
    accessToken: 'graph-token',
    baseUrl: BASE,
    protection: PERMISSIVE,
    fetchImpl: async (input, init) => {
      const req = new Request(input, init);
      requests.push(req);
      if (options.batchStatus && new URL(req.url).pathname.endsWith('/$batch')) {
        return Response.json({ error: { code: 'x', message: 'Graph text that is not passed on' } }, { status: options.batchStatus });
      }
      return withGraphBatch(answer, sub, options.alter)(req);
    },
  });
  const batches = () => requests.filter(r => new URL(r.url).pathname.endsWith('/$batch'));
  const writes = () => requests.filter(r => r.method !== 'GET');
  return { gateway: instance, requests, sub, batches, writes };
}

const answerOf = (result: { structuredContent?: unknown }) => result.structuredContent as Answer;

describe('the batch tools in the catalog', () => {
  const batchEntries = microsoft365ToolCatalog.filter(entry => entry.batch);
  const singleOf: Record<string, string> = {
    create_users: 'create_user',
    update_users: 'update_user',
    assign_licenses: 'assign_license',
    add_group_members: 'add_group_member',
    remove_group_members: 'remove_group_member',
    move_messages: 'move_message',
    mark_messages: 'mark_message',
    create_events: 'create_event',
  };

  it('are the eight of the issue, each with its single tool', () => {
    expect(batchEntries.map(entry => entry.name).sort()).toEqual(Object.keys(singleOf).sort());
  });

  for (const [name, single] of Object.entries(singleOf)) {
    it(`${name}: maxItems is the schema's, its log fields are fields of a row, and it is classed as ${single}`, () => {
      const entry = microsoft365ToolCatalog.find(e => e.name === name)!;
      const one = microsoft365ToolCatalog.find(e => e.name === single)!;
      const items = (entry.inputSchema.properties as Record<string, { maxItems?: number; minItems?: number; items?: { properties?: object } }>).items!;
      expect(entry.batch).toEqual({ itemsField: 'items', maxItems: items.maxItems, itemLogFields: expect.any(Array) });
      expect(items.maxItems).toBe(MAX_BATCH_ITEMS);
      expect(items.minItems).toBe(1);
      const fields = Object.keys(items.items?.properties ?? {});
      for (const field of entry.batch!.itemLogFields) expect(fields, `${name}.${field}`).toContain(field);
      // Never a name, an address, a login name or free text.
      for (const field of entry.batch!.itemLogFields) {
        expect(/name|mail|subject|body|comment|location$|attendees|user|password|categories|title|department/i.test(field) && field !== 'usageLocation', `${name}.${field}`).toBe(false);
      }
      expect(entry.riskLevel).toBe(one.riskLevel);
      expect(entry.access).toBe(one.access);
      expect(entry.enabledByDefault).toBe(false);
      expect(entry.permissions).toEqual(one.permissions);
      expect(entry.upstream).toEqual(expect.arrayContaining([...one.upstream, { method: 'POST', path: '/$batch' }]));
      // The gateway definition carries the same batch entry.
      expect(microsoft365GatewayTools.find(t => t.name === name)!.batch).toEqual(entry.batch);
    });
  }
});

describe('the check before anything is sent', () => {
  it('refuses the whole call when one row is bad, names the row, and repeats none of its values', async () => {
    const { gateway: g, requests } = gateway();
    const result = await g.callTool('create_users', {
      items: [
        { displayName: 'Ny Bruger', userPrincipalName: 'new1@example.com' },
        { displayName: 'Anden', userPrincipalName: 'hemmelig-uden-domæne' },
        { displayName: 'Tredje', userPrincipalName: 'NEW1@example.com' },
      ],
    });
    expect(result.isError).toBe(true);
    const text = result.content[0]!.text;
    expect(text).toMatch(/^Nothing was sent/);
    expect(text).toContain('items[1]: userPrincipalName is not a login name');
    expect(text).toContain('items[2]: the same userPrincipalName as an earlier row');
    expect(text).not.toContain('hemmelig');
    expect(requests).toHaveLength(0);
  });

  it('refuses a row with nothing to change, a bad flag, a missing field or a recoverable items folder', async () => {
    const { gateway: g, requests } = gateway();
    expect((await g.callTool('update_users', { items: [{ user: 'u-1' }] })).content[0]!.text).toContain('items[0]: no field to change');
    expect((await g.callTool('mark_messages', { items: [{ messageId: 'm-1', flag: 'urgent' }] })).content[0]!.text).toContain('items[0]: Refused: a value');
    expect((await g.callTool('assign_licenses', { items: [{ user: 'u-1' }] })).content[0]!.text).toContain('items[0]: license is missing');
    expect((await g.callTool('move_messages', { items: [{ messageId: 'm-1', destination: 'recoverableitemsdeletions' }] })).content[0]!.text).toContain(
      'items[0]: Refused: nothing is moved into the recoverable items folders.',
    );
    expect((await g.callTool('create_events', { items: [{ subject: 'Møde', start: 'i morgen', end: '2026-12-01T10:00:00' }] })).isError).toBe(true);
    expect((await g.callTool('update_users', { items: [] })).isError).toBe(true);
    expect(requests).toHaveLength(0);
  });

  it('in host mode, refuses rows that do not fit the schema, and too many rows, before any request', async () => {
    const requests: Request[] = [];
    const host = createMicrosoft365Gateway({
      accessToken: 'host-token-0123456789abcdef',
      policy: { enableWrites: true },
      fetchImpl: async (i, init) => {
        requests.push(new Request(i, init));
        return Response.json({});
      },
    });
    const unknown = await host.callTool('update_users', { items: [{ user: 'u-1', roles: ['Global Administrator'] }] } as never);
    expect(unknown.content[0]!.text).toBe('Invalid input for update_users: a field is not in the schema.');
    const wrongType = await host.callTool('add_group_members', { items: ['u-1'] } as never);
    expect(wrongType.content[0]!.text).toBe('Invalid input for add_group_members: a field has the wrong type.');
    const missing = await host.callTool('add_group_members', { items: [{ groupId: 'g-1' }] });
    expect(missing.content[0]!.text).toBe('Invalid input for add_group_members: a required field is missing.');
    const tooMany = await host.callTool('update_users', { items: Array.from({ length: MAX_BATCH_ITEMS + 1 }, (_, i) => ({ user: `u-${i}`, department: 'Salg' })) });
    expect(tooMany.content[0]!.text).toBe('Invalid input for update_users: the number of rows is outside the range the tool takes.');
    expect((await host.callTool('update_users', { items: [] })).isError).toBe(true);
    expect(requests).toHaveLength(0);
  });
});

describe('the outcome per row from Microsoft Graph JSON batching', () => {
  it('maps each sub-response: 2xx ok, a refused 4xx failed, a 5xx or a missing answer unknown', async () => {
    const { gateway: g, sub } = gateway({
      answer: req => {
        const path = new URL(req.url).pathname;
        if (req.method === 'PATCH' && path.endsWith('/u-2')) return Response.json({ error: { code: 'Request_BadRequest', message: 'Graph text' } }, { status: 400 });
        if (req.method === 'PATCH' && path.endsWith('/u-3')) return Response.json({ error: { code: 'ServiceUnavailable' } }, { status: 503 });
        return ordinary(req);
      },
      // Graph answers in any order; the answer for u-4 is missing.
      alter: responses => ({ responses: responses.filter(r => r.id !== '4').reverse() }),
    });
    const result = await g.callTool('update_users', {
      items: ['u-1', 'u-2', 'u-3', 'u-4'].map(user => ({ user, department: 'Salg' })),
    });
    expect(result.isError).toBeFalsy();
    const answer = answerOf(result);
    expect(answer).toMatchObject({ total: 4, ok: 1, failed: 1, unknown: 2 });
    expect(answer.items.map(item => item.status)).toEqual(['ok', 'failed', 'unknown', 'unknown']);
    expect(answer.items[0]!.result).toEqual({ user: 'u-1', updated: ['department'] });
    expect(answer.items[1]).toMatchObject({ httpStatus: 400, reason: 'Microsoft Graph refused the row with HTTP 400.' });
    expect(answer.items[2]).toMatchObject({ httpStatus: 503 });
    expect(answer.items[3]!.reason).toMatch(/did not give this row's outcome; it may have been carried out/);
    expect(JSON.stringify(result)).not.toContain('Graph text');
    expect(sub).toHaveLength(4);
    // The summary says what happened to the rows, and never that nothing changed.
    const summary = result.content[0]!.text;
    expect(summary).toContain('1 of 4 rows were carried out.');
    expect(summary).toContain('2 rows may have been carried out');
    expect(summary).not.toContain('changed nothing');
  });

  it('is an error only when every row certainly failed', async () => {
    const { gateway: g } = gateway({ answer: req => (req.method === 'PATCH' ? new Response(null, { status: 404 }) : ordinary(req)) });
    const result = await g.callTool('update_users', { items: [{ user: 'u-1', department: 'Salg' }, { user: 'u-2', department: 'Salg' }] });
    expect(result.isError).toBe(true);
    expect(answerOf(result)).toMatchObject({ ok: 0, failed: 2, unknown: 0 });
    expect(result.content[0]!.text).toContain('changed nothing');
  });

  it('a batch request answered with a 5xx leaves every row in it unknown; a 4xx makes them failed', async () => {
    const unknown = gateway({ batchStatus: 503 });
    const a = answerOf(await unknown.gateway.callTool('mark_messages', { items: [{ messageId: 'm-1', isRead: true }, { messageId: 'm-2', isRead: true }] }));
    expect(a.items.map(item => item.status)).toEqual(['unknown', 'unknown']);
    const refused = gateway({ batchStatus: 400 });
    const r = await refused.gateway.callTool('mark_messages', { items: [{ messageId: 'm-1', isRead: true }] });
    expect(answerOf(r).items[0]).toMatchObject({ status: 'failed', httpStatus: 400 });
    expect(JSON.stringify(r)).not.toContain('Graph text');
  });

  it('sends no more chunks after a 429, and says why', async () => {
    const throttled = gateway({ batchStatus: 429 });
    const result = await throttled.gateway.callTool('update_users', {
      items: Array.from({ length: 45 }, (_, i) => ({ user: `u-${i}`, department: 'Salg' })),
    });
    expect(throttled.batches()).toHaveLength(1);
    const answer = answerOf(result);
    expect(answer.failed).toBe(45);
    expect(answer.items[20]!.reason).toMatch(/Not sent: an earlier row was refused with HTTP 429/);
  });
});

describe('a stop during the checks before a chunk is written', () => {
  it('sends nothing more after a 429 to a lookup: no more lookups, no writes, no batch request', async () => {
    const { gateway: g, writes, requests } = gateway({
      answer: req => {
        const path = new URL(req.url).pathname;
        if (req.method === 'GET' && path === '/v1.0/users/u-0') return Response.json({ error: { code: 'TooManyRequests' } }, { status: 429 });
        return ordinary(req);
      },
    });
    const result = await g.callTool('assign_licenses', {
      items: Array.from({ length: 25 }, (_, i) => ({ user: `u-${i}`, license: 'E3', usageLocation: 'DK' })),
    });
    const answer = answerOf(result);
    expect(answer.unknown).toBe(0);
    expect(answer.ok).toBe(0);
    expect(answer.items[0]).toMatchObject({ status: 'failed', httpStatus: 429 });
    expect(writes()).toEqual([]);
    // The lookups that had begun may finish; no new ones start after the stop.
    expect(requests.filter(r => new URL(r.url).pathname.startsWith('/v1.0/users/u-1')).length).toBeLessThan(25);
    expect(result.isError).toBe(true);
  });

  it('a row whose licence was refused gives its seat back to a later row, and says its usage location was set', async () => {
    // Two free seats; the first row's assignLicense is refused, so the third row still gets a seat.
    const { gateway: g } = gateway({
      answer: req => {
        const path = new URL(req.url).pathname;
        if (req.method === 'POST' && path === '/v1.0/users/u-1/assignLicense') return Response.json({ error: { code: 'x' } }, { status: 400 });
        return ordinary(req);
      },
    });
    const first = answerOf(await g.callTool('assign_licenses', { items: [{ user: 'u-1', license: 'E3', usageLocation: 'DK' }, { user: 'u-2', license: 'E3' }] }));
    expect(first.items[0]).toMatchObject({ status: 'failed', reason: "Microsoft Graph refused the row with HTTP 400. The user's usage location was set before." });
    expect(first.items[1]!.status).toBe('ok');
  });

  it('frees the seat of a refused row for the next chunk', async () => {
    const { gateway: g } = gateway({
      answer: req => {
        const path = new URL(req.url).pathname;
        if (req.method === 'POST' && /\/users\/u-(0|1)\/assignLicense$/.test(path)) return Response.json({ error: { code: 'x' } }, { status: 400 });
        if (req.method === 'GET' && path === '/v1.0/subscribedSkus') return Response.json({ value: [{ skuId: 'sku-e3', skuPartNumber: 'SPE_E3', prepaidUnits: { enabled: 22 }, consumedUnits: 0 }] });
        return ordinary(req);
      },
    });
    // 22 seats; 20 rows in the first chunk, two of them refused; the 2 rows of the second chunk plus 2 more fit.
    const answer = answerOf(await g.callTool('assign_licenses', { items: Array.from({ length: 24 }, (_, i) => ({ user: `u-${i}`, license: 'E3' })) }));
    expect(answer.items.slice(20).map(item => item.status)).toEqual(['ok', 'ok', 'ok', 'ok']);
  });
});

describe('chunks', () => {
  it('sends the directory writes 20 per batch request, in the order of the rows', async () => {
    const { gateway: g, batches, requests } = gateway();
    const result = await g.callTool('update_users', { items: Array.from({ length: 45 }, (_, i) => ({ user: `u-${i}`, accountEnabled: false })) });
    expect(answerOf(result)).toMatchObject({ total: 45, ok: 45 });
    expect(batches()).toHaveLength(3);
    const subs = await batchedRequests(requests);
    expect(subs.map(s => s.url)).toEqual(Array.from({ length: 45 }, (_, i) => `/users/u-${i}`));
    expect(subs.slice(0, 20).map(s => s.id)).toEqual(Array.from({ length: 20 }, (_, i) => String(i + 1)));
  });

  it('sends the writes to the mailbox four per batch request', async () => {
    const { gateway: g, batches } = gateway();
    const result = await g.callTool('mark_messages', { items: Array.from({ length: 10 }, (_, i) => ({ messageId: `m-${i}`, isRead: true })) });
    expect(answerOf(result).ok).toBe(10);
    expect(batches()).toHaveLength(3);
  });
});

describe('each batch tool does what its single tool does', () => {
  it('create_users: does not send a login name that exists, and returns each temporary password', async () => {
    const { gateway: g, sub } = gateway();
    const result = await g.callTool('create_users', {
      items: [
        { displayName: 'Ny', userPrincipalName: 'new1@example.com', usageLocation: 'DK' },
        { displayName: 'Findes', userPrincipalName: 'exists@example.com' },
      ],
    });
    const answer = answerOf(result);
    expect(answer.items[0]).toMatchObject({ status: 'ok', result: { id: 'new-id', generatedPassword: true, usageLocation: 'DK' } });
    expect(String(answer.items[0]!.result!.temporaryPassword).length).toBeGreaterThan(12);
    expect(answer.items[1]).toMatchObject({ status: 'failed', reason: 'Not sent: a user with this userPrincipalName already exists.' });
    expect(sub.map(r => `${r.method} ${new URL(r.url).pathname}`)).toEqual(['POST /v1.0/users']);
  });

  it('assign_licenses: counts the free seats across the call, and sets the usage location first when given', async () => {
    const { gateway: g, sub, requests } = gateway();
    const result = await g.callTool('assign_licenses', {
      items: [
        { user: 'u-1', license: 'E3' },
        { user: 'u-2', license: 'SPE_E3', usageLocation: 'SE' },
        { user: 'u-3', license: 'E3' },
        { user: 'u-4', license: 'E9' },
      ],
    });
    const answer = answerOf(result);
    expect(answer.items.map(item => item.status)).toEqual(['ok', 'ok', 'failed', 'failed']);
    expect(answer.items[2]!.reason).toBe('Not sent: no free seats are left for the license.');
    expect(answer.items[3]!.reason).toMatch(/not one the tenant subscribes to/);
    expect(requests.filter(r => r.method === 'PATCH').map(r => new URL(r.url).pathname)).toEqual(['/v1.0/users/u-2']);
    expect(requests.filter(r => new URL(r.url).pathname.endsWith('/subscribedSkus'))).toHaveLength(1);
    expect(sub.map(r => new URL(r.url).pathname)).toEqual(['/v1.0/users/u-1/assignLicense', '/v1.0/users/u-2/assignLicense']);
  });

  it('add_group_members: a user already in the group counts as done; the group is looked up once', async () => {
    const { gateway: g, requests } = gateway({
      answer: req =>
        req.method === 'POST' && new URL(req.url).pathname.endsWith('/members/$ref')
          ? Response.json({ error: { message: 'One or more added object references already exist for the following modified properties' } }, { status: 400 })
          : ordinary(req),
    });
    const result = await g.callTool('add_group_members', { items: [{ groupId: 'g-1', userId: 'u-1' }, { groupId: 'g-1', userId: 'u-2' }] });
    expect(answerOf(result).items.map(item => item.result)).toEqual([
      { groupId: 'g-1', userId: 'u-1', added: false, alreadyMember: true },
      { groupId: 'g-1', userId: 'u-2', added: false, alreadyMember: true },
    ]);
    expect(requests.filter(r => r.method === 'GET' && new URL(r.url).pathname === '/v1.0/groups/g-1')).toHaveLength(1);
  });

  it('remove_group_members: a 404 is done only when the member list shows the user is not in the group', async () => {
    const notMember = gateway({ answer: req => (req.method === 'DELETE' ? new Response(null, { status: 404 }) : ordinary(req)) });
    const done = answerOf(await notMember.gateway.callTool('remove_group_members', { items: [{ groupId: 'g-1', userId: 'u-1' }] }));
    expect(done.items[0]).toMatchObject({ status: 'ok', result: { removed: false, alreadyAbsent: true } });

    const stillMember = gateway({
      answer: req => {
        if (req.method === 'DELETE') return new Response(null, { status: 404 });
        if (req.method === 'GET' && new URL(req.url).pathname.endsWith('/members')) return Response.json({ value: [{ id: 'u-1' }] });
        return ordinary(req);
      },
    });
    const refused = answerOf(await stillMember.gateway.callTool('remove_group_members', { items: [{ groupId: 'g-1', userId: 'u-1' }] }));
    expect(refused.items[0]).toMatchObject({ status: 'failed', httpStatus: 404 });
  });

  it('move_messages: refuses to move a message the person sent to Deleted Items, moves the rest, and reads the shared folders once', async () => {
    const { gateway: g, sub, requests } = gateway();
    const result = await g.callTool('move_messages', {
      items: [
        { messageId: 'm-1', destination: 'deleteditems' },
        { messageId: 'sent-1', destination: 'deleteditems' },
        { messageId: 'm-2', destination: 'archive' },
      ],
    });
    const answer = answerOf(result);
    expect(answer.items.map(item => item.status)).toEqual(['ok', 'failed', 'ok']);
    expect(answer.items[1]!.reason).toBe('Refused: a sent message is not moved to Deleted Items.');
    expect(sub.map(r => new URL(r.url).pathname)).toEqual(['/v1.0/me/messages/m-1/move', '/v1.0/me/messages/m-2/move']);
    expect(requests.filter(r => new URL(r.url).pathname === '/v1.0/me')).toHaveLength(1);
    expect(requests.filter(r => new URL(r.url).pathname === '/v1.0/me/mailFolders/deleteditems')).toHaveLength(1);
  });

  it('create_events: sends each event as create_event would', async () => {
    const { gateway: g, requests } = gateway();
    const result = await g.callTool('create_events', {
      items: [
        { subject: 'Møde', start: '2026-12-01T09:00:00', end: '2026-12-01T10:00:00', timeZone: 'Europe/Copenhagen' },
        { subject: 'Andet', start: '2026-12-02T09:00:00', end: '2026-12-02T10:00:00', calendarId: 'cal-1' },
      ],
    });
    expect(answerOf(result).items.map(item => item.result)).toEqual([
      { id: 'ev-1', webLink: 'https://outlook.example.test/ev-1' },
      { id: 'ev-1', webLink: 'https://outlook.example.test/ev-1' },
    ]);
    const subs = await batchedRequests(requests);
    expect(subs.map(s => s.url)).toEqual(['/me/events', '/me/calendars/cal-1/events']);
    expect(subs[0]!.body).toMatchObject({ subject: 'Møde', start: { dateTime: '2026-12-01T09:00:00', timeZone: 'Europe/Copenhagen' } });
  });
});

describe('a withheld batch answer', () => {
  it('never reads as if nothing happened', async () => {
    const token = 'host-token-0123456789abcdef';
    const host = createMicrosoft365Gateway({
      accessToken: token,
      policy: { enableWrites: true },
      fetchImpl: async (i, init) =>
        withGraphBatch(req => {
          const path = new URL(req.url).pathname;
          if (req.method === 'GET' && (path.endsWith('/transitiveMemberOf') || path.endsWith('/roleAssignments'))) return Response.json({ value: [] });
          if (req.method === 'GET') return Response.json({ id: 'u-1' });
          return new Response(null, { status: 204 });
        })(new Request(i, init)),
    });
    // The token in a value that comes back in the answer (the row's own user reference).
    const result = await host.callTool('update_users', { items: [{ user: token, department: 'Salg' }] } as GatewayJsonObject);
    expect(result).toEqual({ isError: true, content: [{ type: 'text', text: BATCH_RESULT_WITHHELD }] });
  });
});
