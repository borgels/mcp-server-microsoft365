import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { describe, expect, it } from 'vitest';
import { GraphClient } from '../src/graph/client.js';
import { createServer, writesEnabledFromEnv } from '../src/server.js';
import { withGraphBatch } from './graph-batch.js';

async function listToolNames(
  enableWrites: boolean,
  flags: { allowPasswordReset?: boolean; allowTap?: boolean } = { allowPasswordReset: true, allowTap: true },
): Promise<string[]> {
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  const server = createServer({
    enableWrites,
    clientOptions: { accessToken: 'test-token' },
    protection: {
      allowPasswordReset: flags.allowPasswordReset ?? false,
      allowTap: flags.allowTap ?? false,
      protectedUsers: [],
      protectedGroups: [],
    },
  });
  await server.connect(serverTransport);
  const client = new Client({ name: 'test', version: '0.0.0' });
  await client.connect(clientTransport);
  const { tools } = await client.listTools();
  await client.close();
  await server.close();
  return tools.map(t => t.name).sort();
}

const READ_TOOLS = [
  'get_group',
  'get_user',
  'get_user_license_details',
  'list_compliance_policies',
  'list_device_configurations',
  'list_group_members',
  'list_groups',
  'list_managed_devices',
  'list_subscribed_skus',
  'list_user_devices',
  'list_users',
];

describe('createServer write gating', () => {
  it('registers only read tools when writes are disabled', async () => {
    expect(await listToolNames(false)).toEqual(READ_TOOLS);
  });

  it('registers the write tools too when writes are enabled', async () => {
    const names = await listToolNames(true);
    for (const read of READ_TOOLS) expect(names).toContain(read);
    expect(names).toEqual(expect.arrayContaining(['create_user', 'assign_license', 'add_group_member', 'create_temporary_access_pass', 'delete_temporary_access_pass']));
    expect(names.length).toBeGreaterThan(READ_TOOLS.length);
  });

  it('keeps reset_password and the TAP tools off unless their own flags are set', async () => {
    const names = await listToolNames(true, {});
    expect(names).toContain('create_user');
    expect(names).not.toContain('reset_password');
    expect(names).not.toContain('create_temporary_access_pass');
    expect(names).not.toContain('delete_temporary_access_pass');

    const resetOnly = await listToolNames(true, { allowPasswordReset: true });
    expect(resetOnly).toContain('reset_password');
    expect(resetOnly).not.toContain('create_temporary_access_pass');

    // The flags never override MS_ENABLE_WRITES.
    expect(await listToolNames(false)).toEqual(READ_TOOLS);
  });

  it('reads the flag strictly from the environment', () => {
    expect(writesEnabledFromEnv({})).toBe(false);
    expect(writesEnabledFromEnv({ MS_ENABLE_WRITES: '1' })).toBe(false);
    expect(writesEnabledFromEnv({ MS_ENABLE_WRITES: 'true' })).toBe(true);
  });
});

describe('the batch tools over MCP', () => {
  it('are registered with writes on, and answer per row with the summary first', async () => {
    expect(await listToolNames(true)).toEqual(
      expect.arrayContaining(['create_users', 'update_users', 'assign_licenses', 'add_group_members', 'remove_group_members']),
    );
    const graph = new GraphClient({
      accessToken: 'test-token',
      baseUrl: 'https://graph.example.test/v1.0',
      fetchImpl: async (input, init) =>
        withGraphBatch(req => {
          const path = new URL(req.url).pathname;
          if (req.method === 'GET' && (path.endsWith('/transitiveMemberOf') || path.endsWith('/roleAssignments'))) return Response.json({ value: [] });
          if (req.method === 'GET') return Response.json({ id: path.split('/').pop() });
          return path.endsWith('/u-2') ? Response.json({ error: { code: 'Request_BadRequest' } }, { status: 400 }) : new Response(null, { status: 204 });
        })(new Request(input, init)),
    });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    const server = createServer({ enableWrites: true, client: graph, protection: { allowPasswordReset: false, allowTap: false, protectedUsers: [], protectedGroups: [] } });
    await server.connect(serverTransport);
    const client = new Client({ name: 'test', version: '0.0.0' });
    await client.connect(clientTransport);
    const result = (await client.callTool({
      name: 'update_users',
      arguments: { items: [{ user: 'u-1', department: 'Salg' }, { user: 'u-2', department: 'Salg' }] },
    })) as { isError?: boolean; content: Array<{ text: string }>; structuredContent?: { ok: number; failed: number } };
    const refused = (await client.callTool({ name: 'update_users', arguments: { items: [{ user: 'u-1' }] } })) as {
      isError?: boolean;
      content: Array<{ text: string }>;
    };
    await client.close();
    await server.close();
    expect(result.isError).toBeFalsy();
    expect(result.content[0]!.text).toContain('1 of 2 rows were carried out.');
    expect(result.structuredContent).toMatchObject({ ok: 1, failed: 1 });
    expect(refused.isError).toBe(true);
    expect(refused.content[0]!.text).toContain('items[0]: no field to change');
  });
});
