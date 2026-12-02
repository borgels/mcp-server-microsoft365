import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { REFUSAL_TEXT, createMicrosoft365Gateway, microsoft365ToolCatalog, type GatewayJsonObject } from '../src/gateway.js';
import { workbook } from './xlsx-fixture.js';

const TOKEN = 'delegated-token-0123456789abcdef';
const DOWNLOAD = 'https://example-my.sharepoint.com/personal/download.aspx?tempauth=';

const xlsx = readFileSync(new URL('./fixtures/salg-uge.xlsx', import.meta.url));
const csv = Buffer.from('Kæde;Produkt;Antal;Beløb\r\nKæde Vest;Kaffe;4;1.250,00\r\n', 'utf8');

interface FileSpec {
  name: string;
  bytes: Buffer;
  /** What Graph says the size is, when not the bytes' own. */
  size?: number;
  kind?: 'file' | 'item';
}

interface Message {
  id: string;
  from: string;
  received: string;
  subject?: string;
  attachments: Record<string, FileSpec>;
}

interface World {
  messages?: Message[];
  /** Drive items by id. */
  items?: Record<string, FileSpec>;
  /** The children of the folder f-1. */
  children?: string[];
  /** Status to answer every attachment content request with. */
  failContent?: number;
}

/** Answers the requests of the spreadsheet tools as Microsoft Graph and SharePoint document them. */
function graph(world: World) {
  const requests: Request[] = [];
  const gateway = createMicrosoft365Gateway({
    accessToken: TOKEN,
    policy: { access: 'delegated' },
    fetchImpl: async (input, init) => {
      const req = new Request(input, init);
      requests.push(req);
      const url = new URL(req.url);
      if (url.origin !== 'https://graph.microsoft.com') {
        const id = url.searchParams.get('tempauth')!;
        return new Response(world.items![id]!.bytes, { status: 200, headers: { 'content-type': 'application/octet-stream' } });
      }
      const path = url.pathname.replace(/^\/v1\.0/, '');
      let match: RegExpExecArray | null;
      if ((match = /^\/(?:me\/drive|drives\/[^/]+)\/items\/([^/]+)\/content$/.exec(path))) {
        return new Response(null, { status: 302, headers: { location: DOWNLOAD + match[1] } });
      }
      if ((match = /^\/(?:me\/drive|drives\/[^/]+)\/items\/([^/]+)\/children$/.exec(path))) {
        return Response.json({
          value: [
            { id: 'sub-1', name: 'Arkiv', folder: { childCount: 3 }, lastModifiedDateTime: '2026-11-20T10:00:00Z' },
            ...(world.children ?? []).map(id => {
              const item = world.items![id]!;
              return { id, name: item.name, size: item.size ?? item.bytes.byteLength, file: { mimeType: 'application/octet-stream' }, lastModifiedDateTime: '2026-11-20T10:00:00Z' };
            }),
          ],
        });
      }
      if ((match = /^\/(?:me\/drive|drives\/[^/]+)\/items\/([^/]+)$/.exec(path))) {
        const item = world.items![match[1]!]!;
        return Response.json({ id: match[1], name: item.name, size: item.size ?? item.bytes.byteLength, file: { mimeType: 'application/octet-stream' }, webUrl: 'https://example.sharepoint.com/f' });
      }
      if (path === '/me/messages' || /^\/me\/mailFolders\/[^/]+\/messages$/.test(path)) {
        const skip = Number(url.searchParams.get('$skip') ?? '0');
        const top = Number(url.searchParams.get('$top') ?? '25');
        const value = (world.messages ?? []).slice(skip, skip + top).map(m => ({
          id: m.id,
          subject: m.subject ?? 'Salgstal',
          from: { emailAddress: { address: m.from } },
          receivedDateTime: m.received,
          hasAttachments: Object.keys(m.attachments).length > 0,
        }));
        return Response.json({ value });
      }
      if ((match = /^\/me\/messages\/([^/]+)\/attachments$/.exec(path))) {
        const message = world.messages!.find(m => m.id === match![1])!;
        return Response.json({
          value: Object.entries(message.attachments).map(([id, a]) => ({ id, name: a.name, contentType: 'application/octet-stream', size: a.size ?? a.bytes.byteLength, isInline: false })),
        });
      }
      if ((match = /^\/me\/messages\/([^/]+)\/attachments\/([^/]+)$/.exec(path))) {
        const message = world.messages!.find(m => m.id === match![1])!;
        const a = message.attachments[match[2]!]!;
        const meta = {
          '@odata.type': a.kind === 'item' ? '#microsoft.graph.itemAttachment' : '#microsoft.graph.fileAttachment',
          id: match[2],
          name: a.name,
          contentType: 'application/octet-stream',
          size: a.size ?? a.bytes.byteLength,
        };
        if (url.searchParams.has('$select')) return Response.json(meta);
        if (world.failContent) return Response.json({ error: { code: 'x' } }, { status: world.failContent });
        return Response.json(a.kind === 'item' ? meta : { ...meta, contentBytes: a.bytes.toString('base64') });
      }
      return Response.json({ error: { code: 'NotFound' } }, { status: 404 });
    },
  });
  const graphRequests = () => requests.filter(req => new URL(req.url).origin === 'https://graph.microsoft.com');
  return { gateway, requests, graphRequests };
}

const pattern = (path: string) => new RegExp(`^${path.replace(/[.*+?^$()|[\]\\]/g, '\\$&').replace(/\{[a-z]+\}/gi, '[^/]+')}$`);

/** Every Graph request was one the tool lists in its upstream operations. */
function expectListed(tool: string, requests: Request[]): void {
  const entry = microsoft365ToolCatalog.find(candidate => candidate.name === tool)!;
  for (const req of requests) {
    const path = decodeURIComponent(new URL(req.url).pathname.replace(/^\/v1\.0/, ''));
    expect(entry.upstream.some(op => op.method === req.method && pattern(op.path).test(path)), `${tool}: ${req.method} ${path}`).toBe(true);
  }
}

const structured = (result: { structuredContent?: unknown }) => result.structuredContent as Record<string, unknown> & { rows: unknown[][]; columns: string[] };

describe('read_spreadsheet', () => {
  const mail: Message = {
    id: 'm-1',
    from: 'partner@example.com',
    received: '2026-11-20T08:00:00Z',
    attachments: { 'a-1': { name: 'salg-uge.xlsx', bytes: xlsx }, 'a-2': { name: 'stor.xlsx', bytes: Buffer.from('x'), size: 11 * 1024 * 1024 }, 'a-3': { name: 'Mail.msg', bytes: Buffer.alloc(0), kind: 'item' } },
  };

  it('reads an attachment in memory: the name and size first, then the content', async () => {
    const { gateway, graphRequests } = graph({ messages: [mail] });
    const result = await gateway.callTool('read_spreadsheet', { messageId: 'm-1', attachmentId: 'a-1', sheet: 'Uge 48' });
    expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
    const sheet = structured(result);
    expect(sheet.source).toEqual({ kind: 'attachment', messageId: 'm-1', attachmentId: 'a-1', name: 'salg-uge.xlsx' });
    expect(sheet.format).toBe('xlsx');
    expect((sheet.sheets as unknown[]).length).toBe(3);
    expect(sheet.columns).toEqual(['Kæde', 'Produkt', 'Antal']);
    expect(sheet.rows).toEqual([['Kæde Øst', 'Kaffe', 5]]);
    expect(JSON.stringify(result)).not.toContain('contentBytes');
    expect(graphRequests().map(req => new URL(req.url).searchParams.get('$select'))).toEqual(['id,name,contentType,size', null]);
  });

  it('refuses an attachment over 10 MB, or one that is not a file, without fetching its content', async () => {
    const { gateway, graphRequests } = graph({ messages: [mail] });
    expect((await gateway.callTool('read_spreadsheet', { messageId: 'm-1', attachmentId: 'a-2' })).content[0]!.text).toBe(REFUSAL_TEXT.spreadsheet_too_large);
    expect((await gateway.callTool('read_spreadsheet', { messageId: 'm-1', attachmentId: 'a-3' })).content[0]!.text).toBe(REFUSAL_TEXT.not_spreadsheet);
    expect(graphRequests().every(req => new URL(req.url).searchParams.has('$select'))).toBe(true);
  });

  it('reads a file from its download address without the token, and pages through it', async () => {
    const { gateway, requests } = graph({ items: { 'i-1': { name: 'salg-uge.xlsx', bytes: xlsx } } });
    const result = await gateway.callTool('read_spreadsheet', { driveId: 'd-1', itemId: 'i-1', limit: 2 });
    const sheet = structured(result);
    expect(sheet.rows).toHaveLength(2);
    expect(sheet.nextOffset).toBe(2);
    expect(sheet.truncated).toBe('row_limit');
    const download = requests.find(req => new URL(req.url).hostname === 'example-my.sharepoint.com')!;
    expect(download.headers.get('authorization')).toBeNull();
    const rest = structured(await gateway.callTool('read_spreadsheet', { driveId: 'd-1', itemId: 'i-1', offset: 2 }));
    expect(rest.rows).toEqual([['Kæde Nord', 'Te & kage <special>', 7, 1000, '2026-11-18']]);
    expect(rest.nextOffset).toBeNull();
    expectListed('read_spreadsheet', requests.filter(req => new URL(req.url).origin === 'https://graph.microsoft.com'));
  });

  it('reads a CSV file with Danish numbers', async () => {
    const { gateway } = graph({ items: { 'i-2': { name: 'kæder.csv', bytes: csv } } });
    const sheet = structured(await gateway.callTool('read_spreadsheet', { itemId: 'i-2' }));
    expect(sheet.format).toBe('csv');
    expect(sheet.rows).toEqual([['Kæde Vest', 'Kaffe', 4, 1250]]);
  });

  it('refuses without exactly one source, a sheet that does not exist, a bad range, and old .xls', async () => {
    const { gateway, requests } = graph({ messages: [mail], items: { 'i-3': { name: 'gammel.xls', bytes: Buffer.from([0xd0, 0xcf, 0x11, 0xe0]) } } });
    for (const input of [{}, { itemId: 'i-1', messageId: 'm-1', attachmentId: 'a-1' }, { messageId: 'm-1' }] as GatewayJsonObject[]) {
      expect((await gateway.callTool('read_spreadsheet', input)).content[0]!.text).toBe(REFUSAL_TEXT.source_missing);
    }
    expect(requests).toHaveLength(0);
    expect((await gateway.callTool('read_spreadsheet', { messageId: 'm-1', attachmentId: 'a-1', sheet: 'Uge 49' })).content[0]!.text).toBe(REFUSAL_TEXT.sheet_not_found);
    expect((await gateway.callTool('read_spreadsheet', { messageId: 'm-1', attachmentId: 'a-1', range: 'Ark!A1' })).content[0]!.text).toBe(REFUSAL_TEXT.invalid_value);
    expect((await gateway.callTool('read_spreadsheet', { itemId: 'i-3' })).content[0]!.text).toBe(REFUSAL_TEXT.spreadsheet_format);
  });

  it('is a read, offered without writes, and the text tools send Excel and large CSV files to it', async () => {
    expect(microsoft365ToolCatalog.filter(entry => /spreadsheet/.test(entry.name)).map(entry => [entry.name, entry.riskLevel])).toEqual([
      ['read_spreadsheet', 'read'],
      ['collect_spreadsheet_attachments', 'read'],
      ['collect_spreadsheets_in_folder', 'read'],
    ]);
    const { gateway } = graph({
      messages: [mail],
      items: { 'i-4': { name: 'stor.csv', bytes: Buffer.from('a'), size: 2 * 1024 * 1024 }, 'i-5': { name: 'lille.csv', bytes: Buffer.from('a;b\n1;2\n') } },
    });
    expect(gateway.tools.map(tool => tool.name)).toContain('collect_spreadsheet_attachments');
    expect((await gateway.callTool('get_attachment_text', { messageId: 'm-1', attachmentId: 'a-1' })).content[0]!.text).toBe(REFUSAL_TEXT.use_read_spreadsheet);
    expect((await gateway.callTool('read_file_text', { itemId: 'i-4' })).content[0]!.text).toBe(REFUSAL_TEXT.use_read_spreadsheet);
    expect((await gateway.callTool('read_file_text', { itemId: 'i-5' })).isError).toBeFalsy();
  });
});

describe('search_mail with attachments', () => {
  const messages: Message[] = [
    { id: 'm-1', from: 'a@example.com', received: '2026-11-21T08:00:00Z', attachments: { 'a-1': { name: 'salg.xlsx', bytes: xlsx } } },
    { id: 'm-2', from: 'b@example.com', received: '2026-11-20T08:00:00Z', attachments: { 'a-1': { name: 'faktura.pdf', bytes: Buffer.from('%PDF') } } },
    { id: 'm-3', from: 'c@example.com', received: '2026-11-19T08:00:00Z', attachments: { 'a-1': { name: 'tal.CSV', bytes: csv }, 'a-2': { name: 'logo.png', bytes: Buffer.from('') } } },
  ];

  it('filters on attachments, and with a kind keeps the messages that have one, with those attachments listed', async () => {
    const { gateway, graphRequests } = graph({ messages });
    const result = structured(await gateway.callTool('search_mail', { receivedAfter: '2026-11-01', attachmentType: 'spreadsheet' }));
    expect(new URL(graphRequests()[0]!.url).searchParams.get('$filter')).toBe('receivedDateTime ge 2026-11-01 and hasAttachments eq true');
    const value = result.value as Array<{ id: string; attachments: Array<{ name: string }> }>;
    expect(value.map(m => m.id)).toEqual(['m-1', 'm-3']);
    expect(value[1]!.attachments.map(a => a.name)).toEqual(['tal.CSV']);
    expect(result.messagesSearched).toBe(3);
  });

  it('adds hasattachment to a search, and refuses a kind it does not know', async () => {
    const { gateway, graphRequests } = graph({ messages: [] });
    await gateway.callTool('search_mail', { query: 'salg', hasAttachments: true });
    expect(new URL(graphRequests()[0]!.url).searchParams.get('$search')).toBe('"salg hasattachment:true"');
    expect((await gateway.callTool('search_mail', { attachmentType: 'constructor' })).content[0]!.text).toBe(REFUSAL_TEXT.invalid_value);
    expect((await gateway.callTool('search_mail', { attachmentType: 'xlsx', hasAttachments: false })).content[0]!.text).toBe(REFUSAL_TEXT.invalid_value);
  });
});

describe('collect_spreadsheet_attachments', () => {
  const messages: Message[] = [
    { id: 'm-1', from: 'Nord@Example.com', received: '2026-11-21T08:00:00Z', attachments: { 'a-1': { name: 'salg-uge.xlsx', bytes: xlsx } } },
    { id: 'm-2', from: 'vest@example.com', received: '2026-11-20T08:00:00Z', attachments: { 'a-1': { name: 'kæder.csv', bytes: csv }, 'a-2': { name: 'note.pdf', bytes: Buffer.from('%PDF') } } },
    { id: 'm-3', from: 'syd@example.com', received: '2026-11-19T08:00:00Z', attachments: { 'a-1': { name: 'gammel.xls', bytes: Buffer.from([0xd0, 0xcf, 0x11, 0xe0]) } } },
    {
      id: 'm-4',
      from: 'oest@example.com',
      received: '2026-11-18T08:00:00Z',
      attachments: { 'a-1': { name: 'skadet.xlsx', bytes: Buffer.from('PK\u0003\u0004 not a zip') } },
    },
  ];

  it('gathers the rows of every spreadsheet in one table with where each row came from, and lists what was not read', async () => {
    const { gateway, graphRequests } = graph({ messages });
    const result = await gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: '2026-11-01', receivedBefore: '2026-11-30T23:59:59Z' });
    expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
    const out = structured(result);
    expect(new URL(graphRequests()[0]!.url).searchParams.get('$filter')).toBe(
      'receivedDateTime ge 2026-11-01 and receivedDateTime le 2026-11-30T23:59:59Z and hasAttachments eq true',
    );
    expect(out.columns).toEqual(['sender', 'received', 'fileName', 'sheet', 'Kæde', 'Produkt', 'Antal', 'Beløb', 'Dato']);
    expect(out.rows).toEqual([
      ['nord@example.com', '2026-11-21T08:00:00Z', 'salg-uge.xlsx', 'Uge 47', 'Kæde Nord', 'Kaffe', 12, 1234.5, '2026-11-16'],
      ['nord@example.com', '2026-11-21T08:00:00Z', 'salg-uge.xlsx', 'Uge 47', 'Kæde Syd', 'Te', 3, 99.95, '2026-11-17'],
      ['nord@example.com', '2026-11-21T08:00:00Z', 'salg-uge.xlsx', 'Uge 47', 'Kæde Nord', 'Te & kage <special>', 7, 1000, '2026-11-18'],
      ['vest@example.com', '2026-11-20T08:00:00Z', 'kæder.csv', 'kæder', 'Kæde Vest', 'Kaffe', 4, 1250, null],
    ]);
    const files = out.files as Array<Record<string, unknown>>;
    expect(files.map(file => [file.fileName, file.status, file.reason ?? file.rows])).toEqual([
      ['salg-uge.xlsx', 'read', 3],
      ['kæder.csv', 'read', 1],
      ['gammel.xls', 'not_read', 'unsupported_format'],
      ['skadet.xlsx', 'not_read', 'invalid_file'],
    ]);
    expect(out.filesRead).toBe(2);
    expect(out.filesNotRead).toBe(2);
    expect(out.truncated).toBeUndefined();
    // The old .xls is refused by its name: its content is never fetched.
    const fetched = graphRequests().filter(req => /attachments\/[^/]+$/.test(new URL(req.url).pathname) && !new URL(req.url).searchParams.has('$select'));
    expect(fetched.map(req => new URL(req.url).pathname.split('/')[4])).toEqual(['m-1', 'm-2', 'm-4']);
    expect(result.content[0]!.text).toBe('Read 4 rows from 2 files; 2 not read.');
    expectListed('collect_spreadsheet_attachments', graphRequests());
  });

  it('reads every visible sheet when asked, and stops at the row limit, saying so', async () => {
    const { gateway } = graph({ messages });
    const all = structured(await gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: '2026-11-01', allSheets: true }));
    expect((all.rows as unknown[][]).filter(row => row[3] === 'Uge 48')).toHaveLength(1);
    expect((all.rows as unknown[][]).some(row => row[3] === 'Skjult')).toBe(false);
    const limited = structured(await gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: '2026-11-01', maxRows: 2 }));
    expect(limited.rows).toHaveLength(2);
    expect(limited.truncated).toBe('row_limit');
    expect((limited.files as Array<Record<string, unknown>>).map(file => file.reason ?? file.status)).toEqual(['read', 'limit_reached', 'limit_reached', 'limit_reached']);
    const oneFile = structured(await gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: '2026-11-01', maxFiles: 1 }));
    expect(oneFile.truncated).toBe('file_limit');
  });

  it('notes a file that could not be fetched, and stops on a refused or throttled access', async () => {
    const failing = graph({ messages: messages.slice(0, 1), failContent: 500 });
    const out = structured(await failing.gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: '2026-11-01' }));
    expect((out.files as Array<Record<string, unknown>>)[0]).toMatchObject({ status: 'not_read', reason: 'download_failed', httpStatus: 500 });
    const refused = graph({ messages: messages.slice(0, 1), failContent: 403 });
    const result = await refused.gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: '2026-11-01' });
    expect(result.isError).toBe(true);
    expect(result.failure?.httpStatus).toBe(403);
  });

  it('refuses a date that is not one, before anything is sent', async () => {
    const { gateway, requests } = graph({ messages });
    expect((await gateway.callTool('collect_spreadsheet_attachments', { receivedAfter: "2026-11-01' or 1 eq 1" })).content[0]!.text).toBe(REFUSAL_TEXT.invalid_value);
    expect((await gateway.callTool('collect_spreadsheet_attachments', {})).isError).toBe(true);
    expect(requests).toHaveLength(0);
  });
});

describe('collect_spreadsheets_in_folder', () => {
  it('reads the spreadsheets in a folder by name, not its subfolders, with file name and last change on each row', async () => {
    const formulas = workbook([{ name: 'Ark1', sheetData: '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2"><f>1+1</f><v>2</v></c></row>' }], {
      sharedStrings: ['Kæde', 'Antal', 'Kæde Midt'],
    });
    const { gateway, requests } = graph({
      items: { 'i-1': { name: 'b-salg.xlsx', bytes: xlsx }, 'i-2': { name: 'a-midt.xlsx', bytes: formulas }, 'i-3': { name: 'readme.txt', bytes: Buffer.from('x') } },
      children: ['i-1', 'i-2', 'i-3'],
    });
    const result = await gateway.callTool('collect_spreadsheets_in_folder', { driveId: 'd-1', itemId: 'f-1', maxRows: 3 });
    const out = structured(result);
    expect(out.columns.slice(0, 4)).toEqual(['fileName', 'modified', 'sheet', 'Kæde']);
    expect(out.rows[0]).toEqual(['a-midt.xlsx', '2026-11-20T10:00:00Z', 'Ark1', 'Kæde Midt', 2, null, null, null]);
    expect(out.rows).toHaveLength(3);
    expect(out.truncated).toBe('row_limit');
    expect(out.spreadsheetsFound).toBe(2);
    expect(requests.some(req => new URL(req.url).pathname.includes('sub-1'))).toBe(false);
    expectListed('collect_spreadsheets_in_folder', requests.filter(req => new URL(req.url).origin === 'https://graph.microsoft.com'));
    for (const req of requests.filter(req => new URL(req.url).hostname === 'example-my.sharepoint.com')) expect(req.headers.get('authorization')).toBeNull();
  });
});
