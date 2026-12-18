// Files in and out of the person's own mail and drives: links instead of bytes, openFile, and files on messages and in drives.
import { Buffer } from 'node:buffer';
import { describe, expect, it } from 'vitest';
import {
  createMicrosoft365Gateway,
  FILE_LINKS_UNAVAILABLE,
  microsoft365ToolCatalog,
  REFUSAL_TEXT,
  type FileLinkRequest,
  type GatewayJsonObject,
} from '../src/gateway.js';
import { decodeAnyFile, FileRefusedError, MAX_FILE_BYTES, packFileIds, unpackFileIds } from '../src/graph/files.js';
import { MAX_INLINE_ATTACHMENT_BYTES, UPLOAD_PIECE_BYTES } from '../src/graph/personal-files.js';

const TOKEN = 'delegated-token-0123456789abcdef';
const LINK = { url: 'https://host.example.com/f/abc', expiresAt: '2026-12-18T12:00:00Z' };
const DOWNLOAD = 'https://example-my.sharepoint.com/personal/download.aspx?tempauth=abc';
const DRIVE_SESSION = 'https://example-my.sharepoint.com/personal/_api/v2.0/drive/items/x/uploadSession?guid=1';
const MAIL_SESSION = "https://outlook.office.com/api/v2.0/Users('u')/Messages('m')/AttachmentSessions('s')?authtoken=abc";

/** Made-up ids as long as Microsoft Graph's, with the characters they use. */
const MESSAGE_ID = `AAMkAGVmMDEz-${'Q'.repeat(120)}_T7KzowPTAAAYbvZDAAA=`;
const ATTACHMENT_ID = `${MESSAGE_ID.slice(0, -1)}BEgAQAFBVg9Jw1mFFgd5u_-3gXb4=`;
const DRIVE_ID = `b!${'k'.repeat(40)}_${'z'.repeat(20)}`;

const PDF = Buffer.from('%PDF-1.7\n1 0 obj\n<<>>\nendobj\n');
const PNG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
const DOCX = Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x14, 0, 6, 0, 8, 0]);

interface State {
  attachment?: Record<string, unknown>;
  attachmentBytes?: Uint8Array;
  item?: Record<string, unknown>;
  itemBytes?: Uint8Array;
  message?: Record<string, unknown>;
  /** The status the upload session's address answers a piece with. */
  pieceStatus?: number;
  /** Where a drive item's content redirects, instead of SharePoint. */
  download?: string;
  /** The upload session's address Graph gives, instead of its own. */
  sessionUrl?: string;
  /** Every Graph request fails with this status. */
  graphStatus?: number;
}

interface Seen {
  method: string;
  url: string;
  authorization: string | null;
  contentRange: string | null;
  body: Buffer;
}

function graph(state: State = {}) {
  const seen: Seen[] = [];
  const fetchImpl: typeof fetch = async (input, init) => {
    const req = new Request(input, init);
    const body = Buffer.from(await req.arrayBuffer());
    seen.push({ method: req.method, url: req.url, authorization: req.headers.get('authorization'), contentRange: req.headers.get('content-range'), body });
    const url = new URL(req.url);
    if (url.origin === 'https://example-my.sharepoint.com' && req.method === 'GET') {
      return new Response(state.itemBytes ?? PDF, { status: 200, headers: { 'content-type': 'application/pdf', 'content-length': String((state.itemBytes ?? PDF).byteLength) } });
    }
    if (req.method === 'PUT' && url.origin !== 'https://graph.microsoft.com') {
      const status = state.pieceStatus ?? 202;
      if (status >= 400) return new Response(null, { status });
      const [, , end, total] = /bytes (\d+)-(\d+)\/(\d+)/.exec(req.headers.get('content-range') ?? '')!.map(Number) as number[];
      if (end! + 1 < total!) return Response.json({ nextExpectedRanges: [`${end! + 1}-`] }, { status: 202 });
      return url.origin === 'https://outlook.office.com' ? new Response(null, { status: 201 }) : Response.json({ id: 'new-item', name: 'big.pdf' }, { status: 201 });
    }
    if (url.origin !== 'https://graph.microsoft.com') return new Response('elsewhere', { status: 200 });
    if (state.graphStatus) return Response.json({ error: { code: 'ErrorItemNotFound', message: 'Not found: the path and ids' } }, { status: state.graphStatus });
    const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ''));
    if (req.method === 'GET' && path.endsWith('/$value')) {
      const bytes = state.attachmentBytes ?? PDF;
      return new Response(bytes, { status: 200, headers: { 'content-type': 'application/octet-stream', 'content-length': String(bytes.byteLength) } });
    }
    if (req.method === 'GET' && /\/attachments\/[^/]+$/.test(path)) {
      return Response.json({ '@odata.type': '#microsoft.graph.fileAttachment', id: 'a', name: 'Faktura 1042.pdf', contentType: 'application/pdf', size: 1200, ...state.attachment });
    }
    if (req.method === 'GET' && path.endsWith('/content')) return new Response(null, { status: 302, headers: { location: state.download ?? DOWNLOAD } });
    if (req.method === 'GET' && /\/items\/[^/]+$/.test(path)) {
      return Response.json({ id: 'i', name: 'Kontrakt.pdf', size: PDF.byteLength, file: { mimeType: 'application/pdf' }, ...state.item });
    }
    if (req.method === 'GET' && /^\/me\/messages\/[^/]+$/.test(path)) return Response.json({ id: 'm', isDraft: true, ...state.message });
    if (req.method === 'POST' && path.endsWith('/createUploadSession')) {
      return Response.json({ uploadUrl: state.sessionUrl ?? (path.startsWith('/me/messages') ? MAIL_SESSION : DRIVE_SESSION) });
    }
    if (req.method === 'POST' && /\/(send|sendMail)$/.test(path)) return new Response(null, { status: 202 });
    if (req.method === 'DELETE') return new Response(null, { status: 204 });
    if (req.method === 'POST' && path === '/me/messages') return Response.json({ id: 'draft-1', isDraft: true }, { status: 201 });
    if (req.method === 'POST' && path.endsWith('/attachments')) return Response.json({ id: 'att-1', name: 'x', contentBytes: 'AAAA' }, { status: 201 });
    if (req.method === 'PUT') return Response.json({ id: 'new-item' }, { status: 201 });
    return Response.json({});
  };
  return { seen, fetchImpl };
}

function person(state: State = {}, options: { links?: boolean; enableWrites?: boolean } = {}) {
  const { seen, fetchImpl } = graph(state);
  const asked: FileLinkRequest[] = [];
  const gateway = createMicrosoft365Gateway({
    accessToken: TOKEN,
    policy: { access: 'delegated', enableWrites: options.enableWrites ?? true },
    ...(options.links === false
      ? {}
      : {
          fileLinks: async (request: FileLinkRequest) => {
            asked.push(request);
            return LINK;
          },
        }),
    fetchImpl,
  });
  const route = (entry: Seen) => `${entry.method} ${decodeURIComponent(new URL(entry.url).pathname.replace(/^\/v1\.0/, ''))}`;
  return { gateway, seen, asked, route };
}

async function readAll(body: ReadableStream<Uint8Array>): Promise<Buffer> {
  const chunks: Uint8Array[] = [];
  const reader = body.getReader();
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
  }
  return Buffer.concat(chunks);
}

const b64 = (bytes: Uint8Array) => Buffer.from(bytes).toString('base64');

describe('file ids in a link', () => {
  it("puts Graph's long ids in pieces a link takes, and back again", () => {
    const packed = packFileIds({ message: MESSAGE_ID, attachment: ATTACHMENT_ID })!;
    expect(Object.keys(packed).length).toBeLessThanOrEqual(8);
    for (const [name, value] of Object.entries(packed)) {
      expect(name).toMatch(/^[a-z]+\d$/);
      expect(value).toMatch(/^[A-Za-z0-9._:-]{1,100}$/);
    }
    expect(unpackFileIds(packed, ['message', 'attachment'])).toEqual({ message: MESSAGE_ID, attachment: ATTACHMENT_ID });
    expect(unpackFileIds(packFileIds({ drive: DRIVE_ID, item: '01ABC' })!, ['item'], ['drive'])).toEqual({ drive: DRIVE_ID, item: '01ABC' });
    expect(unpackFileIds(packFileIds({ drive: undefined, item: '01ABC' })!, ['item'], ['drive'])).toEqual({ item: '01ABC' });
  });

  it('takes nothing but the pieces it made', () => {
    const packed = packFileIds({ message: MESSAGE_ID, attachment: ATTACHMENT_ID })!;
    expect(unpackFileIds({ ...packed, other0: 'x' }, ['message', 'attachment'])).toBeUndefined();
    const { attachment0: _dropped, ...missing } = packed;
    expect(unpackFileIds(missing, ['message', 'attachment'])).toBeUndefined();
    // The same id written another way (a plain character escaped) is not taken.
    expect(unpackFileIds({ item0: '_41BC' }, ['item'])).toBeUndefined();
    expect(unpackFileIds({ item0: 'AB_zz' }, ['item'])).toBeUndefined();
    // Too long for eight pieces.
    expect(packFileIds({ message: 'x'.repeat(900) })).toBeUndefined();
  });
});

describe('a file given to a tool', () => {
  it('takes a known type by its bytes and another type with the type given', () => {
    const pdf = decodeAnyFile({ fileName: 'D:\\bilag\\Faktura.pdf', contentBase64: b64(PDF), contentType: 'application/octet-stream' });
    expect(pdf.contentType).toBe('application/pdf');
    expect(pdf.fileName).toBe('Faktura.pdf');
    const docx = decodeAnyFile({ fileName: 'Tilbud.docx', contentBase64: b64(DOCX), contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
    expect(docx.contentType).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    expect(docx.bytes.equals(DOCX)).toBe(true);
    expect(decodeAnyFile({ contentBase64: b64(DOCX) }).contentType).toBe('application/octet-stream');
  });

  it('refuses loose base64, an empty or too large file, and a content type that is not one', () => {
    expect(() => decodeAnyFile({ contentBase64: `${b64(PDF)}\n` })).toThrow(FileRefusedError);
    expect(() => decodeAnyFile({ contentBase64: '' })).toThrow(FileRefusedError);
    expect(() => decodeAnyFile({ contentBase64: b64(Buffer.alloc(40)) }, 32)).toThrow(/larger than the limit/);
    expect(() => decodeAnyFile({ contentBase64: b64(DOCX), contentType: 'text/html; x' })).toThrow(FileRefusedError);
  });

  it('carries a file mark on every tool that puts a file in, naming string fields of its input', () => {
    const marked = microsoft365ToolCatalog.filter(entry => entry.file).map(entry => entry.name).sort();
    expect(marked).toEqual(['add_draft_attachment', 'create_draft', 'send_mail', 'upload_file', 'upload_file_version']);
    for (const entry of microsoft365ToolCatalog.filter(tool => tool.file)) {
      const properties = entry.inputSchema.properties as Record<string, { type?: string; maxLength?: number }>;
      expect(properties[entry.file!.field]!.type).toBe('string');
      expect(properties[entry.file!.field]!.maxLength).toBe(Math.ceil(MAX_FILE_BYTES / 3) * 4);
      if (entry.file!.nameField) expect(properties[entry.file!.nameField]!.type).toBe('string');
      expect(properties[entry.file!.typeField!]!.type).toBe('string');
      expect(entry.file!.maxBytes).toBe(MAX_FILE_BYTES);
      expect(entry.file!.types).toContain('pdf');
    }
  });

  it('refuses a file before anything is sent, with a text of its own', async () => {
    const { gateway, seen } = person();
    const result = await gateway.callTool('send_mail', { subject: 'Faktura', body: 'Se bilag', to: ['kunde@example.com'], contentBase64: 'not base64!' });
    expect(result.isError).toBe(true);
    expect(result.content[0]!.text).toMatch(/not valid base64/);
    expect(seen).toHaveLength(0);
  });
});

describe('get_attachment', () => {
  it('answers with the link, asked with the ids in pieces and the safe name, never the bytes', async () => {
    const { gateway, seen, asked, route } = person();
    const result = await gateway.callTool('get_attachment', { messageId: MESSAGE_ID, attachmentId: ATTACHMENT_ID });
    expect(result.isError).toBeFalsy();
    expect(result.structuredContent).toEqual({ fileName: 'Faktura 1042.pdf', contentType: 'application/pdf', sizeBytes: 1200, ...LINK });
    expect(result.shown).toBeUndefined();
    expect(asked).toHaveLength(1);
    expect(asked[0]!.tool).toBe('get_attachment');
    expect(unpackFileIds(asked[0]!.ids, ['message', 'attachment'])).toEqual({ message: MESSAGE_ID, attachment: ATTACHMENT_ID });
    // Only the metadata is read: the bytes are read when the link is opened.
    expect(seen.map(route)).toEqual([`GET /me/messages/${MESSAGE_ID}/attachments/${ATTACHMENT_ID}`]);
    expect(JSON.stringify(result)).not.toContain(b64(PDF));
  });

  it('shows a small PNG as an image next to the link', async () => {
    const { gateway } = person({ attachment: { name: 'kvittering.png', contentType: 'image/png', size: PNG.byteLength }, attachmentBytes: PNG });
    const result = await gateway.callTool('get_attachment', { messageId: 'm-1', attachmentId: 'a-1' });
    expect(result.shown).toEqual([{ type: 'image', data: b64(PNG), mimeType: 'image/png' }]);
  });

  it('is refused without the host links, before any request', async () => {
    const { gateway, seen } = person({}, { links: false });
    expect(await gateway.callTool('get_attachment', { messageId: 'm-1', attachmentId: 'a-1' })).toEqual({ isError: true, content: [{ type: 'text', text: FILE_LINKS_UNAVAILABLE }] });
    expect(seen).toHaveLength(0);
  });

  it('refuses an attached message, and gives an active type on as plain bytes', async () => {
    const item = person({ attachment: { '@odata.type': '#microsoft.graph.itemAttachment' } });
    expect((await item.gateway.callTool('get_attachment', { messageId: 'm-1', attachmentId: 'a-1' })).content[0]!.text).toBe(REFUSAL_TEXT.not_a_file);
    expect(item.asked).toHaveLength(0);
    const page = person({ attachment: { name: 'side.html', contentType: 'text/html' } });
    await page.gateway.callTool('get_attachment', { messageId: 'm-1', attachmentId: 'a-1' });
    expect(page.asked[0]!.contentType).toBe('application/octet-stream');
  });

  it('opens the attachment as a stream from its $value when the link is opened', async () => {
    const { gateway, asked, seen, route } = person();
    await gateway.callTool('get_attachment', { messageId: MESSAGE_ID, attachmentId: ATTACHMENT_ID });
    const opened = await gateway.openFile('get_attachment', asked[0]!.ids);
    if (!opened.ok) throw new Error(JSON.stringify(opened.result));
    expect(opened.fileName).toBe('Faktura 1042.pdf');
    expect(opened.contentType).toBe('application/pdf');
    expect(opened.sizeBytes).toBe(PDF.byteLength);
    expect((await readAll(opened.body)).equals(PDF)).toBe(true);
    expect(seen.map(route).at(-1)).toBe(`GET /me/messages/${MESSAGE_ID}/attachments/${ATTACHMENT_ID}/$value`);
    expect(seen.at(-1)!.authorization).toBe(`Bearer ${TOKEN}`);
  });

  it('opens nothing for ids it did not make, or a tool that shows no files', async () => {
    const { gateway, seen } = person();
    const wrong = await gateway.openFile('get_attachment', { item0: 'x' });
    expect(wrong.ok).toBe(false);
    expect((await gateway.openFile('get_message', { message0: 'x', attachment0: 'y' })).ok).toBe(false);
    expect((await gateway.openFile('get_attachment', { 'bad id': 'x' })).ok).toBe(false);
    expect(seen).toHaveLength(0);
  });

  it('stops a stream that would pass on the token', async () => {
    const { gateway, asked } = person({ attachmentBytes: Buffer.from(`%PDF-1.7 ${TOKEN} end`) });
    await gateway.callTool('get_attachment', { messageId: 'm-1', attachmentId: 'a-1' });
    const opened = await gateway.openFile('get_attachment', asked[0]!.ids);
    if (!opened.ok) throw new Error('not opened');
    await expect(readAll(opened.body)).rejects.toThrow();
  });
});

describe('get_file_content', () => {
  it('answers with a link, and opens the file at the address SharePoint gives, without the token', async () => {
    const { gateway, asked, seen } = person();
    const result = await gateway.callTool('get_file_content', { driveId: DRIVE_ID, itemId: '01ABC' });
    expect(result.structuredContent).toEqual({ fileName: 'Kontrakt.pdf', contentType: 'application/pdf', sizeBytes: PDF.byteLength, ...LINK });
    expect(asked[0]!.tool).toBe('get_file_content');
    const opened = await gateway.openFile('get_file_content', asked[0]!.ids);
    if (!opened.ok) throw new Error(JSON.stringify(opened.result));
    expect((await readAll(opened.body)).equals(PDF)).toBe(true);
    const download = seen.find(entry => entry.url === DOWNLOAD)!;
    expect(download.authorization).toBeNull();
  });

  it('gives the length of the download itself, not the size Graph gives', async () => {
    const { gateway, asked } = person({ item: { size: 999_999 } });
    await gateway.callTool('get_file_content', { itemId: '01ABC' });
    const opened = await gateway.openFile('get_file_content', asked[0]!.ids);
    if (!opened.ok) throw new Error(JSON.stringify(opened.result));
    expect(opened.sizeBytes).toBe(PDF.byteLength);
  });

  it('opens nothing at an address outside SharePoint', async () => {
    const { gateway, asked, seen } = person({ download: 'https://attacker.example.com/file' });
    await gateway.callTool('get_file_content', { itemId: '01ABC' });
    const opened = await gateway.openFile('get_file_content', asked[0]!.ids);
    expect(opened.ok).toBe(false);
    expect(seen.some(entry => new URL(entry.url).hostname === 'attacker.example.com')).toBe(false);
  });

  it('refuses a folder', async () => {
    const { gateway, asked } = person({ item: { file: undefined, folder: { childCount: 2 } } });
    expect((await gateway.callTool('get_file_content', { itemId: '01ABC' })).content[0]!.text).toBe(REFUSAL_TEXT.not_a_file);
    expect(asked).toHaveLength(0);
  });
});

describe('files on messages', () => {
  it('sends a small file in the request, as a file attachment', async () => {
    const { gateway, seen, route } = person();
    const result = await gateway.callTool('send_mail', {
      subject: 'Faktura',
      body: 'Se bilag',
      to: ['kunde@example.com'],
      fileName: 'Faktura 1042.pdf',
      contentBase64: b64(PDF),
    });
    expect(result.isError).toBeFalsy();
    expect(seen.map(route)).toEqual(['POST /me/sendMail']);
    const sent = JSON.parse(seen[0]!.body.toString('utf8'));
    expect(sent.message.attachments).toEqual([
      { '@odata.type': '#microsoft.graph.fileAttachment', name: 'Faktura 1042.pdf', contentType: 'application/pdf', contentBytes: b64(PDF) },
    ]);
  });

  it('sends a large file through a draft and an upload session, then sends the draft', async () => {
    // Over 3 MB, and more than one piece.
    const big = Buffer.concat([PDF, Buffer.alloc(Math.max(MAX_INLINE_ATTACHMENT_BYTES, UPLOAD_PIECE_BYTES) + 10)]);
    const { gateway, seen, route } = person();
    const result = await gateway.callTool('send_mail', { subject: 'Tegninger', body: 'Her', to: ['a@example.com'], fileName: 'big.pdf', contentBase64: b64(big) });
    expect(result.isError).toBeFalsy();
    const graphRoutes = seen.filter(entry => new URL(entry.url).origin === 'https://graph.microsoft.com').map(route);
    expect(graphRoutes).toEqual(['POST /me/messages', 'POST /me/messages/draft-1/attachments/createUploadSession', 'POST /me/messages/draft-1/send']);
    const pieces = seen.filter(entry => entry.url === MAIL_SESSION);
    expect(pieces).toHaveLength(Math.ceil(big.byteLength / UPLOAD_PIECE_BYTES));
    expect(pieces.every(piece => piece.authorization === null)).toBe(true);
    expect(Buffer.concat(pieces.map(piece => piece.body)).equals(big)).toBe(true);
    expect(pieces[0]!.contentRange).toBe(`bytes 0-${UPLOAD_PIECE_BYTES - 1}/${big.byteLength}`);
  });

  it('deletes the unsent draft again and sends nothing when the file cannot be put on it', async () => {
    const big = Buffer.concat([PDF, Buffer.alloc(MAX_INLINE_ATTACHMENT_BYTES + 10)]);
    const { gateway, seen, route } = person({ pieceStatus: 500 });
    const result = await gateway.callTool('send_mail', { subject: 'x', body: 'y', to: ['a@example.com'], contentBase64: b64(big) });
    expect(result.isError).toBe(true);
    const routes = seen.map(route);
    expect(routes).toContain('DELETE /me/messages/draft-1');
    expect(routes.some(entry => entry.endsWith('/send'))).toBe(false);
  });

  it('writes a draft with a file, and attaches another file only to a draft', async () => {
    const { gateway, seen, route } = person();
    await gateway.callTool('create_draft', { subject: 'Hej', fileName: 'Faktura.pdf', contentBase64: b64(PDF) });
    expect(JSON.parse(seen[0]!.body.toString('utf8')).attachments[0].name).toBe('Faktura.pdf');
    const added = await gateway.callTool('add_draft_attachment', { messageId: 'm-1', fileName: 'kvittering.png', contentBase64: b64(PNG) });
    expect(added.structuredContent).toEqual({ messageId: 'm-1', attachmentId: 'att-1', fileName: 'kvittering.png', contentType: 'image/png', sizeBytes: PNG.byteLength });
    expect(seen.map(route).slice(1)).toEqual(['GET /me/messages/m-1', 'POST /me/messages/m-1/attachments']);
    const sent = person({ message: { isDraft: false } });
    const refused = await sent.gateway.callTool('add_draft_attachment', { messageId: 'm-1', contentBase64: b64(PDF) });
    expect(refused.content[0]!.text).toBe(REFUSAL_TEXT.not_a_draft);
    expect(sent.seen.filter(entry => entry.method !== 'GET')).toHaveLength(0);
  });

  it('refuses a name or type without a file', async () => {
    const { gateway, seen } = person();
    expect((await gateway.callTool('create_draft', { subject: 'Hej', fileName: 'a.pdf' })).content[0]!.text).toBe(REFUSAL_TEXT.content_missing);
    expect(seen).toHaveLength(0);
  });
});

describe('files in drives', () => {
  it('uploads a file over 4 MB in an upload session, piece by piece, without the token', async () => {
    const big = Buffer.concat([DOCX, Buffer.alloc(4 * 1024 * 1024 + 10)]);
    const { gateway, seen, route } = person();
    const result = await gateway.callTool('upload_file', { name: 'Stor.docx', parentId: 'p-1', contentBase64: b64(big) } as GatewayJsonObject);
    expect(result.isError).toBeFalsy();
    expect(result.structuredContent).toEqual({ id: 'new-item', name: 'big.pdf' });
    const session = seen.find(entry => new URL(entry.url).origin === 'https://graph.microsoft.com')!;
    expect(route(session)).toBe('POST /me/drive/items/p-1:/Stor.docx:/createUploadSession');
    expect(JSON.parse(session.body.toString('utf8'))).toEqual({ item: { '@microsoft.graph.conflictBehavior': 'fail' } });
    const pieces = seen.filter(entry => entry.url === DRIVE_SESSION);
    expect(pieces.every(piece => piece.authorization === null)).toBe(true);
    expect(Buffer.concat(pieces.map(piece => piece.body)).equals(big)).toBe(true);
  });

  it('sends no piece to an upload address outside SharePoint and Outlook', async () => {
    const big = Buffer.concat([DOCX, Buffer.alloc(4 * 1024 * 1024 + 10)]);
    for (const sessionUrl of ['https://attacker.example.com/upload', 'http://example-my.sharepoint.com/upload', 'https://outlook.office.com.attacker.example.com/x']) {
      const { gateway, seen } = person({ sessionUrl });
      const result = await gateway.callTool('upload_file', { name: 'Stor.docx', contentBase64: b64(big) });
      expect(result.isError, sessionUrl).toBe(true);
      expect(seen.filter(entry => entry.method === 'PUT'), sessionUrl).toHaveLength(0);
    }
  });

  it('uploads a small PDF with its type read from the file', async () => {
    const { gateway, seen } = person();
    await gateway.callTool('upload_file_version', { itemId: 'i-1', contentBase64: b64(PDF), contentType: 'application/octet-stream' });
    expect(seen).toHaveLength(1);
    expect(seen[0]!.method).toBe('PUT');
    expect(seen[0]!.body.equals(PDF)).toBe(true);
  });
});

describe('the standalone gateway', () => {
  it("opens a file, and gives no Graph text, path or id in openFile's error", async () => {
    const { fetchImpl } = graph({ graphStatus: 404 });
    const gateway = createMicrosoft365Gateway({ accessToken: TOKEN, fetchImpl, fileLinks: async () => LINK });
    const opened = await gateway.openFile('get_attachment', packFileIds({ message: MESSAGE_ID, attachment: ATTACHMENT_ID })!);
    expect(opened.ok).toBe(false);
    if (opened.ok) return;
    const text = JSON.stringify(opened.result);
    expect(opened.result.content[0]!.text).toBe('Microsoft Graph request failed with HTTP 404');
    for (const leak of ['path and ids', 'ErrorItemNotFound', MESSAGE_ID.slice(0, 20), '/me/messages']) expect(text).not.toContain(leak);
    const good = createMicrosoft365Gateway({ accessToken: TOKEN, fetchImpl: graph().fetchImpl, fileLinks: async () => LINK });
    const file = await good.openFile('get_attachment', packFileIds({ message: 'm-1', attachment: 'a-1' })!);
    expect(file.ok).toBe(true);
  });
});
