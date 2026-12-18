/**
 * Files out of and into the person's own mail and drives (delegated access): a mail attachment or a OneDrive or
 * SharePoint file as a link, and a file on a draft or a new message.
 *
 * Out: the bytes never go into an answer. The tool asks the host for a short-lived link (fileLinks, with the file's
 * ids only) and answers with fileReference; a small JPEG or PNG is shown as well. When the link is opened, the host
 * calls the gateway's openFile, and the file is streamed from Microsoft Graph as it arrives: nothing is kept.
 *
 * Every path starts at `/me` or a drive the person reaches, as for every personal tool: Microsoft Graph decides whose
 * mail and files they are, and no input names a user or a mailbox.
 */
import {
  fileReference,
  inlineImage,
  MAX_INLINE_IMAGE_BYTES,
  readStreamUpTo,
  safeFileName,
  type FileLinkRequest,
  type FileLinkResult,
  type FileReference,
  type InlineImage,
} from '../attachments.js';
import type { GraphClient, OpenedStream } from './client.js';
import { packFileIds, unpackFileIds, type CheckedFile } from './files.js';
import { pathSegment } from './path.js';
import { RefusedError } from './personal.js';

/** The host's link maker for one tool: the gateway adds the tool's name. */
export type ToolFileLinks = (file: Omit<FileLinkRequest, 'tool'>) => Promise<FileLinkResult>;

/** A file shown as a link, and a small image of it when it is one. */
export interface LinkedFile {
  reference: FileReference;
  image?: InlineImage;
}

/** A file opened for the gateway's openFile: its bytes as they arrive, and the name, type and size to give it. */
export interface OpenedFile {
  body: ReadableStream<Uint8Array>;
  fileName: string;
  contentType: string;
  sizeBytes?: number;
}

/** A content type in its plain form. */
const CONTENT_TYPE = /^[a-z0-9.+-]+\/[a-z0-9.+-]+$/i;
/** Types a browser runs or renders as a page: given on as application/octet-stream, so the link never opens as a page. */
const ACTIVE_TYPE = /(html|javascript|ecmascript|svg|xml)/i;

/** The content type a file is given on with: the system's, when it is plain and inert, else application/octet-stream. */
function givenOnAs(value: unknown): string {
  const type = typeof value === 'string' ? value.split(';')[0]!.trim().toLowerCase() : '';
  return CONTENT_TYPE.test(type) && !ACTIVE_TYPE.test(type) ? type : 'application/octet-stream';
}

function wholeBytes(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 ? value : undefined;
}

/** A small JPEG or PNG to show next to the link, or none. A failure here never fails the answer: the link is enough. */
async function smallImage(contentType: string, sizeBytes: number | undefined, open: () => Promise<OpenedStream>): Promise<InlineImage | undefined> {
  if (contentType !== 'image/jpeg' && contentType !== 'image/png') return undefined;
  // An attachment's size counts a little of its own record as well.
  if (sizeBytes !== undefined && sizeBytes > MAX_INLINE_IMAGE_BYTES + 4096) return undefined;
  try {
    const stream = await open();
    const bytes = await readStreamUpTo(stream.body, MAX_INLINE_IMAGE_BYTES);
    return bytes ? inlineImage(bytes) : undefined;
  } catch {
    return undefined;
  }
}

async function linked(
  links: ToolFileLinks,
  ids: Record<string, string | undefined>,
  metadata: { fileName: string; contentType: string; sizeBytes?: number },
  open: () => Promise<OpenedStream>,
): Promise<LinkedFile> {
  const packed = packFileIds(ids);
  if (!packed) throw new RefusedError('not_linkable');
  const link = await links({ ids: packed, ...metadata });
  const reference = fileReference(metadata, link);
  const image = await smallImage(metadata.contentType, metadata.sizeBytes, open);
  return image ? { reference, image } : { reference };
}

// ------------------------------------------------------------------------------------------------- mail attachments

const FILE_ATTACHMENT = '#microsoft.graph.fileAttachment';

/** Where a file is in Graph, and its name, type and size as the system gives them, made safe. */
interface FileMetadata {
  path: string;
  fileName: string;
  contentType: string;
  sizeBytes?: number;
}

async function attachmentMetadata(client: GraphClient, messageId: string, attachmentId: string): Promise<FileMetadata> {
  const path = `/me/messages/${pathSegment(messageId, 'messageId')}/attachments/${pathSegment(attachmentId, 'attachmentId')}`;
  const raw = (await client.get<Record<string, unknown>>(path, { $select: 'id,name,contentType,size' })).data;
  const record = raw && typeof raw === 'object' && !Array.isArray(raw) ? raw : {};
  // An attached message or event, or a link to a file in the cloud, has no bytes of its own to give.
  const type = record['@odata.type'];
  if (type !== undefined && type !== FILE_ATTACHMENT) throw new RefusedError('not_a_file');
  const size = wholeBytes(record.size);
  return {
    path,
    fileName: safeFileName(record.name, 'attachment'),
    contentType: givenOnAs(record.contentType),
    ...(size === undefined ? {} : { sizeBytes: size }),
  };
}

/** get_attachment: a mail attachment as a link (and a small image as an image). */
export async function getAttachment(client: GraphClient, input: { messageId: string; attachmentId: string }, links: ToolFileLinks): Promise<LinkedFile> {
  const { path, ...metadata } = await attachmentMetadata(client, input.messageId, input.attachmentId);
  return linked(links, { message: input.messageId, attachment: input.attachmentId }, metadata, () => client.openStream(`${path}/$value`));
}

/** The ids get_attachment gave its link, put together again; undefined when they are not in that form. */
export function attachmentIds(ids: Record<string, string>): { messageId: string; attachmentId: string } | undefined {
  const unpacked = unpackFileIds(ids, ['message', 'attachment']);
  return unpacked ? { messageId: unpacked.message!, attachmentId: unpacked.attachment! } : undefined;
}

/** Opens a mail attachment as a stream. The metadata is read again, so the name is the current one. */
export async function openAttachment(client: GraphClient, input: { messageId: string; attachmentId: string }): Promise<OpenedFile> {
  const { path, sizeBytes: _approximate, ...metadata } = await attachmentMetadata(client, input.messageId, input.attachmentId);
  const stream = await client.openStream(`${path}/$value`);
  // The attachment's size counts its record too; the length of the bytes is the answer's own.
  return { body: stream.body, ...metadata, ...(stream.sizeBytes === undefined ? {} : { sizeBytes: stream.sizeBytes }) };
}

// ------------------------------------------------------------------------------------------------------ drive files

function driveBase(driveId: string | undefined): string {
  return driveId ? `/drives/${pathSegment(driveId, 'driveId')}` : '/me/drive';
}

async function driveItemMetadata(client: GraphClient, driveId: string | undefined, itemId: string): Promise<FileMetadata> {
  const path = `${driveBase(driveId)}/items/${pathSegment(itemId, 'itemId')}`;
  const raw = (await client.get<Record<string, unknown>>(path, { $select: 'id,name,size,file' })).data;
  const record = raw && typeof raw === 'object' && !Array.isArray(raw) ? raw : {};
  const file = record.file;
  if (!file || typeof file !== 'object') throw new RefusedError('not_a_file');
  const size = wholeBytes(record.size);
  return {
    path,
    fileName: safeFileName(record.name, 'file'),
    contentType: givenOnAs((file as { mimeType?: unknown }).mimeType),
    ...(size === undefined ? {} : { sizeBytes: size }),
  };
}

/** Opens a drive item's content: Graph redirects to a pre-authenticated address, which is fetched without the token. */
async function openContent(client: GraphClient, path: string): Promise<OpenedStream> {
  return client.openPreauthenticated(await client.redirectLocation(`${path}/content`));
}

/** get_file_content: a OneDrive or SharePoint file as a link (and a small image as an image). */
export async function getFileContent(client: GraphClient, input: { driveId?: string; itemId: string }, links: ToolFileLinks): Promise<LinkedFile> {
  const { path, ...metadata } = await driveItemMetadata(client, input.driveId, input.itemId);
  return linked(links, { drive: input.driveId, item: input.itemId }, metadata, () => openContent(client, path));
}

/** The ids get_file_content gave its link, put together again; undefined when they are not in that form. */
export function driveFileIds(ids: Record<string, string>): { driveId?: string; itemId: string } | undefined {
  const unpacked = unpackFileIds(ids, ['item'], ['drive']);
  if (!unpacked) return undefined;
  return { itemId: unpacked.item!, ...(unpacked.drive === undefined ? {} : { driveId: unpacked.drive }) };
}

/** Opens a OneDrive or SharePoint file as a stream. The metadata is read again, so the name is the current one. */
export async function openDriveFile(client: GraphClient, input: { driveId?: string; itemId: string }): Promise<OpenedFile> {
  const { path, ...metadata } = await driveItemMetadata(client, input.driveId, input.itemId);
  const stream = await openContent(client, path);
  // The length of the download itself: SharePoint can write fields into an Office file, so Graph's size may differ.
  return {
    body: stream.body,
    fileName: metadata.fileName,
    contentType: metadata.contentType,
    ...(stream.sizeBytes === undefined ? {} : { sizeBytes: stream.sizeBytes }),
  };
}

// ------------------------------------------------------------------------------------------------- upload sessions

/** Pieces of an upload session: a multiple of 320 KiB (OneDrive) and under 4 MB (Outlook). */
export const UPLOAD_PIECE_BYTES = 10 * 320 * 1024;

/** Sends a file to an upload session's address piece by piece; the last answer is the system's. */
export async function sendInPieces(client: GraphClient, session: unknown, bytes: Uint8Array): Promise<unknown> {
  const uploadUrl = session && typeof session === 'object' ? (session as { uploadUrl?: unknown }).uploadUrl : undefined;
  if (typeof uploadUrl !== 'string') throw new Error('Microsoft Graph gave no upload address.');
  let last: unknown = null;
  for (let start = 0; start < bytes.byteLength; start += UPLOAD_PIECE_BYTES) {
    const piece = bytes.subarray(start, Math.min(start + UPLOAD_PIECE_BYTES, bytes.byteLength));
    last = (await client.putUploadSessionPiece(uploadUrl, piece, start, bytes.byteLength)).data;
  }
  return last;
}

// -------------------------------------------------------------------------------------------------- mail with files

/** Files up to this size go on a message in the request itself; larger ones in an upload session (Graph's rule). */
export const MAX_INLINE_ATTACHMENT_BYTES = 3 * 1024 * 1024;

/** A file as a message's attachment in a request body. */
export function fileAttachment(file: CheckedFile): Record<string, unknown> {
  return { '@odata.type': FILE_ATTACHMENT, name: file.fileName, contentType: file.contentType, contentBytes: file.bytes.toString('base64') };
}

/** What the answer says about a file put on a message: never its bytes or name back from Graph. */
export function attachedFile(messageId: string, file: CheckedFile, answer?: unknown): Record<string, unknown> {
  const attachmentId = answer && typeof answer === 'object' ? (answer as { id?: unknown }).id : undefined;
  return {
    messageId,
    ...(typeof attachmentId === 'string' ? { attachmentId } : {}),
    fileName: file.fileName,
    contentType: file.contentType,
    sizeBytes: file.bytes.byteLength,
  };
}

/** Puts a file on a draft that exists: in the request up to 3 MB, else in an upload session. */
export async function attachToMessage(client: GraphClient, messageId: string, file: CheckedFile): Promise<Record<string, unknown>> {
  const base = `/me/messages/${pathSegment(messageId, 'messageId')}/attachments`;
  if (file.bytes.byteLength <= MAX_INLINE_ATTACHMENT_BYTES) {
    return attachedFile(messageId, file, (await client.post(base, fileAttachment(file))).data);
  }
  const session = (await client.post(`${base}/createUploadSession`, {
    AttachmentItem: { attachmentType: 'file', name: file.fileName, size: file.bytes.byteLength, contentType: file.contentType },
  })).data;
  await sendInPieces(client, session, file.bytes);
  return attachedFile(messageId, file);
}
