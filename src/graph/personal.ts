/**
 * Operations on the signed-in person's own mail, calendar and files (delegated access, `/me`).
 *
 * Every path here starts at `/me`, `/drives/{drive}`, `/sites` or `/search/query`, so Microsoft Graph itself decides
 * whose data it is: only what the person can reach in Microsoft 365. No operation takes a user, a mailbox or a
 * calendar owner as input. A few things are refused before anything is changed (RefusedError, a fixed code):
 * changing or deleting something that is not a draft, deleting an event that has left the person's own calendar,
 * moving a sent message to Deleted Items, and moving anything into the recoverable items folders.
 */
import type { GraphClient, GraphQueryValue } from './client.js';
import { GraphHttpError } from '../errors.js';
import { pathSegment } from './path.js';
import { extensionOf, isSpreadsheetName } from '../spreadsheet.js';
import { decodeAnyFile, MAX_FILE_BYTES, type CheckedFile } from './files.js';
import { attachToMessage, fileAttachment, MAX_INLINE_ATTACHMENT_BYTES, sendInPieces } from './personal-files.js';

/** Why a change was refused before anything was sent. The code is the message, and both are fixed. */
export type RefusalCode =
  | 'not_a_draft'
  | 'draft_already_deleted'
  | 'not_own_appointment'
  | 'sent_message_to_deleted_items'
  | 'recoverable_items'
  | 'sender_unverified'
  | 'query_with_unread'
  | 'no_change'
  | 'content_missing'
  | 'content_too_large'
  | 'invalid_value'
  | 'not_text'
  | 'use_read_spreadsheet'
  | 'source_missing'
  | 'not_spreadsheet'
  | 'spreadsheet_format'
  | 'spreadsheet_too_large'
  | 'spreadsheet_unpacked_too_large'
  | 'spreadsheet_invalid'
  | 'sheet_not_found'
  | 'not_a_file'
  | 'not_linkable';

export class RefusedError extends Error {
  readonly code: RefusalCode;
  constructor(code: RefusalCode) {
    super(REFUSAL_TEXT[code]);
    this.name = 'RefusedError';
    this.code = code;
  }
}

/** The fixed text of each refusal: nothing of the input is repeated. */
export const REFUSAL_TEXT: Readonly<Record<RefusalCode, string>> = {
  not_a_draft: 'Refused: the message is not a draft.',
  draft_already_deleted: 'Refused: the draft is already in Deleted Items or the recoverable items.',
  not_own_appointment: 'Refused: only an appointment without attendees that the person organises can be deleted.',
  sent_message_to_deleted_items: 'Refused: a sent message is not moved to Deleted Items.',
  recoverable_items: 'Refused: nothing is moved into the recoverable items folders.',
  sender_unverified: 'Refused: whether the person sent the message could not be verified, so it is not moved to Deleted Items.',
  query_with_unread: 'Refused: unreadOnly cannot be combined with query.',
  no_change: 'Refused: give at least one field to change.',
  content_missing: 'Refused: give the content as text or as contentBase64, not both and not neither.',
  content_too_large: 'Refused: the content is larger than 20 MB.',
  invalid_value: 'Refused: a value is not one the tool takes.',
  not_text: 'Refused: the file is not a text file of at most 1 MB.',
  use_read_spreadsheet: 'Refused: the file is a spreadsheet or a CSV file larger than 1 MB; read it with read_spreadsheet.',
  source_missing: 'Refused: give either a file (itemId, with driveId outside the own OneDrive) or an attachment (messageId and attachmentId).',
  not_spreadsheet: 'Refused: the file is not a spreadsheet (.xlsx, .xlsm, .csv or .tsv).',
  spreadsheet_format: 'Refused: old .xls files, .xlsb files and password-protected workbooks cannot be read; save the file as .xlsx or .csv.',
  spreadsheet_too_large: 'Refused: the spreadsheet is larger than 10 MB.',
  spreadsheet_unpacked_too_large: 'Refused: the workbook unpacks to more than the server reads (128 MB); export the sheet as .csv or split the file.',
  spreadsheet_invalid: 'Refused: the file could not be read as a spreadsheet; it may be damaged.',
  sheet_not_found: 'Refused: the workbook has no sheet by that name or number.',
  not_a_file: 'Refused: it is not a file (an attached message or event, a link to a file in the cloud, or a folder).',
  not_linkable: 'Refused: a link cannot be made for this file; its ids are too long.',
};

/** Largest upload sent in one request (Graph's simple upload); a larger file goes in an upload session. */
export const MAX_UPLOAD_BYTES = 4 * 1024 * 1024;
/** Largest file put into a drive or on a message. */
export { MAX_FILE_BYTES };
/** Largest text read from a file or an attachment. */
export const MAX_TEXT_BYTES = 1024 * 1024;

const MESSAGE_LIST_FIELDS = [
  'id',
  'subject',
  'from',
  'toRecipients',
  'ccRecipients',
  'receivedDateTime',
  'sentDateTime',
  'isRead',
  'isDraft',
  'hasAttachments',
  'importance',
  'flag',
  'bodyPreview',
  'conversationId',
  'parentFolderId',
  'webLink',
].join(',');

const MESSAGE_FIELDS = `${MESSAGE_LIST_FIELDS},bccRecipients,replyTo,body,categories,internetMessageId`;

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

const DRIVE_ITEM_FIELDS = 'id,name,size,file,folder,webUrl,parentReference,createdDateTime,lastModifiedDateTime,lastModifiedBy';

/** File types read as text: by extension, lower case. */
const TEXT_EXTENSIONS = new Set(['txt', 'csv', 'tsv', 'md', 'json', 'xml', 'html', 'htm', 'ics', 'vtt', 'log', 'yaml', 'yml']);
/** Content types read as text. */
const TEXT_TYPE = /^(text\/[a-z0-9.+-]+|application\/(json|xml|csv|x-yaml|yaml))(\s*;.*)?$/i;

/** One Graph id in a path segment. */
function id(value: string, name: string): string {
  return pathSegment(value, name);
}

/** Recipients as Graph takes them: `{ emailAddress: { address } }`. */
function recipients(addresses: readonly string[] | undefined): Array<{ emailAddress: { address: string } }> | undefined {
  if (addresses === undefined) return undefined;
  return addresses.map(address => ({ emailAddress: { address } }));
}

function bodyOf(content: string | undefined, bodyType: string | undefined): { contentType: string; content: string } | undefined {
  if (content === undefined) return undefined;
  return { contentType: contentTypeOf(bodyType), content };
}

function contentTypeOf(bodyType: string | undefined): 'text' | 'html' {
  if (bodyType === undefined || bodyType === 'text') return 'text';
  if (bodyType === 'html') return 'html';
  throw new RefusedError('invalid_value');
}

function oneOf<T extends string>(value: string | undefined, allowed: readonly T[]): T | undefined {
  if (value === undefined) return undefined;
  if ((allowed as readonly string[]).includes(value)) return value as T;
  throw new RefusedError('invalid_value');
}

function defined<T extends Record<string, unknown>>(value: T): Partial<T> {
  return Object.fromEntries(Object.entries(value).filter(([, entry]) => entry !== undefined)) as Partial<T>;
}

/** The Prefer header for a time zone and the body as text. */
function prefer(options: { timeZone?: string; textBody?: boolean }): Record<string, string> | undefined {
  const parts: string[] = [];
  if (options.timeZone) parts.push(`outlook.timezone="${safeHeaderValue(options.timeZone)}"`);
  if (options.textBody) parts.push('outlook.body-content-type="text"');
  return parts.length ? { Prefer: parts.join(', ') } : undefined;
}

/** A value inside a quoted header parameter: printable, no quote or backslash. */
function safeHeaderValue(value: string): string {
  if (!/^[\x20-\x7e]{1,100}$/.test(value) || /["\\]/.test(value)) throw new RefusedError('invalid_value');
  return value;
}

/** An OData string literal: single quotes doubled. */
function odataString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}

/** An ISO 8601 date or date and time, as a person or an AI gives it; refused otherwise. */
function isoDate(value: string): string {
  if (!/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(Z|[+-]\d{2}:\d{2})?)?$/.test(value)) throw new RefusedError('invalid_value');
  return value;
}

/** A time for Graph's dateTimeTimeZone: the local time and its zone (UTC when none is given). */
function dateTimeTimeZone(value: string, timeZone: string | undefined): { dateTime: string; timeZone: string } {
  return { dateTime: isoDate(value), timeZone: timeZone ? safeHeaderValue(timeZone) : 'UTC' };
}

// ---------------------------------------------------------------------------------------------------------------- mail

export interface SearchMailInput {
  query?: string;
  from?: string;
  folder?: string;
  unreadOnly?: boolean;
  receivedAfter?: string;
  receivedBefore?: string;
  top?: number;
  skip?: number;
  hasAttachments?: boolean;
  attachmentType?: string;
}

/** The kinds of attachment search_mail can keep to, by file extension. */
export const ATTACHMENT_TYPES: Readonly<Record<string, readonly string[]>> = {
  spreadsheet: ['xlsx', 'xlsm', 'xltx', 'xltm', 'xls', 'xlsb', 'csv', 'tsv', 'ods'],
  xlsx: ['xlsx', 'xlsm'],
  csv: ['csv', 'tsv'],
  pdf: ['pdf'],
  word: ['docx', 'doc'],
  image: ['png', 'jpg', 'jpeg', 'gif', 'heic', 'webp', 'tif', 'tiff', 'bmp'],
};

/** The fields of an attachment listed without its content. */
const ATTACHMENT_LIST_FIELDS = 'id,name,contentType,size,isInline';

/** How many messages' attachments are listed at once. */
const ATTACHMENT_LOOKUPS_AT_ONCE = 4;

/**
 * Messages in the person's mailbox, newest first: by a search (KQL in `$search`, with sender and dates added to it)
 * or by a filter on sender, dates, unread and attachments. Graph does not take `$search` with `$filter`, so
 * `unreadOnly` with a query is refused. With `attachmentType`, each message found that has attachments has them
 * listed (names, types and sizes, never content), and only the messages with an attachment of that kind are kept,
 * each with those attachments.
 */
export async function searchMail(client: GraphClient, input: SearchMailInput) {
  const path = input.folder ? `/me/mailFolders/${id(input.folder, 'folder')}/messages` : '/me/messages';
  const query: Record<string, GraphQueryValue> = { $select: MESSAGE_LIST_FIELDS, $top: input.top ?? 25 };
  const extensions = input.attachmentType === undefined ? undefined : ATTACHMENT_TYPES[input.attachmentType];
  if (input.attachmentType !== undefined && (!extensions || !Object.prototype.hasOwnProperty.call(ATTACHMENT_TYPES, input.attachmentType))) {
    throw new RefusedError('invalid_value');
  }
  // An attachment of a kind cannot be asked for together with no attachments.
  if (extensions !== undefined && input.hasAttachments === false) throw new RefusedError('invalid_value');
  const withAttachments = input.hasAttachments === true || extensions !== undefined;
  if (input.query !== undefined) {
    if (input.unreadOnly) throw new RefusedError('query_with_unread');
    const parts = [input.query.replace(/"/g, ' ')];
    if (input.from) parts.push(`from:${input.from.replace(/[\s"]/g, '')}`);
    if (input.receivedAfter) parts.push(`received>=${isoDate(input.receivedAfter).slice(0, 10)}`);
    if (input.receivedBefore) parts.push(`received<=${isoDate(input.receivedBefore).slice(0, 10)}`);
    if (withAttachments) parts.push('hasattachment:true');
    else if (input.hasAttachments === false) parts.push('hasattachment:false');
    query.$search = `"${parts.join(' ')}"`;
  } else {
    // A property in $orderby must also be first in $filter, or Graph refuses the filter as inefficient.
    const filter = [`receivedDateTime ge ${isoDate(input.receivedAfter ?? '1900-01-01T00:00:00Z')}`];
    if (input.receivedBefore) filter.push(`receivedDateTime le ${isoDate(input.receivedBefore)}`);
    if (input.from) filter.push(`from/emailAddress/address eq ${odataString(input.from)}`);
    if (input.unreadOnly) filter.push('isRead eq false');
    if (withAttachments) filter.push('hasAttachments eq true');
    else if (input.hasAttachments === false) filter.push('hasAttachments eq false');
    query.$filter = filter.join(' and ');
    query.$orderby = 'receivedDateTime desc';
    if (input.skip) query.$skip = input.skip;
  }
  const data = (await client.get<{ value?: Array<Record<string, unknown>> }>(path, query)).data;
  if (!extensions) return data;
  const messages = Array.isArray(data?.value) ? data.value : [];
  // In the order Graph answered (newest first).
  const kept: Array<Record<string, unknown> | undefined> = new Array(messages.length);
  await eachAtOnce(messages, ATTACHMENT_LOOKUPS_AT_ONCE, async (message, index) => {
    if (message.hasAttachments !== true || typeof message.id !== 'string') return;
    const attachments = await listAttachmentsOf(client, message.id);
    const matching = attachments.filter(attachment => !attachment.isInline && extensions.includes(extensionOf(String(attachment.name ?? ''))));
    if (matching.length) kept[index] = { ...message, attachments: matching };
  });
  return { value: kept.filter(message => message !== undefined), messagesSearched: messages.length };
}

/** A message's attachments without their content. */
export async function listAttachmentsOf(client: GraphClient, messageId: string): Promise<Array<Record<string, unknown>>> {
  const data = (await client.get<{ value?: Array<Record<string, unknown>> }>(`/me/messages/${id(messageId, 'messageId')}/attachments`, {
    $select: ATTACHMENT_LIST_FIELDS,
  })).data;
  return Array.isArray(data?.value) ? data.value : [];
}

/** Runs `work` for every item, at most `atOnce` at a time; the first failure is thrown once all have settled. */
export async function eachAtOnce<T>(items: readonly T[], atOnce: number, work: (item: T, index: number) => Promise<void>): Promise<void> {
  let next = 0;
  let failure: { error: unknown } | undefined;
  const lane = async () => {
    // After a failure no new work starts: a throttled or refused access would fail the same way.
    while (next < items.length && failure === undefined) {
      const index = next;
      next += 1;
      try {
        await work(items[index]!, index);
      } catch (error) {
        failure ??= { error };
      }
    }
  };
  await Promise.all(Array.from({ length: Math.min(atOnce, items.length) }, lane));
  if (failure) throw failure.error;
}

/** One message, the body as text unless html is asked for. */
export async function getMessage(client: GraphClient, messageId: string, bodyType: string | undefined) {
  const text = contentTypeOf(bodyType) === 'text';
  return (await client.request({
    method: 'GET',
    path: `/me/messages/${id(messageId, 'messageId')}`,
    query: { $select: MESSAGE_FIELDS },
    headers: prefer({ textBody: text }),
  })).data;
}

/** The messages of one conversation, oldest first, bodies as text. */
export async function getConversation(client: GraphClient, conversationId: string, top: number | undefined) {
  const response = await client.request<{ value?: Array<{ receivedDateTime?: string }> }>({
    method: 'GET',
    path: '/me/messages',
    query: { $filter: `conversationId eq ${odataString(conversationId)}`, $select: `${MESSAGE_LIST_FIELDS},body`, $top: top ?? 25 },
    headers: prefer({ textBody: true }),
  });
  const value = Array.isArray(response.data?.value) ? [...response.data.value] : [];
  value.sort((a, b) => String(a.receivedDateTime ?? '').localeCompare(String(b.receivedDateTime ?? '')));
  return { value };
}

/** The person's mail folders, or the folders inside one. */
export async function listMailFolders(client: GraphClient, parentFolderId: string | undefined) {
  const path = parentFolderId ? `/me/mailFolders/${id(parentFolderId, 'parentFolderId')}/childFolders` : '/me/mailFolders';
  return (await client.get(path, { $top: 100, $select: 'id,displayName,parentFolderId,childFolderCount,unreadItemCount,totalItemCount' })).data;
}

/** A message's attachments, without their content. */
export async function listAttachments(client: GraphClient, messageId: string) {
  return (await client.get(`/me/messages/${id(messageId, 'messageId')}/attachments`, { $select: 'id,name,contentType,size,isInline' })).data;
}

/** An attachment's text, for a text file of at most 1 MB; refused for anything else. */
export async function getAttachmentText(client: GraphClient, messageId: string, attachmentId: string) {
  const attachment = (await client.get<Record<string, unknown>>(
    `/me/messages/${id(messageId, 'messageId')}/attachments/${id(attachmentId, 'attachmentId')}`,
  )).data;
  const name = typeof attachment?.name === 'string' ? attachment.name : '';
  const contentType = typeof attachment?.contentType === 'string' ? attachment.contentType : '';
  const size = typeof attachment?.size === 'number' ? attachment.size : Number.POSITIVE_INFINITY;
  const bytes = typeof attachment?.contentBytes === 'string' ? attachment.contentBytes : undefined;
  if (spreadsheetForTextTool(name, size)) throw new RefusedError('use_read_spreadsheet');
  if (bytes === undefined || size > MAX_TEXT_BYTES || !isText(name, contentType)) throw new RefusedError('not_text');
  return { id: attachment.id ?? attachmentId, name, contentType, size, text: Buffer.from(bytes, 'base64').toString('utf8') };
}

/** A workbook, or a CSV file too large to read as text: read_spreadsheet reads it instead of the text tools. */
function spreadsheetForTextTool(name: string, size: number): boolean {
  const extension = extensionOf(name);
  if (extension === 'csv' || extension === 'tsv') return size > MAX_TEXT_BYTES;
  return isSpreadsheetName(name);
}

function isText(name: string, contentType: string): boolean {
  const extension = name.includes('.') ? name.split('.').pop()!.toLowerCase() : '';
  return TEXT_TYPE.test(contentType) || TEXT_EXTENSIONS.has(extension);
}

export interface DraftInput {
  subject?: string;
  body?: string;
  bodyType?: string;
  to?: string[];
  cc?: string[];
  bcc?: string[];
  importance?: string;
}

function messageFields(input: DraftInput) {
  return defined({
    subject: input.subject,
    body: bodyOf(input.body, input.bodyType),
    toRecipients: recipients(input.to),
    ccRecipients: recipients(input.cc),
    bccRecipients: recipients(input.bcc),
    importance: oneOf(input.importance, ['low', 'normal', 'high'] as const),
  });
}

/** A file to put on a message, as a tool takes it. */
export interface FileFields {
  fileName?: string;
  contentBase64?: string;
  contentType?: string;
}

/** The file of a mail tool's input, checked, or undefined when none is given. */
export function mailFile(input: FileFields): CheckedFile | undefined {
  if (input.contentBase64 === undefined) {
    if (input.fileName !== undefined || input.contentType !== undefined) throw new RefusedError('content_missing');
    return undefined;
  }
  return decodeAnyFile({ fileName: input.fileName, contentBase64: input.contentBase64, contentType: input.contentType }, MAX_FILE_BYTES);
}

/** A message as Graph answers it, without the content of any attachment it echoes. */
function withoutAttachmentContent(message: unknown): unknown {
  if (!message || typeof message !== 'object' || Array.isArray(message)) return message;
  const { attachments: _attachments, ...rest } = message as Record<string, unknown>;
  return rest;
}

/**
 * A new draft in Drafts, with a file on it when one is given (in the request up to 3 MB, else in an upload session on
 * the new draft). Nothing is sent.
 */
export async function createDraft(client: GraphClient, input: DraftInput, file?: CheckedFile) {
  if (file && file.bytes.byteLength <= MAX_INLINE_ATTACHMENT_BYTES) {
    return withoutAttachmentContent((await client.post('/me/messages', { ...messageFields(input), attachments: [fileAttachment(file)] })).data);
  }
  const draft = (await client.post<{ id?: unknown }>('/me/messages', messageFields(input))).data;
  if (file) {
    if (typeof draft?.id !== 'string') throw new Error('Microsoft Graph gave no id for the new draft.');
    await attachToMessage(client, draft.id, file);
  }
  return draft;
}

/** Puts a file on a draft (in the request up to 3 MB, else in an upload session). Refused for a message that is not a draft. */
export async function addDraftAttachment(client: GraphClient, messageId: string, file: CheckedFile) {
  await assertDraft(client, messageId);
  return attachToMessage(client, messageId, file);
}

/** Refuses unless the message is a draft (read just before the change). */
async function assertDraft(client: GraphClient, messageId: string): Promise<void> {
  const message = (await client.get<{ isDraft?: unknown }>(`/me/messages/${id(messageId, 'messageId')}`, { $select: 'id,isDraft' })).data;
  if (message?.isDraft !== true) throw new RefusedError('not_a_draft');
}

/** Changes a draft's subject, body or recipients. Refused for a message that is not a draft. */
export async function updateDraft(client: GraphClient, messageId: string, input: DraftInput) {
  const fields = messageFields(input);
  if (Object.keys(fields).length === 0) throw new RefusedError('no_change');
  await assertDraft(client, messageId);
  return (await client.patch(`/me/messages/${id(messageId, 'messageId')}`, fields)).data;
}

/** Deletes a draft that has not been sent (it goes to Deleted Items). Refused for a message that is not a draft. */
export async function deleteDraft(client: GraphClient, messageId: string) {
  const messagePath = `/me/messages/${id(messageId, 'messageId')}`;
  // Fail closed: the draft, Deleted Items and the recoverable items folder are read just before. A draft already in one
  // of them is not deleted again (that would delete it for good). A lookup that fails sends nothing; only a recoverable
  // items folder Graph says does not exist (404) counts as one the draft cannot be in.
  const folderId = async (folder: string) =>
    (await client.get<{ id?: unknown }>(`/me/mailFolders/${folder}`, { $select: 'id' })).data?.id;
  const [message, deletedItems, recoverable] = await Promise.all([
    client.get<{ isDraft?: unknown; parentFolderId?: unknown }>(messagePath, { $select: 'id,isDraft,parentFolderId' }).then(r => r.data),
    folderId('deleteditems'),
    folderId('recoverableitemsdeletions').catch((error: unknown) => {
      if (error instanceof GraphHttpError && error.status === 404) return null;
      throw error;
    }),
  ]);
  if (message?.isDraft !== true) throw new RefusedError('not_a_draft');
  const parent = message.parentFolderId;
  if (typeof parent !== 'string' || typeof deletedItems !== 'string' || (recoverable !== null && typeof recoverable !== 'string')) {
    throw new RefusedError('draft_already_deleted');
  }
  if (parent === deletedItems || (recoverable !== null && parent === recoverable)) throw new RefusedError('draft_already_deleted');
  await client.delete(messagePath);
  return { deleted: true, id: messageId };
}

/** A reply as a draft (to the sender, or to everyone). Nothing is sent. */
export async function createReplyDraft(client: GraphClient, messageId: string, comment: string | undefined, replyAll: boolean | undefined) {
  const action = replyAll ? 'createReplyAll' : 'createReply';
  return (await client.post(`/me/messages/${id(messageId, 'messageId')}/${action}`, defined({ comment }))).data;
}

/** A forward as a draft. Nothing is sent. */
export async function createForwardDraft(client: GraphClient, messageId: string, to: string[] | undefined, comment: string | undefined) {
  return (await client.post(`/me/messages/${id(messageId, 'messageId')}/createForward`, defined({ toRecipients: recipients(to), comment }))).data;
}

const RECOVERABLE = /^recoverableitems/i;

/** An e-mail address as given in a message or a profile, lower case; empty when there is none. */
function addressOf(value: unknown): string {
  const address = (value as { emailAddress?: { address?: unknown } } | null | undefined)?.emailAddress?.address;
  return typeof address === 'string' ? address.trim().toLowerCase() : '';
}

/** The person's own addresses: the primary one, the sign-in name and every SMTP alias. */
function ownAddresses(me: { mail?: unknown; userPrincipalName?: unknown; proxyAddresses?: unknown } | null | undefined): Set<string> {
  const own = new Set<string>();
  for (const value of [me?.mail, me?.userPrincipalName]) if (typeof value === 'string' && value.trim()) own.add(value.trim().toLowerCase());
  if (Array.isArray(me?.proxyAddresses)) {
    for (const proxy of me.proxyAddresses) if (typeof proxy === 'string' && /^smtp:/i.test(proxy)) own.add(proxy.slice(5).trim().toLowerCase());
  }
  return own;
}

/**
 * Moves a message to another folder. Deleted Items is a folder like any other (it can be undone), except for a message
 * the person has sent: one that is not a draft and whose sender is the person, wherever it lies now (a sent message
 * moved to Archive first is still sent). Nothing goes into the recoverable items folders. The folders are compared by
 * id, read just before. When a lookup the checks need fails, nothing is moved; only a recoverable items folder that
 * Graph says does not exist (404) is taken as one the destination cannot be.
 */
export async function moveMessage(client: GraphClient, messageId: string, destination: string) {
  const move = await prepareMove(client, messageId, destination);
  return (await client.post(move.path, move.body)).data;
}

type Profile = { mail?: unknown; userPrincipalName?: unknown; proxyAddresses?: unknown } | null | undefined;

/**
 * The lookups that every move in one call shares: the person's own addresses, the well-known folders and each
 * destination's folder id. Read once per call (move_messages) and never kept beyond it.
 */
export interface MoveLookups {
  shared?: Promise<[Profile, unknown, unknown, unknown]>;
  readonly folders: Map<string, Promise<unknown>>;
}

export function newMoveLookups(): MoveLookups {
  return { folders: new Map() };
}

/**
 * Every check of moveMessage, and the request that moves the message, without sending it: the path and body of the
 * POST. Throws RefusedError, or the failed lookup's error, when the message must not be moved.
 */
export async function prepareMove(
  client: GraphClient,
  messageId: string,
  destination: string,
  lookups: MoveLookups = newMoveLookups(),
): Promise<{ path: string; body: { destinationId: string } }> {
  if (RECOVERABLE.test(destination.trim())) throw new RefusedError('recoverable_items');
  const messagePath = `/me/messages/${id(messageId, 'messageId')}`;
  const folderId = (folder: string): Promise<unknown> => {
    let found = lookups.folders.get(folder);
    if (!found) {
      found = client.get<{ id?: unknown }>(`/me/mailFolders/${id(folder, 'folder')}`, { $select: 'id' }).then(r => r.data?.id);
      lookups.folders.set(folder, found);
      // Awaited by the rows that need it; a failure is theirs, never an unhandled rejection.
      found.catch(() => undefined);
    }
    return found;
  };
  lookups.shared ??= Promise.all([
    client.get<NonNullable<Profile>>('/me', { $select: 'mail,userPrincipalName,proxyAddresses' }).then(r => r.data),
    folderId('deleteditems'),
    folderId('sentitems'),
    folderId('recoverableitemsdeletions').catch((error: unknown) => {
      if (error instanceof GraphHttpError && error.status === 404) return null;
      throw error;
    }),
  ]);
  lookups.shared.catch(() => undefined);
  const [message, [me, deletedItems, sentItems, recoverable], target] = await Promise.all([
    client
      .get<{ parentFolderId?: unknown; isDraft?: unknown; from?: unknown; sender?: unknown }>(messagePath, { $select: 'id,parentFolderId,isDraft,from,sender' })
      .then(r => r.data),
    lookups.shared,
    folderId(destination),
  ]);
  if (typeof target !== 'string' || typeof deletedItems !== 'string' || typeof sentItems !== 'string') throw new RefusedError('invalid_value');
  if (recoverable !== null && typeof recoverable !== 'string') throw new RefusedError('invalid_value');
  if (recoverable !== null && target === recoverable) throw new RefusedError('recoverable_items');
  if (target === deletedItems) {
    // Fail closed: to Deleted Items only when it is known who sent the message. That takes the person's profile with at
    // least one address, the message's isDraft and at least one sender address; without all three nothing is moved.
    const own = ownAddresses(me);
    const senders = [addressOf(message?.from), addressOf(message?.sender)].filter(address => address !== '');
    if (own.size === 0 || typeof message?.isDraft !== 'boolean' || senders.length === 0) throw new RefusedError('sender_unverified');
    const sentByPerson = !message.isDraft && senders.some(address => own.has(address));
    if (sentByPerson || message.parentFolderId === sentItems) throw new RefusedError('sent_message_to_deleted_items');
  }
  return { path: `${messagePath}/move`, body: { destinationId: target } };
}

/** Marks a message read or unread, flags it, or sets its categories. */
export async function markMessage(
  client: GraphClient,
  messageId: string,
  input: { isRead?: boolean; flag?: string; categories?: string[] },
) {
  return (await client.patch(`/me/messages/${id(messageId, 'messageId')}`, markFields(input))).data;
}

/** The fields markMessage sends. Throws RefusedError for a value it does not take, or when nothing would change. */
export function markFields(input: { isRead?: boolean; flag?: string; categories?: string[] }) {
  const flag = oneOf(input.flag, ['notFlagged', 'flagged', 'complete'] as const);
  const fields = defined({ isRead: input.isRead, flag: flag ? { flagStatus: flag } : undefined, categories: input.categories });
  if (Object.keys(fields).length === 0) throw new RefusedError('no_change');
  return fields;
}

/** Sends a draft. A sent message cannot be called back. */
export async function sendDraft(client: GraphClient, messageId: string) {
  await client.post(`/me/messages/${id(messageId, 'messageId')}/send`);
  return { sent: true, id: messageId };
}

/**
 * Sends a new message from the person, saved in Sent Items, with a file on it when one is given. A file up to 3 MB
 * goes in the request; a larger one is put on a new draft in an upload session, and the draft is sent. Should putting
 * the file on fail, that draft is deleted again (it was never sent). A sent message cannot be called back.
 */
export async function sendMail(client: GraphClient, input: DraftInput, file?: CheckedFile) {
  if (!file || file.bytes.byteLength <= MAX_INLINE_ATTACHMENT_BYTES) {
    const message = file ? { ...messageFields(input), attachments: [fileAttachment(file)] } : messageFields(input);
    await client.post('/me/sendMail', { message, saveToSentItems: true });
    return { sent: true };
  }
  const draft = (await client.post<{ id?: unknown }>('/me/messages', messageFields(input))).data;
  if (typeof draft?.id !== 'string') throw new Error('Microsoft Graph gave no id for the new draft.');
  const draftId = draft.id;
  try {
    await attachToMessage(client, draftId, file);
  } catch (error) {
    // Only before it is sent: the new draft has had no effect outside the mailbox.
    await client.delete(`/me/messages/${id(draftId, 'messageId')}`).catch(() => undefined);
    throw error;
  }
  await client.post(`/me/messages/${id(draftId, 'messageId')}/send`);
  return { sent: true };
}

/** Replies (to the sender, or to everyone) at once. A sent message cannot be called back. */
export async function reply(client: GraphClient, messageId: string, comment: string, replyAll: boolean | undefined) {
  const action = replyAll ? 'replyAll' : 'reply';
  await client.post(`/me/messages/${id(messageId, 'messageId')}/${action}`, { comment });
  return { sent: true, id: messageId };
}

/** Forwards a message at once. A sent message cannot be called back. */
export async function forward(client: GraphClient, messageId: string, to: string[], comment: string | undefined) {
  await client.post(`/me/messages/${id(messageId, 'messageId')}/forward`, defined({ toRecipients: recipients(to), comment }));
  return { sent: true, id: messageId };
}

/** The automatic reply setting (out of office). */
export async function getAutomaticReplies(client: GraphClient) {
  return (await client.get('/me/mailboxSettings/automaticRepliesSetting')).data;
}

export interface AutomaticRepliesInput {
  status: string;
  internalMessage?: string;
  externalMessage?: string;
  externalAudience?: string;
  start?: string;
  end?: string;
  timeZone?: string;
}

/** Turns the automatic reply on, off or on for a period. Nothing else in the mailbox settings is sent. */
export async function setAutomaticReplies(client: GraphClient, input: AutomaticRepliesInput) {
  const status = oneOf(input.status, ['disabled', 'alwaysEnabled', 'scheduled'] as const);
  const setting = defined({
    status,
    internalReplyMessage: input.internalMessage,
    externalReplyMessage: input.externalMessage,
    externalAudience: oneOf(input.externalAudience, ['none', 'contactsOnly', 'all'] as const),
    scheduledStartDateTime: input.start ? dateTimeTimeZone(input.start, input.timeZone) : undefined,
    scheduledEndDateTime: input.end ? dateTimeTimeZone(input.end, input.timeZone) : undefined,
  });
  await client.patch('/me/mailboxSettings', { automaticRepliesSetting: setting });
  return { automaticRepliesSetting: setting };
}

// ------------------------------------------------------------------------------------------------------------ calendar

/** The person's calendars. */
export async function listCalendars(client: GraphClient) {
  return (await client.get('/me/calendars', { $top: 100, $select: 'id,name,color,isDefaultCalendar,canEdit,owner' })).data;
}

/** Events in a period (recurring ones as single occurrences), in one calendar or the default one. */
/** One event, the body as text. */
export async function getEvent(client: GraphClient, eventId: string, timeZone: string | undefined) {
  return (await client.request({
    method: 'GET',
    path: `/me/events/${id(eventId, 'eventId')}`,
    query: { $select: `${EVENT_FIELDS},body` },
    headers: prefer({ timeZone, textBody: true }),
  })).data;
}

/** Free and busy times for people (the person's colleagues or the person), in slots. */
export async function getSchedule(
  client: GraphClient,
  input: { people: string[]; start: string; end: string; timeZone?: string; intervalMinutes?: number },
) {
  const timeZone = input.timeZone;
  return (await client.request({
    method: 'POST',
    path: '/me/calendar/getSchedule',
    body: defined({
      schedules: input.people,
      startTime: dateTimeTimeZone(input.start, timeZone),
      endTime: dateTimeTimeZone(input.end, timeZone),
      availabilityViewInterval: input.intervalMinutes,
    }),
    headers: prefer({ timeZone }),
  })).data;
}

export interface EventInput {
  subject?: string;
  start?: string;
  end?: string;
  timeZone?: string;
  allDay?: boolean;
  body?: string;
  bodyType?: string;
  location?: string;
  attendees?: string[];
  optionalAttendees?: string[];
  isOnlineMeeting?: boolean;
  showAs?: string;
}

function eventFields(input: EventInput) {
  const attendees =
    input.attendees === undefined && input.optionalAttendees === undefined
      ? undefined
      : [
          ...(input.attendees ?? []).map(address => ({ type: 'required', emailAddress: { address } })),
          ...(input.optionalAttendees ?? []).map(address => ({ type: 'optional', emailAddress: { address } })),
        ];
  return defined({
    subject: input.subject,
    start: input.start ? dateTimeTimeZone(input.start, input.timeZone) : undefined,
    end: input.end ? dateTimeTimeZone(input.end, input.timeZone) : undefined,
    isAllDay: input.allDay,
    body: bodyOf(input.body, input.bodyType),
    location: input.location === undefined ? undefined : { displayName: input.location },
    attendees,
    isOnlineMeeting: input.isOnlineMeeting,
    onlineMeetingProvider: input.isOnlineMeeting ? 'teamsForBusiness' : undefined,
    showAs: oneOf(input.showAs, ['free', 'tentative', 'busy', 'oof', 'workingElsewhere'] as const),
  });
}

/** A new event in the person's calendar. With attendees, Microsoft 365 sends them an invitation at once. */
export async function createEvent(client: GraphClient, input: EventInput & { calendarId?: string }) {
  const request = eventRequest(input);
  return (await client.post(request.path, request.body)).data;
}

/** The request createEvent sends: its path and body. Throws RefusedError for a value it does not take. */
export function eventRequest(input: EventInput & { calendarId?: string }): { path: string; body: Record<string, unknown> } {
  if (!input.subject || !input.start || !input.end) throw new RefusedError('invalid_value');
  const path = input.calendarId ? `/me/calendars/${id(input.calendarId, 'calendarId')}/events` : '/me/events';
  return { path, body: eventFields(input) };
}

/** Changes an event. With attendees, Microsoft 365 sends them the change at once. */
export async function updateEvent(client: GraphClient, eventId: string, input: EventInput) {
  const fields = eventFields(input);
  if (Object.keys(fields).length === 0) throw new RefusedError('no_change');
  return (await client.patch(`/me/events/${id(eventId, 'eventId')}`, fields)).data;
}

/** Answers an invitation: accept, decline or tentative. */
export async function respondToEvent(
  client: GraphClient,
  eventId: string,
  input: { response: string; comment?: string; sendResponse?: boolean },
) {
  const response = oneOf(input.response, ['accept', 'decline', 'tentative'] as const)!;
  const action = response === 'tentative' ? 'tentativelyAccept' : response;
  await client.post(`/me/events/${id(eventId, 'eventId')}/${action}`, defined({ comment: input.comment, sendResponse: input.sendResponse ?? true }));
  return { responded: response, id: eventId };
}

/** Cancels a meeting the person organises; Microsoft 365 sends the cancellation to the attendees at once. */
export async function cancelEvent(client: GraphClient, eventId: string, comment: string | undefined) {
  await client.post(`/me/events/${id(eventId, 'eventId')}/cancel`, defined({ comment }));
  return { cancelled: true, id: eventId };
}

/**
 * Deletes an appointment that never left the person's calendar: the person organises it and it has no attendees
 * (read just before). A meeting is cancelled instead (cancel_event), and an invitation is declined.
 */
export async function deleteEvent(client: GraphClient, eventId: string) {
  const path = `/me/events/${id(eventId, 'eventId')}`;
  const event = (await client.get<{ isOrganizer?: unknown; attendees?: unknown }>(path, { $select: 'id,isOrganizer,attendees' })).data;
  const attendees = Array.isArray(event?.attendees) ? event.attendees.length : -1;
  if (event?.isOrganizer !== true || attendees !== 0) throw new RefusedError('not_own_appointment');
  await client.delete(path);
  return { deleted: true, id: eventId };
}

// --------------------------------------------------------------------------------------------------------------- files

/** Files in OneDrive and SharePoint that the person can open, by Microsoft Search. */
export async function searchFiles(client: GraphClient, query: string, top: number | undefined, from: number | undefined) {
  return (await client.post('/search/query', {
    requests: [
      {
        entityTypes: ['driveItem'],
        query: { queryString: query },
        from: from ?? 0,
        size: top ?? 25,
        fields: ['id', 'name', 'webUrl', 'size', 'lastModifiedDateTime', 'parentReference', 'file', 'folder'],
      },
    ],
  })).data;
}

function driveBase(driveId: string | undefined): string {
  return driveId ? `/drives/${id(driveId, 'driveId')}` : '/me/drive';
}

/** The items in a folder: the person's own OneDrive root when nothing is named. */
export async function listFolder(client: GraphClient, driveId: string | undefined, itemId: string | undefined, top: number | undefined) {
  const folder = itemId ? `items/${id(itemId, 'itemId')}` : 'root';
  return (await client.get(`${driveBase(driveId)}/${folder}/children`, { $select: DRIVE_ITEM_FIELDS, $top: top ?? 100 })).data;
}

/** One file or folder, without its content. */
export async function getFile(client: GraphClient, driveId: string | undefined, itemId: string) {
  return (await client.get(`${driveBase(driveId)}/items/${id(itemId, 'itemId')}`, { $select: DRIVE_ITEM_FIELDS })).data;
}

/**
 * The text of a text file of at most 1 MB. Graph answers the content address with a redirect to a short-lived,
 * pre-authenticated download address at SharePoint; that address is fetched without the access token.
 */
export async function readFileText(client: GraphClient, driveId: string | undefined, itemId: string) {
  const itemPath = `${driveBase(driveId)}/items/${id(itemId, 'itemId')}`;
  const item = (await client.get<Record<string, unknown>>(itemPath, { $select: 'id,name,size,file,webUrl' })).data;
  const name = typeof item?.name === 'string' ? item.name : '';
  const file = item?.file as { mimeType?: unknown } | undefined;
  const mimeType = typeof file?.mimeType === 'string' ? file.mimeType : '';
  const size = typeof item?.size === 'number' ? item.size : Number.POSITIVE_INFINITY;
  if (file && spreadsheetForTextTool(name, size)) throw new RefusedError('use_read_spreadsheet');
  if (!file || size > MAX_TEXT_BYTES || !isText(name, mimeType)) throw new RefusedError('not_text');
  const location = await client.redirectLocation(`${itemPath}/content`);
  const bytes = await client.downloadPreauthenticated(location, MAX_TEXT_BYTES);
  return { id: item.id ?? itemId, name, size, webUrl: item.webUrl, text: bytes.toString('utf8') };
}

/** SharePoint sites the person can reach, by name. */
export async function searchSites(client: GraphClient, query: string) {
  return (await client.get('/sites', { search: query, $select: 'id,name,displayName,webUrl' })).data;
}

/** The document libraries of a site. */
export async function listSiteDrives(client: GraphClient, siteId: string) {
  // A site id holds commas (host,site,web); they are allowed in a path segment.
  return (await client.get(`/sites/${id(siteId, 'siteId')}/drives`, { $select: 'id,name,webUrl,driveType' })).data;
}

/**
 * Content as bytes and its content type: text as UTF-8, or a file as base64 (decodeAnyFile: strict base64, any type,
 * the type of a known one read from its bytes). Exactly one, at most MAX_FILE_BYTES.
 */
function contentOf(text: string | undefined, contentBase64: string | undefined, contentType: string | undefined): { bytes: Buffer; contentType: string } {
  if ((text === undefined) === (contentBase64 === undefined)) throw new RefusedError('content_missing');
  if (text !== undefined) {
    const bytes = Buffer.from(text, 'utf8');
    if (bytes.byteLength > MAX_FILE_BYTES) throw new RefusedError('content_too_large');
    return { bytes, contentType: uploadType(contentType, true) };
  }
  const file = decodeAnyFile({ contentBase64: contentBase64!, contentType }, MAX_FILE_BYTES);
  return { bytes: file.bytes, contentType: file.contentType };
}

/** Sends content to an item path: in one request up to 4 MB, else in an upload session. */
async function sendContent(
  client: GraphClient,
  itemPath: string,
  content: { bytes: Buffer; contentType: string },
  conflictBehavior: 'fail' | 'replace',
) {
  if (content.bytes.byteLength <= MAX_UPLOAD_BYTES) {
    return (await client.upload(`${itemPath}/content`, content.bytes, content.contentType, conflictBehavior === 'fail')).data;
  }
  const session = (await client.post(`${itemPath}/createUploadSession`, { item: { '@microsoft.graph.conflictBehavior': conflictBehavior } })).data;
  return sendInPieces(client, session, content.bytes);
}

/** A file name for a path: no separators, no dot segments, no characters SharePoint refuses. */
function fileName(value: string): string {
  const name = value.trim();
  if (name === '' || name === '.' || name === '..' || name.length > 255 || /[\\/:*?"<>|#%\x00-\x1f]/.test(name)) {
    throw new RefusedError('invalid_value');
  }
  return encodeURIComponent(name);
}

/** A new file in a folder (the OneDrive root when none is named). An existing file of the same name is not replaced. */
export async function uploadFile(
  client: GraphClient,
  input: { name: string; driveId?: string; parentId?: string; text?: string; contentBase64?: string; contentType?: string },
) {
  const content = contentOf(input.text, input.contentBase64, input.contentType);
  const parent = input.parentId ? `items/${id(input.parentId, 'parentId')}` : 'root';
  // `{path}:/{name}:` addresses the new item by its path; `/content` and `/createUploadSession` follow it.
  return sendContent(client, `${driveBase(input.driveId)}/${parent}:/${fileName(input.name)}:`, content, 'fail');
}

/** New content for an existing file: the file gets a new version, and the earlier ones stay in its version history. */
export async function uploadFileVersion(
  client: GraphClient,
  input: { driveId?: string; itemId: string; text?: string; contentBase64?: string; contentType?: string },
) {
  const content = contentOf(input.text, input.contentBase64, input.contentType);
  return sendContent(client, `${driveBase(input.driveId)}/items/${id(input.itemId, 'itemId')}`, content, 'replace');
}

function uploadType(contentType: string | undefined, text: boolean): string {
  if (contentType === undefined) return text ? 'text/plain; charset=utf-8' : 'application/octet-stream';
  if (!/^[a-z0-9.+-]+\/[a-z0-9.+-]+$/i.test(contentType)) throw new RefusedError('invalid_value');
  return contentType;
}

/** A new folder (in the OneDrive root when no parent is named). An existing folder of the same name is not replaced. */
export async function createFolder(client: GraphClient, input: { name: string; driveId?: string; parentId?: string }) {
  fileName(input.name);
  const parent = input.parentId ? `items/${id(input.parentId, 'parentId')}` : 'root';
  return (await client.post(`${driveBase(input.driveId)}/${parent}/children`, {
    name: input.name.trim(),
    folder: {},
    '@microsoft.graph.conflictBehavior': 'fail',
  })).data;
}

/** Renames a file or folder, or moves it to another folder in the same drive. */
export async function moveFile(client: GraphClient, input: { driveId?: string; itemId: string; newName?: string; newParentId?: string }) {
  if (input.newName === undefined && input.newParentId === undefined) throw new RefusedError('no_change');
  if (input.newName !== undefined) fileName(input.newName);
  const parentReference = input.newParentId ? { id: assertIdLike(input.newParentId) } : undefined;
  return (await client.patch(`${driveBase(input.driveId)}/items/${id(input.itemId, 'itemId')}`, defined({ name: input.newName?.trim(), parentReference }))).data;
}

function assertIdLike(value: string): string {
  // The same rule as a path segment: an id, never a path.
  pathSegment(value, 'id');
  return value.trim();
}

// ------------------------------------------------------------------------------------------------------------- profile

/** Who the access belongs to: the person's id, name and addresses. */
export async function getMyProfile(client: GraphClient) {
  return (await client.get('/me', { $select: 'id,displayName,mail,userPrincipalName,preferredLanguage' })).data;
}
