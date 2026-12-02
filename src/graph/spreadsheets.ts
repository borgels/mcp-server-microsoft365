/**
 * Spreadsheets from the person's mail and files, read in memory (src/spreadsheet.ts) and never kept.
 *
 * read_spreadsheet reads one file or attachment: its sheets, and the rows of one sheet or area, a page at a time.
 * collect_spreadsheet_attachments and collect_spreadsheets_in_folder read many in one call: the rows of every
 * spreadsheet attached to the mail of a period, or lying in a folder, in one table with where each row came from, and
 * a list of the files that were not read and why. Every file is downloaded, read and let go one at a time, and the
 * call stops at fixed limits (files, rows, cells, bytes), saying which one it reached.
 */
import type { GraphClient } from './client.js';
import { DownloadTooLargeError } from './client.js';
import { GraphHttpError } from '../errors.js';
import { pathSegment } from './path.js';
import { eachAtOnce, listAttachmentsOf, RefusedError, type RefusalCode } from './personal.js';
import {
  type CellValue,
  type CsvOptions,
  extensionOf,
  isSpreadsheetName,
  isUnsupportedSpreadsheetName,
  MAX_SPREADSHEET_BYTES,
  openSpreadsheet,
  type SheetInfo,
  SpreadsheetError,
  type SpreadsheetFailure,
  type Workbook,
} from '../spreadsheet.js';

/** Most files one collecting call reads. */
export const MAX_COLLECT_FILES = 100;
/** Most rows one collecting call returns. */
export const MAX_COLLECT_ROWS = 20_000;
/** Most cells one collecting call returns. */
export const MAX_COLLECT_CELLS = 200_000;
/** Most bytes one collecting call downloads. */
export const MAX_COLLECT_BYTES = 100 * 1024 * 1024;
/** Most messages one collecting call looks through. */
export const MAX_COLLECT_MESSAGES = 250;
/** Most items of a folder one collecting call looks through. */
export const MAX_FOLDER_ITEMS = 1_000;

const MESSAGE_PAGE = 50;

/** The refusal for each reason a spreadsheet could not be read. */
const REFUSAL_OF: Readonly<Record<SpreadsheetFailure, RefusalCode>> = {
  not_spreadsheet: 'not_spreadsheet',
  unsupported_format: 'spreadsheet_format',
  too_large: 'spreadsheet_too_large',
  unpacked_too_large: 'spreadsheet_unpacked_too_large',
  invalid_file: 'spreadsheet_invalid',
  sheet_not_found: 'sheet_not_found',
};

function refusal(error: unknown): unknown {
  if (error instanceof SpreadsheetError) return new RefusedError(REFUSAL_OF[error.code]);
  if (error instanceof DownloadTooLargeError) return new RefusedError('spreadsheet_too_large');
  if (error instanceof RangeError && error.message === 'range') return new RefusedError('invalid_value');
  return error;
}

interface Downloaded {
  readonly bytes: Buffer;
  readonly name: string;
}

function driveBase(driveId: string | undefined): string {
  return driveId ? `/drives/${pathSegment(driveId, 'driveId')}` : '/me/drive';
}

/** Refuses a file before it is downloaded: by its name, and by its size when known. */
function checkBeforeDownload(name: string, size: number | undefined): void {
  if (isUnsupportedSpreadsheetName(name)) throw new SpreadsheetError('unsupported_format');
  if (!isSpreadsheetName(name) && extensionOf(name) !== 'txt') throw new SpreadsheetError('not_spreadsheet');
  if (size !== undefined && size > MAX_SPREADSHEET_BYTES) throw new SpreadsheetError('too_large');
}

/** An attachment's bytes: its name, type and size are read first, and its content only when it can be read. */
async function downloadAttachment(client: GraphClient, messageId: string, attachmentId: string): Promise<Downloaded & { size: number }> {
  const path = `/me/messages/${pathSegment(messageId, 'messageId')}/attachments/${pathSegment(attachmentId, 'attachmentId')}`;
  const meta = (await client.get<Record<string, unknown>>(path, { $select: 'id,name,contentType,size' })).data;
  const name = typeof meta?.name === 'string' ? meta.name : '';
  const size = typeof meta?.size === 'number' ? meta.size : undefined;
  if (typeof meta?.['@odata.type'] === 'string' && meta['@odata.type'] !== '#microsoft.graph.fileAttachment') {
    throw new SpreadsheetError('not_spreadsheet');
  }
  checkBeforeDownload(name, size);
  const full = (await client.get<Record<string, unknown>>(path)).data;
  const content = typeof full?.contentBytes === 'string' ? full.contentBytes : undefined;
  if (content === undefined) throw new SpreadsheetError('not_spreadsheet');
  // Base64 is 4 characters for 3 bytes: a content longer than the limit allows is not decoded.
  if (content.length > Math.ceil(MAX_SPREADSHEET_BYTES / 3) * 4 + 4) throw new SpreadsheetError('too_large');
  const bytes = Buffer.from(content, 'base64');
  return { bytes, name, size: bytes.byteLength };
}

/** A drive item's bytes, fetched at the download address Graph redirects to, without the token. */
async function downloadItem(client: GraphClient, itemPath: string, name: string, size: number | undefined): Promise<Downloaded> {
  checkBeforeDownload(name, size);
  const location = await client.redirectLocation(`${itemPath}/content`);
  const bytes = await client.downloadPreauthenticated(location, MAX_SPREADSHEET_BYTES);
  return { bytes, name };
}

export interface ReadSpreadsheetInput {
  driveId?: string;
  itemId?: string;
  messageId?: string;
  attachmentId?: string;
  sheet?: string;
  headerRow?: number;
  range?: string;
  offset?: number;
  limit?: number;
  delimiter?: string;
  decimalSeparator?: string;
}

function csvOptions(input: { delimiter?: string; decimalSeparator?: string }): CsvOptions {
  const delimiter = input.delimiter === 'tab' ? '\t' : input.delimiter;
  if (delimiter !== undefined && ![',', ';', '\t', '|'].includes(delimiter)) throw new RefusedError('invalid_value');
  if (input.decimalSeparator !== undefined && ![',', '.'].includes(input.decimalSeparator)) throw new RefusedError('invalid_value');
  return { delimiter: delimiter as CsvOptions['delimiter'], decimalSeparator: input.decimalSeparator as CsvOptions['decimalSeparator'] };
}

/** A sheet named by its name, or by its number written as one ("2"). */
function sheetRef(sheet: string | undefined, sheets: readonly SheetInfo[]): string | number | undefined {
  if (sheet === undefined) return undefined;
  if (sheets.some(info => info.name.trim().toLowerCase() === sheet.trim().toLowerCase())) return sheet;
  return /^\d{1,4}$/.test(sheet.trim()) ? Number(sheet.trim()) : sheet;
}

/**
 * One spreadsheet, from a file or an attachment: the workbook's sheets, and a page of rows from one sheet (the first
 * visible one unless named) with the column names from its header row.
 */
export async function readSpreadsheet(client: GraphClient, input: ReadSpreadsheetInput) {
  const file = input.itemId !== undefined;
  const attachment = input.messageId !== undefined || input.attachmentId !== undefined;
  if (file === attachment || (attachment && (input.messageId === undefined || input.attachmentId === undefined))) {
    throw new RefusedError('source_missing');
  }
  const csv = csvOptions(input);
  try {
    let downloaded: Downloaded;
    let source: Record<string, unknown>;
    if (file) {
      const itemPath = `${driveBase(input.driveId)}/items/${pathSegment(input.itemId!, 'itemId')}`;
      const item = (await client.get<Record<string, unknown>>(itemPath, { $select: 'id,name,size,file,webUrl,lastModifiedDateTime' })).data;
      const name = typeof item?.name === 'string' ? item.name : '';
      if (!item?.file) throw new SpreadsheetError('not_spreadsheet');
      downloaded = await downloadItem(client, itemPath, name, typeof item.size === 'number' ? item.size : undefined);
      source = { kind: 'file', itemId: item.id ?? input.itemId, name, webUrl: item.webUrl, modified: item.lastModifiedDateTime };
    } else {
      downloaded = await downloadAttachment(client, input.messageId!, input.attachmentId!);
      source = { kind: 'attachment', messageId: input.messageId, attachmentId: input.attachmentId, name: downloaded.name };
    }
    const workbook = openSpreadsheet(downloaded.bytes, downloaded.name, csv);
    const rows = workbook.read(sheetRef(input.sheet, workbook.sheets), {
      headerRow: input.headerRow,
      range: input.range,
      offset: input.offset,
      limit: input.limit,
    });
    return { source, format: workbook.format, sheets: workbook.sheets, ...rows };
  } catch (error) {
    throw refusal(error);
  }
}

// ------------------------------------------------------------------------------------------------------- collecting

/** Why a file in a collecting call was not read. A fixed code; the text says what it means. */
export type NotReadReason = SpreadsheetFailure | 'limit_reached' | 'download_failed';

export const NOT_READ_TEXT: Readonly<Record<NotReadReason, string>> = {
  not_spreadsheet: 'not a spreadsheet',
  unsupported_format: 'old .xls, .xlsb or password-protected: save it as .xlsx or .csv',
  too_large: `larger than ${MAX_SPREADSHEET_BYTES / 1024 / 1024} MB`,
  unpacked_too_large: 'unpacks to more than the server reads',
  invalid_file: 'could not be read; it may be damaged',
  sheet_not_found: 'has no sheet by the name asked for',
  limit_reached: 'not read: the call reached its limit; narrow the period or folder, or raise maxFiles or maxRows',
  download_failed: 'could not be fetched from Microsoft 365',
};

export interface CollectOptions {
  sheet?: string;
  allSheets?: boolean;
  headerRow?: number;
  maxFiles?: number;
  maxRows?: number;
  delimiter?: string;
  decimalSeparator?: string;
}

interface Candidate {
  /** Where the rows came from, as the first columns of each row. */
  readonly sourceValues: CellValue[];
  /** What the files list says about the file. */
  readonly describe: Record<string, unknown>;
  readonly name: string;
  readonly size: number | undefined;
  readonly download: () => Promise<Downloaded>;
}

interface CollectResult {
  columns: string[];
  rows: CellValue[][];
  files: Array<Record<string, unknown>>;
  filesRead: number;
  filesNotRead: number;
  truncated?: 'file_limit' | 'row_limit' | 'cell_limit' | 'byte_limit';
}

/**
 * Reads the candidates one at a time and gathers their rows in one table: the source columns, then the union of the
 * files' column names in the order they are first met. A row has null where its file had no such column.
 */
async function collect(candidates: readonly Candidate[], sourceColumns: readonly string[], options: CollectOptions): Promise<CollectResult> {
  const maxFiles = Math.min(MAX_COLLECT_FILES, Math.max(1, Math.floor(options.maxFiles ?? 30)));
  const maxRows = Math.min(MAX_COLLECT_ROWS, Math.max(1, Math.floor(options.maxRows ?? 5_000)));
  const csv = csvOptions(options);
  const dataColumns: string[] = [];
  const columnIndex = new Map<string, number>();
  const gathered: Array<{ source: CellValue[]; values: Map<number, CellValue> }> = [];
  const files: Array<Record<string, unknown>> = [];
  let downloadedBytes = 0;
  let cells = 0;
  let filesRead = 0;
  let truncated: CollectResult['truncated'];

  const notRead = (candidate: Candidate, reason: NotReadReason, extra: Record<string, unknown> = {}) =>
    files.push({ ...candidate.describe, status: 'not_read', reason, reasonText: NOT_READ_TEXT[reason], ...extra });

  for (const candidate of candidates) {
    if (truncated) {
      notRead(candidate, 'limit_reached');
      continue;
    }
    if (filesRead >= maxFiles || gathered.length >= maxRows) {
      truncated = filesRead >= maxFiles ? 'file_limit' : 'row_limit';
      notRead(candidate, 'limit_reached');
      continue;
    }
    const size = candidate.size ?? 0;
    if (downloadedBytes + Math.min(size, MAX_SPREADSHEET_BYTES) > MAX_COLLECT_BYTES) {
      truncated = 'byte_limit';
      notRead(candidate, 'limit_reached');
      continue;
    }
    let workbook: Workbook;
    try {
      checkBeforeDownload(candidate.name, candidate.size);
      const downloaded = await candidate.download();
      downloadedBytes += downloaded.bytes.byteLength;
      workbook = openSpreadsheet(downloaded.bytes, candidate.name, csv);
    } catch (error) {
      if (error instanceof SpreadsheetError) notRead(candidate, error.code);
      else if (error instanceof DownloadTooLargeError) notRead(candidate, 'too_large');
      else if (error instanceof GraphHttpError) {
        // A throttled or refused access stops the call: the rest would fail the same way.
        if (error.status === 401 || error.status === 403 || error.status === 429) throw error;
        notRead(candidate, 'download_failed', { httpStatus: error.status });
      } else throw error;
      continue;
    }
    const picked = options.allSheets
      ? workbook.sheets.filter(info => !info.hidden).map(info => info.index)
      : [sheetRef(options.sheet, workbook.sheets)];
    let anySheetRead = false;
    for (const ref of picked) {
      let sheetName = '';
      let rowsRead = 0;
      try {
        const remainingRows = maxRows - gathered.length;
        const page = workbook.read(ref, {
          headerRow: options.headerRow,
          limit: remainingRows,
          maxCells: Math.max(1, MAX_COLLECT_CELLS - cells),
        });
        anySheetRead = true;
        sheetName = page.sheet;
        const map = page.columns.map(name => {
          let at = columnIndex.get(name);
          if (at === undefined) {
            at = dataColumns.length;
            dataColumns.push(name);
            columnIndex.set(name, at);
          }
          return at;
        });
        for (const row of page.rows) {
          const width = sourceColumns.length + row.filter(value => value !== null).length;
          if (cells + width > MAX_COLLECT_CELLS) {
            truncated = 'cell_limit';
            break;
          }
          cells += width;
          const values = new Map<number, CellValue>();
          row.forEach((value, i) => {
            if (value !== null) values.set(map[i]!, value);
          });
          gathered.push({ source: [...candidate.sourceValues, sheetName], values });
          rowsRead += 1;
        }
        if (!truncated && page.nextOffset !== null) truncated = page.truncated === 'cell_limit' ? 'cell_limit' : 'row_limit';
        files.push({ ...candidate.describe, status: 'read', sheet: sheetName, rows: rowsRead, totalRows: page.totalRows });
      } catch (error) {
        // A workbook in which no sheet could be read is listed once, as not read; it does not count as read.
        if (!(error instanceof SpreadsheetError)) throw error;
        if (!options.allSheets) notRead(candidate, error.code);
      }
      if (truncated) break;
    }
    if (anySheetRead) filesRead += 1;
    else if (options.allSheets) notRead(candidate, 'sheet_not_found');
  }

  const width = dataColumns.length;
  return {
    columns: [...sourceColumns, 'sheet', ...dataColumns],
    rows: gathered.map(row => {
      const values: CellValue[] = new Array<CellValue>(width).fill(null);
      for (const [at, value] of row.values) values[at] = value;
      return [...row.source, ...values];
    }),
    files,
    filesRead,
    filesNotRead: files.filter(entry => entry.status === 'not_read').length,
    ...(truncated ? { truncated } : {}),
  };
}

/** An e-mail address in a message's from field, lower case; null when there is none. */
function senderOf(message: Record<string, unknown>): string | null {
  const address = (message.from as { emailAddress?: { address?: unknown } } | undefined)?.emailAddress?.address;
  return typeof address === 'string' ? address.trim().toLowerCase() : null;
}

/** An ISO 8601 date or date and time; refused otherwise. */
function isoDate(value: string): string {
  if (!/^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2}(\.\d{1,7})?)?(Z|[+-]\d{2}:\d{2})?)?$/.test(value)) throw new RefusedError('invalid_value');
  return value;
}

export interface CollectAttachmentsInput extends CollectOptions {
  receivedAfter: string;
  receivedBefore?: string;
  from?: string;
  folder?: string;
}

/**
 * The rows of every spreadsheet attached to the person's mail in a period (newest mail first), in one table: sender,
 * received, file name and sheet first, then the files' own columns. Only attachments that are files of a spreadsheet
 * kind are read; the others are not listed.
 */
export async function collectSpreadsheetAttachments(client: GraphClient, input: CollectAttachmentsInput) {
  const path = input.folder ? `/me/mailFolders/${pathSegment(input.folder, 'folder')}/messages` : '/me/messages';
  const filter = [`receivedDateTime ge ${isoDate(input.receivedAfter)}`];
  if (input.receivedBefore) filter.push(`receivedDateTime le ${isoDate(input.receivedBefore)}`);
  if (input.from) filter.push(`from/emailAddress/address eq '${input.from.replace(/'/g, "''")}'`);
  filter.push('hasAttachments eq true');

  const messages: Array<Record<string, unknown>> = [];
  let moreMessages = false;
  for (let skip = 0; skip < MAX_COLLECT_MESSAGES; skip += MESSAGE_PAGE) {
    const page = (await client.get<{ value?: Array<Record<string, unknown>>; '@odata.nextLink'?: unknown }>(path, {
      $select: 'id,subject,from,receivedDateTime,hasAttachments',
      $filter: filter.join(' and '),
      $orderby: 'receivedDateTime desc',
      $top: MESSAGE_PAGE,
      ...(skip ? { $skip: skip } : {}),
    })).data;
    const value = Array.isArray(page?.value) ? page.value : [];
    messages.push(...value);
    // Graph gives a next page's address only when there are more messages.
    const more = typeof page?.['@odata.nextLink'] === 'string';
    if (value.length < MESSAGE_PAGE || !more) break;
    if (skip + MESSAGE_PAGE >= MAX_COLLECT_MESSAGES) moreMessages = true;
  }

  // The attachments of each message, listed without content, in message order.
  const listed: Array<Array<Record<string, unknown>>> = new Array(messages.length);
  await eachAtOnce(messages, 4, async (message, index) => {
    listed[index] = typeof message.id === 'string' ? await listAttachmentsOf(client, message.id) : [];
  });

  const candidates: Candidate[] = [];
  messages.forEach((message, index) => {
    for (const attachment of listed[index] ?? []) {
      const name = typeof attachment.name === 'string' ? attachment.name : '';
      if (attachment.isInline === true || typeof attachment.id !== 'string') continue;
      if (!isSpreadsheetName(name) && !isUnsupportedSpreadsheetName(name)) continue;
      const messageId = String(message.id);
      const attachmentId = attachment.id;
      const sender = senderOf(message);
      const received = typeof message.receivedDateTime === 'string' ? message.receivedDateTime : null;
      candidates.push({
        sourceValues: [sender, received, name],
        describe: { messageId, attachmentId, sender, received, subject: message.subject ?? null, fileName: name },
        name,
        size: typeof attachment.size === 'number' ? attachment.size : undefined,
        download: () => downloadAttachment(client, messageId, attachmentId),
      });
    }
  });

  const result = await collect(candidates, ['sender', 'received', 'fileName'], input);
  return {
    period: { receivedAfter: input.receivedAfter, receivedBefore: input.receivedBefore ?? null },
    messagesSearched: messages.length,
    moreMessages,
    spreadsheetsFound: candidates.length,
    ...result,
  };
}

export interface CollectFolderInput extends CollectOptions {
  driveId?: string;
  itemId?: string;
  modifiedAfter?: string;
  modifiedBefore?: string;
}

/**
 * The rows of every spreadsheet in a folder (by name), in one table: file name, last changed and sheet first, then the
 * files' own columns. Subfolders are not read.
 */
export async function collectSpreadsheetsInFolder(client: GraphClient, input: CollectFolderInput) {
  const base = driveBase(input.driveId);
  const folder = input.itemId ? `items/${pathSegment(input.itemId, 'itemId')}` : 'root';
  const after = input.modifiedAfter ? Date.parse(isoDate(input.modifiedAfter)) : undefined;
  const before = input.modifiedBefore ? Date.parse(isoDate(input.modifiedBefore)) : undefined;

  const items: Array<Record<string, unknown>> = [];
  let moreItems = false;
  let skipToken: string | undefined;
  // A fixed number of pages, even if Graph kept giving a next page.
  for (let pages = 1; ; pages += 1) {
    const page = (await client.get<{ value?: Array<Record<string, unknown>>; '@odata.nextLink'?: unknown }>(`${base}/${folder}/children`, {
      $select: 'id,name,size,file,lastModifiedDateTime',
      $top: 200,
      ...(skipToken ? { $skiptoken: skipToken } : {}),
    })).data;
    items.push(...(Array.isArray(page?.value) ? page.value : []));
    const next = typeof page?.['@odata.nextLink'] === 'string' ? page['@odata.nextLink'] : undefined;
    skipToken = next ? (new URL(next).searchParams.get('$skiptoken') ?? undefined) : undefined;
    if (!skipToken) break;
    if (items.length >= MAX_FOLDER_ITEMS || pages >= MAX_FOLDER_ITEMS / 200) {
      moreItems = true;
      break;
    }
  }

  const candidates: Candidate[] = items
    .filter(item => {
      const name = typeof item.name === 'string' ? item.name : '';
      if (!item.file || typeof item.id !== 'string' || (!isSpreadsheetName(name) && !isUnsupportedSpreadsheetName(name))) return false;
      const modified = typeof item.lastModifiedDateTime === 'string' ? Date.parse(item.lastModifiedDateTime) : Number.NaN;
      if (after !== undefined && !(modified >= after)) return false;
      if (before !== undefined && !(modified <= before)) return false;
      return true;
    })
    .sort((a, b) => String(a.name).localeCompare(String(b.name)))
    .map(item => {
      const name = String(item.name);
      const itemPath = `${base}/items/${pathSegment(String(item.id), 'itemId')}`;
      const size = typeof item.size === 'number' ? item.size : undefined;
      const modified = typeof item.lastModifiedDateTime === 'string' ? item.lastModifiedDateTime : null;
      return {
        sourceValues: [name, modified],
        describe: { itemId: item.id, fileName: name, modified },
        name,
        size,
        download: () => downloadItem(client, itemPath, name, size),
      };
    });

  const result = await collect(candidates, ['fileName', 'modified'], input);
  return { itemsSearched: items.length, moreItems, spreadsheetsFound: candidates.length, ...result };
}
