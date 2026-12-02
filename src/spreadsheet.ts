/**
 * Spreadsheets read in memory: .xlsx/.xlsm (Office Open XML, a zip of XML parts) and .csv/.tsv text.
 *
 * Nothing is written to disk, cached or kept: the bytes are given, the rows asked for are returned, and the buffers go
 * with the call. Formulas are never evaluated; a formula cell gives the value Excel saved with it (its cached value),
 * or nothing when none was saved.
 *
 * The zip is read with Node's own zlib, entry by entry and only the parts needed (the workbook, its relationships,
 * the shared strings, the styles and the sheets asked for). Every inflate has a hard output cap
 * (`maxOutputLength`), so a zip bomb stops at the cap whatever sizes the zip claims; the number of entries and the
 * total unpacked size per call are capped as well. Old binary .xls, .xlsb and password-protected workbooks (an OLE
 * compound file, not a zip) are refused with their own reason.
 */
import { inflateRawSync } from 'node:zlib';

/** Largest spreadsheet file read (the file as stored, before unpacking). */
export const MAX_SPREADSHEET_BYTES = 10 * 1024 * 1024;
/** Largest single part unpacked from an .xlsx. */
export const MAX_PART_BYTES = 64 * 1024 * 1024;
/** Largest total unpacked from one .xlsx in one call. */
export const MAX_UNPACKED_BYTES = 128 * 1024 * 1024;
/** Most entries an .xlsx zip may have. */
export const MAX_ZIP_ENTRIES = 5_000;
/** Most rows returned by read_spreadsheet in one call. */
export const MAX_ROWS_PER_CALL = 5_000;
/** Most cells (rows times columns) returned in one call. */
export const MAX_CELLS_PER_CALL = 100_000;
/** Most columns returned. */
export const MAX_COLUMNS = 500;
/** Longest text in one cell (Excel's own limit). */
export const MAX_CELL_CHARS = 32_767;

/** Why a spreadsheet could not be read. The code is the reason, and its text is fixed. */
export type SpreadsheetFailure =
  | 'not_spreadsheet'
  | 'unsupported_format'
  | 'too_large'
  | 'unpacked_too_large'
  | 'invalid_file'
  | 'sheet_not_found';

export class SpreadsheetError extends Error {
  readonly code: SpreadsheetFailure;
  constructor(code: SpreadsheetFailure) {
    super(SPREADSHEET_FAILURE_TEXT[code]);
    this.name = 'SpreadsheetError';
    this.code = code;
  }
}

export const SPREADSHEET_FAILURE_TEXT: Readonly<Record<SpreadsheetFailure, string>> = {
  not_spreadsheet: 'The file is not a spreadsheet (.xlsx, .xlsm, .csv or .tsv).',
  unsupported_format: 'Old .xls files, .xlsb files and password-protected workbooks cannot be read; save the file as .xlsx or .csv.',
  too_large: `The file is larger than ${MAX_SPREADSHEET_BYTES / 1024 / 1024} MB.`,
  unpacked_too_large: `The workbook unpacks to more than ${MAX_UNPACKED_BYTES / 1024 / 1024} MB; export the sheet as .csv or split the file.`,
  invalid_file: 'The file could not be read as a spreadsheet; it may be damaged.',
  sheet_not_found: 'The workbook has no sheet by that name or number.',
};

/** A cell value: text, number, true/false, or a date as ISO 8601 text. Empty cells are null. */
export type CellValue = string | number | boolean | null;

export type SpreadsheetFormat = 'xlsx' | 'csv';

export interface SheetInfo {
  /** 1-based position in the workbook. */
  readonly index: number;
  readonly name: string;
  readonly hidden: boolean;
}

export interface ReadWindow {
  /** The row with the column names (1-based, in the sheet). 0: no header row, the columns are named A, B, C... */
  headerRow?: number;
  /** Data rows to skip (non-empty rows after the header row). */
  offset?: number;
  /** Most data rows to return. */
  limit?: number;
  /** Most cells (rows times columns) to return. */
  maxCells?: number;
  /** Only this area, in A1 notation (e.g. "A1:F200", "B:D", "3:400"). */
  range?: string;
}

export interface SheetRows {
  readonly sheet: string;
  readonly headerRow: number;
  readonly columns: string[];
  readonly rows: CellValue[][];
  /** The row number in the sheet of each returned row. */
  readonly rowNumbers: number[];
  readonly offset: number;
  /** Non-empty data rows in the sheet (or the range), after the header row. */
  readonly totalRows: number;
  /** The offset to ask for next, or null when every row has been returned. */
  readonly nextOffset: number | null;
  /** Why fewer rows were returned than there are: the row limit asked for, or the cell limit. */
  readonly truncated?: 'row_limit' | 'cell_limit' | 'column_limit';
}

export interface Workbook {
  readonly format: SpreadsheetFormat;
  readonly sheets: readonly SheetInfo[];
  /** The rows of a sheet, by name or 1-based number; the first visible sheet when none is given. */
  read(sheet: string | number | undefined, window?: ReadWindow): SheetRows;
}

export interface CsvOptions {
  delimiter?: ',' | ';' | '\t' | '|';
  decimalSeparator?: ',' | '.';
}

const SPREADSHEET_EXTENSIONS = new Set(['xlsx', 'xlsm', 'xltx', 'xltm', 'csv', 'tsv']);
const REFUSED_EXTENSIONS = new Set(['xls', 'xlsb', 'xlt', 'ods', 'numbers']);

/** The lower-case extension of a file name, or empty. */
export function extensionOf(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
}

/** True for a file name this module reads. */
export function isSpreadsheetName(name: string): boolean {
  return SPREADSHEET_EXTENSIONS.has(extensionOf(name));
}

/** True for a spreadsheet this module refuses by its kind (old .xls, .xlsb and the like). */
export function isUnsupportedSpreadsheetName(name: string): boolean {
  return REFUSED_EXTENSIONS.has(extensionOf(name));
}

/**
 * Opens a spreadsheet from its bytes. The kind is told by the content (a zip, an OLE compound file, or text) together
 * with the name; a file of another kind is refused.
 */
export function openSpreadsheet(bytes: Uint8Array, name: string, csv: CsvOptions = {}): Workbook {
  if (bytes.byteLength > MAX_SPREADSHEET_BYTES) throw new SpreadsheetError('too_large');
  const extension = extensionOf(name);
  const zip = bytes.byteLength >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04;
  const ole = bytes.byteLength >= 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;
  // An OLE compound file is an old .xls or a password-protected workbook; the refused kinds are spreadsheets too.
  if (REFUSED_EXTENSIONS.has(extension) || (ole && SPREADSHEET_EXTENSIONS.has(extension))) throw new SpreadsheetError('unsupported_format');
  if (ole) throw new SpreadsheetError('not_spreadsheet');
  if (zip) {
    if (extension === 'csv' || extension === 'tsv') throw new SpreadsheetError('invalid_file');
    return openXlsx(bytes);
  }
  if (extension === 'csv' || extension === 'tsv' || extension === 'txt') {
    return openCsv(bytes, name, extension === 'tsv' && !csv.delimiter ? { ...csv, delimiter: '\t' } : csv);
  }
  throw new SpreadsheetError(SPREADSHEET_EXTENSIONS.has(extension) ? 'invalid_file' : 'not_spreadsheet');
}

// ----------------------------------------------------------------------------------------------------------- the window

interface Area {
  firstRow: number;
  lastRow: number;
  firstColumn: number;
  lastColumn: number;
}

const WHOLE: Area = { firstRow: 1, lastRow: Number.MAX_SAFE_INTEGER, firstColumn: 1, lastColumn: Number.MAX_SAFE_INTEGER };

/** A column's letters as its 1-based number: A = 1, Z = 26, AA = 27. */
export function columnNumber(letters: string): number {
  let value = 0;
  for (const char of letters.toUpperCase()) value = value * 26 + (char.charCodeAt(0) - 64);
  return value;
}

/** A 1-based column number as letters. */
export function columnLetters(column: number): string {
  let letters = '';
  for (let n = column; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
  return letters;
}

/** An area in A1 notation: "A1:F200", "B2", "B:D" or "3:400". Anything else is invalid. */
export function parseRange(range: string | undefined): Area {
  if (range === undefined || range.trim() === '') return WHOLE;
  const text = range.trim().replace(/\$/g, '');
  const cell = /^([A-Za-z]{1,3})?(\d{1,7})?$/;
  const [from, to = from, extra] = text.split(':');
  if (extra !== undefined || from === undefined) throw new RangeError('range');
  const a = cell.exec(from);
  const b = cell.exec(to ?? from);
  if (!a || !b || (!a[1] && !a[2]) || (!b[1] && !b[2])) throw new RangeError('range');
  const area: Area = {
    firstColumn: a[1] ? columnNumber(a[1]) : 1,
    lastColumn: b[1] ? columnNumber(b[1]) : Number.MAX_SAFE_INTEGER,
    firstRow: a[2] ? Number(a[2]) : 1,
    lastRow: b[2] ? Number(b[2]) : Number.MAX_SAFE_INTEGER,
  };
  if (area.firstColumn > 16_384 || area.firstRow < 1 || area.firstRow > area.lastRow || area.firstColumn > area.lastColumn) {
    throw new RangeError('range');
  }
  return area;
}

/** A sheet as a stream of rows: each row's number and its cells by 1-based column. */
type RowSource = (visit: (rowNumber: number, cells: Map<number, CellValue>) => boolean | void) => void;

/**
 * Builds the answer from a stream of rows: the header row, then the non-empty data rows from offset, as many as the
 * limits allow, and how many there are in all.
 */
function windowRows(sheet: string, source: RowSource, window: ReadWindow = {}): SheetRows {
  const area = parseRange(window.range);
  // The header is the first row of the area unless another is named.
  const headerRow = window.headerRow ?? area.firstRow;
  const offset = Math.max(0, Math.floor(window.offset ?? 0));
  const limit = Math.max(0, Math.min(MAX_ROWS_PER_CALL, Math.floor(window.limit ?? 1_000)));
  const maxCells = Math.max(1, Math.min(MAX_CELLS_PER_CALL, Math.floor(window.maxCells ?? MAX_CELLS_PER_CALL)));

  let header: Map<number, CellValue> | undefined;
  const kept: Array<{ rowNumber: number; cells: Map<number, CellValue> }> = [];
  let total = 0;
  let width = 0;
  source((rowNumber, cells) => {
    if (rowNumber < area.firstRow) return;
    if (rowNumber > area.lastRow) return true;
    const inArea = new Map<number, CellValue>();
    for (const [column, value] of cells) {
      if (column >= area.firstColumn && column <= area.lastColumn && value !== null && value !== '') inArea.set(column - area.firstColumn + 1, value);
    }
    if (headerRow > 0 && rowNumber === headerRow) {
      header = inArea;
      for (const column of inArea.keys()) width = Math.max(width, column);
      return;
    }
    if (rowNumber < headerRow || inArea.size === 0) return;
    total += 1;
    if (total > offset && kept.length < limit) {
      kept.push({ rowNumber, cells: inArea });
      for (const column of inArea.keys()) width = Math.max(width, column);
    }
  });

  let truncated: SheetRows['truncated'];
  if (width > MAX_COLUMNS) {
    width = MAX_COLUMNS;
    truncated = 'column_limit';
  }
  const columns = columnNames(header, width, area.firstColumn);
  let returned = kept.length;
  if (width > 0 && returned * width > maxCells) {
    returned = Math.max(1, Math.floor(maxCells / width));
    truncated ??= 'cell_limit';
  }
  const rows = kept.slice(0, returned).map(row => {
    const values: CellValue[] = new Array<CellValue>(width).fill(null);
    for (const [column, value] of row.cells) if (column <= width) values[column - 1] = value;
    return values;
  });
  const next = offset + rows.length;
  if (next < total) truncated ??= 'row_limit';
  else if (truncated === 'cell_limit') truncated = undefined;
  return {
    sheet,
    headerRow,
    columns,
    rows,
    rowNumbers: kept.slice(0, returned).map(row => row.rowNumber),
    offset,
    totalRows: total,
    nextOffset: next < total ? next : null,
    ...(truncated ? { truncated } : {}),
  };
}

/** The column names: the header row's texts, the column letter for an empty one, and " (2)" for a repeated one. */
function columnNames(header: Map<number, CellValue> | undefined, width: number, firstColumn: number): string[] {
  const seen = new Map<string, number>();
  const names: string[] = [];
  for (let column = 1; column <= width; column += 1) {
    const value = header?.get(column);
    let name = value === undefined || value === null ? '' : String(value).replace(/\s+/g, ' ').trim().slice(0, 200);
    if (name === '') name = columnLetters(column + firstColumn - 1);
    const count = (seen.get(name) ?? 0) + 1;
    seen.set(name, count);
    names.push(count === 1 ? name : `${name} (${count})`);
  }
  return names;
}

// -------------------------------------------------------------------------------------------------------------- the zip

interface ZipEntry {
  readonly name: string;
  readonly method: number;
  readonly flags: number;
  readonly compressedSize: number;
  readonly size: number;
  readonly localOffset: number;
}

/** The entries of a zip from its central directory. ZIP64, encrypted and spanned archives are refused. */
function zipEntries(bytes: Uint8Array): Map<string, ZipEntry> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.byteLength - 22; i >= Math.max(0, bytes.byteLength - 22 - 0xffff); i -= 1) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new SpreadsheetError('invalid_file');
  const disk = view.getUint16(eocd + 4, true);
  const count = view.getUint16(eocd + 10, true);
  const directorySize = view.getUint32(eocd + 12, true);
  const directoryOffset = view.getUint32(eocd + 16, true);
  if (disk !== 0 || count === 0xffff || directoryOffset === 0xffffffff) throw new SpreadsheetError('invalid_file');
  if (count > MAX_ZIP_ENTRIES) throw new SpreadsheetError('unpacked_too_large');
  if (directoryOffset + directorySize > eocd) throw new SpreadsheetError('invalid_file');
  const entries = new Map<string, ZipEntry>();
  let at = directoryOffset;
  const decoder = new TextDecoder('utf-8');
  for (let n = 0; n < count; n += 1) {
    if (at + 46 > eocd || view.getUint32(at, true) !== 0x02014b50) throw new SpreadsheetError('invalid_file');
    const flags = view.getUint16(at + 8, true);
    const method = view.getUint16(at + 10, true);
    const compressedSize = view.getUint32(at + 20, true);
    const size = view.getUint32(at + 24, true);
    const nameLength = view.getUint16(at + 28, true);
    const extraLength = view.getUint16(at + 30, true);
    const commentLength = view.getUint16(at + 32, true);
    const localOffset = view.getUint32(at + 42, true);
    if (at + 46 + nameLength > eocd) throw new SpreadsheetError('invalid_file');
    const name = decoder.decode(bytes.subarray(at + 46, at + 46 + nameLength)).replace(/\\/g, '/').replace(/^\/+/, '');
    if (flags & 0x1) throw new SpreadsheetError('unsupported_format');
    if (compressedSize === 0xffffffff || size === 0xffffffff || localOffset === 0xffffffff) throw new SpreadsheetError('invalid_file');
    const key = name.toLowerCase();
    if (!entries.has(key)) entries.set(key, { name, method, flags, compressedSize, size, localOffset });
    at += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

/** Reads entries of one zip, counting what is unpacked against the call's budget. */
class ZipReader {
  private readonly view: DataView;
  private readonly entries: Map<string, ZipEntry>;
  private unpacked = 0;

  constructor(private readonly bytes: Uint8Array) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    this.entries = zipEntries(bytes);
  }

  has(path: string): boolean {
    return this.entries.has(path.toLowerCase());
  }

  /** An entry's content as text (UTF-8), or undefined when the zip has no such entry. */
  text(path: string): string | undefined {
    const entry = this.entries.get(path.toLowerCase());
    if (!entry) return undefined;
    const at = entry.localOffset;
    if (at + 30 > this.bytes.byteLength || this.view.getUint32(at, true) !== 0x04034b50) throw new SpreadsheetError('invalid_file');
    const start = at + 30 + this.view.getUint16(at + 26, true) + this.view.getUint16(at + 28, true);
    const end = start + entry.compressedSize;
    if (end > this.bytes.byteLength) throw new SpreadsheetError('invalid_file');
    const data = this.bytes.subarray(start, end);
    const cap = Math.min(MAX_PART_BYTES, MAX_UNPACKED_BYTES - this.unpacked);
    let content: Buffer;
    if (entry.method === 0) {
      if (data.byteLength > cap) throw new SpreadsheetError('unpacked_too_large');
      content = Buffer.from(data);
    } else if (entry.method === 8) {
      try {
        // The cap holds whatever size the zip claims: zlib stops at maxOutputLength.
        content = inflateRawSync(data, { maxOutputLength: Math.max(1, cap) });
      } catch (error) {
        if (error instanceof RangeError || (error as { code?: string }).code === 'ERR_BUFFER_TOO_LARGE') throw new SpreadsheetError('unpacked_too_large');
        throw new SpreadsheetError('invalid_file');
      }
    } else {
      throw new SpreadsheetError('unsupported_format');
    }
    this.unpacked += content.byteLength;
    return content.toString('utf8');
  }
}

// -------------------------------------------------------------------------------------------------------------- the XML

interface Tag {
  readonly kind: 'open' | 'close' | 'empty';
  /** The local name, without a namespace prefix. */
  readonly name: string;
  readonly attributes: string;
}

/**
 * A small, strict scanner for the XML in a workbook: tags and text, in order. Comments, processing instructions and
 * declarations are skipped; a DOCTYPE is refused (no entity definitions are ever read). Attribute values may hold ">".
 */
function scanXml(xml: string, onTag: (tag: Tag) => void, onText: (text: string) => void): void {
  let at = 0;
  const length = xml.length;
  while (at < length) {
    const lt = xml.indexOf('<', at);
    if (lt < 0) {
      onText(xml.slice(at));
      return;
    }
    if (lt > at) onText(xml.slice(at, lt));
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      if (end < 0) throw new SpreadsheetError('invalid_file');
      at = end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end < 0) throw new SpreadsheetError('invalid_file');
      onText(escapeText(xml.slice(lt + 9, end)));
      at = end + 3;
      continue;
    }
    if (xml.startsWith('<!DOCTYPE', lt) || xml.startsWith('<!doctype', lt)) throw new SpreadsheetError('invalid_file');
    let end = lt + 1;
    let quote = 0;
    for (; end < length; end += 1) {
      const code = xml.charCodeAt(end);
      if (quote !== 0) {
        if (code === quote) quote = 0;
      } else if (code === 34 || code === 39) {
        quote = code;
      } else if (code === 62) {
        break;
      }
    }
    if (end >= length || end - lt > MAX_TAG_CHARS) throw new SpreadsheetError('invalid_file');
    const inner = xml.slice(lt + 1, end);
    at = end + 1;
    if (inner.startsWith('?') || inner.startsWith('!')) continue;
    const closing = inner.startsWith('/');
    const empty = !closing && inner.endsWith('/');
    const body = closing ? inner.slice(1) : empty ? inner.slice(0, -1) : inner;
    const space = body.search(/[\s]/);
    const qualified = space < 0 ? body : body.slice(0, space);
    const colon = qualified.indexOf(':');
    onTag({
      kind: closing ? 'close' : empty ? 'empty' : 'open',
      name: colon < 0 ? qualified : qualified.slice(colon + 1),
      attributes: space < 0 ? '' : body.slice(space),
    });
  }
}

/** CDATA text in the form onText expects (escaped), so every text goes through one decoder. */
function escapeText(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;');
}

/** True for XML whitespace. */
function isSpace(code: number): boolean {
  return code === 32 || code === 9 || code === 10 || code === 13;
}

/**
 * An attribute's value by its local name (a prefix such as r: is ignored), decoded; undefined when absent. A single
 * forward pass over the tag (no regular expression that could backtrack): every step moves on, so the time is linear
 * in the tag's length, whatever it holds.
 */
function attribute(attributes: string, name: string): string | undefined {
  const length = attributes.length;
  let at = 0;
  while (at < length) {
    while (at < length && isSpace(attributes.charCodeAt(at))) at += 1;
    const start = at;
    while (at < length && !isSpace(attributes.charCodeAt(at)) && attributes.charCodeAt(at) !== 61 /* = */) at += 1;
    const key = attributes.slice(start, at);
    while (at < length && isSpace(attributes.charCodeAt(at))) at += 1;
    if (attributes.charCodeAt(at) !== 61) {
      // A name without a value, or a stray character: step past it.
      if (at === start) at += 1;
      continue;
    }
    at += 1;
    while (at < length && isSpace(attributes.charCodeAt(at))) at += 1;
    const quote = attributes[at];
    if (quote !== '"' && quote !== "'") return undefined;
    const end = attributes.indexOf(quote, at + 1);
    if (end < 0) return undefined;
    const local = key.includes(':') ? key.slice(key.indexOf(':') + 1) : key;
    if (local === name) return decodeEntities(attributes.slice(at + 1, end));
    at = end + 1;
  }
  return undefined;
}

/** Longest tag read (name and attributes); real workbooks stay far below. */
const MAX_TAG_CHARS = 64 * 1024;

const NAMED: Readonly<Record<string, string>> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

/** XML entities: the five named ones and character references. Anything else is left as written. */
function decodeEntities(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(/&(#x[0-9a-fA-F]{1,6}|#[0-9]{1,7}|lt|gt|amp|quot|apos);/g, (whole, entity: string) => {
    if (entity.startsWith('#')) {
      const code = entity[1] === 'x' ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10);
      return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : whole;
    }
    return NAMED[entity] ?? whole;
  });
}

/** Excel's escape for characters XML cannot hold: _x000D_ is a carriage return, _x005F_ an underscore. */
function decodeExcelEscapes(text: string): string {
  if (!text.includes('_x')) return text;
  return text.replace(/_x([0-9A-Fa-f]{4})_/g, (_whole, hex: string) => String.fromCharCode(parseInt(hex, 16)));
}

function cellText(text: string): string {
  const value = decodeExcelEscapes(text);
  return value.length > MAX_CELL_CHARS ? value.slice(0, MAX_CELL_CHARS) : value;
}

// ------------------------------------------------------------------------------------------------------------- the xlsx

/** The directory of a part's path: "xl/workbook.xml" is in "xl/". */
function directoryOf(path: string): string {
  const slash = path.lastIndexOf('/');
  return slash < 0 ? '' : path.slice(0, slash + 1);
}

/** A relationship target resolved against the part it belongs to. */
function resolvePart(base: string, target: string): string {
  const parts = (target.startsWith('/') ? target.slice(1) : directoryOf(base) + target).split('/');
  const out: string[] = [];
  for (const part of parts) {
    if (part === '..') out.pop();
    else if (part !== '.' && part !== '') out.push(part);
  }
  return out.join('/');
}

/** The relationships of a part: id, type and target. */
function relationships(zip: ZipReader, part: string): Array<{ id: string; type: string; target: string }> {
  const xml = zip.text(`${directoryOf(part)}_rels/${part.slice(directoryOf(part).length)}.rels`);
  const found: Array<{ id: string; type: string; target: string }> = [];
  if (xml === undefined) return found;
  scanXml(
    xml,
    tag => {
      if (tag.kind === 'close' || tag.name !== 'Relationship') return;
      if (attribute(tag.attributes, 'TargetMode') === 'External') return;
      const id = attribute(tag.attributes, 'Id');
      const type = attribute(tag.attributes, 'Type');
      const target = attribute(tag.attributes, 'Target');
      if (id && type && target) found.push({ id, type, target: resolvePart(part, target) });
    },
    () => undefined,
  );
  return found;
}

/** Built-in number formats that are dates or times. */
const DATE_FORMAT_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58]);

/** True for a custom number format that shows a date or a time. */
function isDateFormat(code: string): boolean {
  const stripped = code
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[(?!h\]|hh\]|m\]|mm\]|s\]|ss\])[^\]]*\]/gi, '')
    .split(';')[0]!;
  return /[dmyhs]/i.test(stripped) && !/^general$/i.test(stripped.trim());
}

interface Styles {
  /** For each cell style index: true when it shows a date or time. */
  readonly dates: boolean[];
}

function readStyles(xml: string | undefined): Styles {
  const dates: boolean[] = [];
  if (xml === undefined) return { dates };
  const custom = new Map<number, string>();
  let inCellXfs = false;
  scanXml(
    xml,
    tag => {
      if (tag.name === 'numFmt' && tag.kind !== 'close') {
        const id = Number(attribute(tag.attributes, 'numFmtId'));
        const code = attribute(tag.attributes, 'formatCode');
        if (Number.isInteger(id) && code !== undefined) custom.set(id, code);
      } else if (tag.name === 'cellXfs') {
        inCellXfs = tag.kind === 'open';
      } else if (inCellXfs && tag.name === 'xf' && tag.kind !== 'close') {
        const id = Number(attribute(tag.attributes, 'numFmtId') ?? '0');
        const code = custom.get(id);
        dates.push(code !== undefined ? isDateFormat(code) : DATE_FORMAT_IDS.has(id));
      }
    },
    () => undefined,
  );
  return { dates };
}

/** Most shared strings read: one for every cell a sheet of the size cap could hold is more than enough. */
const MAX_SHARED_STRINGS = 2_000_000;

function readSharedStrings(xml: string | undefined): string[] {
  const strings: string[] = [];
  if (xml === undefined) return strings;
  let inItem = false;
  let inText = false;
  let phonetic = 0;
  let current = '';
  scanXml(
    xml,
    tag => {
      if (tag.name === 'si') {
        if (tag.kind === 'open') {
          inItem = true;
          current = '';
        } else {
          if (strings.length >= MAX_SHARED_STRINGS) throw new SpreadsheetError('unpacked_too_large');
          strings.push(tag.kind === 'empty' ? '' : cellText(current));
          inItem = false;
        }
      } else if (tag.name === 'rPh') {
        if (tag.kind === 'open') phonetic += 1;
        else if (tag.kind === 'close') phonetic = Math.max(0, phonetic - 1);
      } else if (tag.name === 't' && inItem && phonetic === 0) {
        inText = tag.kind === 'open';
      }
    },
    text => {
      if (inText && current.length <= MAX_CELL_CHARS) current += decodeEntities(text);
    },
  );
  return strings;
}

/** An Excel date serial as ISO 8601 text: a date, a time, or both. */
export function excelDate(serial: number, date1904: boolean): string | number {
  if (!Number.isFinite(serial) || serial < 0 || serial > 2_958_465) return serial;
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  const milliseconds = Math.round(serial * 86_400) * 1000;
  const iso = new Date(epoch + milliseconds).toISOString();
  if (serial < 1 && !date1904) return iso.slice(11, 19);
  return Number.isInteger(serial) ? iso.slice(0, 10) : iso.slice(0, 19);
}

function openXlsx(bytes: Uint8Array): Workbook {
  const zip = new ZipReader(bytes);
  const root = relationships(zip, '');
  const office = root.find(rel => rel.type.endsWith('/officeDocument'));
  const workbookPath = office?.target ?? 'xl/workbook.xml';
  const workbookXml = zip.text(workbookPath);
  if (workbookXml === undefined) throw new SpreadsheetError(zip.has('word/document.xml') || zip.has('ppt/presentation.xml') ? 'not_spreadsheet' : 'invalid_file');

  const rels = relationships(zip, workbookPath);
  const byId = new Map(rels.map(rel => [rel.id, rel]));
  const sheets: Array<SheetInfo & { path: string | undefined }> = [];
  let date1904 = false;
  scanXml(
    workbookXml,
    tag => {
      if (tag.kind === 'close') return;
      if (tag.name === 'workbookPr') {
        const value = attribute(tag.attributes, 'date1904');
        date1904 = value === '1' || value === 'true';
      } else if (tag.name === 'sheet') {
        const name = attribute(tag.attributes, 'name') ?? `Sheet${sheets.length + 1}`;
        const state = attribute(tag.attributes, 'state');
        const rel = byId.get(attribute(tag.attributes, 'id') ?? '');
        // A chart sheet or a dialog sheet has no cells: it is listed, and reads as empty.
        const path = rel && rel.type.endsWith('/worksheet') ? rel.target : undefined;
        sheets.push({ index: sheets.length + 1, name, hidden: state === 'hidden' || state === 'veryHidden', path });
      }
    },
    () => undefined,
  );
  if (sheets.length === 0) throw new SpreadsheetError('invalid_file');

  let strings: string[] | undefined;
  let styles: Styles | undefined;
  const sharedStringsPath = rels.find(rel => rel.type.endsWith('/sharedStrings'))?.target;
  const stylesPath = rels.find(rel => rel.type.endsWith('/styles'))?.target;

  return {
    format: 'xlsx',
    sheets: sheets.map(({ path: _path, ...info }) => info),
    read(sheetRef, window) {
      const sheet = pickSheet(sheets, sheetRef);
      strings ??= readSharedStrings(sharedStringsPath ? zip.text(sharedStringsPath) : undefined);
      styles ??= readStyles(stylesPath ? zip.text(stylesPath) : undefined);
      const xml = sheet.path ? zip.text(sheet.path) : undefined;
      return windowRows(sheet.name, xml === undefined ? () => undefined : sheetRows(xml, strings, styles, date1904), window);
    },
  };
}

function pickSheet<T extends SheetInfo>(sheets: readonly T[], ref: string | number | undefined): T {
  if (ref === undefined || ref === '') {
    const first = sheets.find(sheet => !sheet.hidden) ?? sheets[0];
    if (!first) throw new SpreadsheetError('sheet_not_found');
    return first;
  }
  if (typeof ref === 'number') {
    const found = sheets[ref - 1];
    if (!found) throw new SpreadsheetError('sheet_not_found');
    return found;
  }
  const wanted = ref.trim().toLowerCase();
  const found = sheets.find(sheet => sheet.name.trim().toLowerCase() === wanted);
  if (!found) throw new SpreadsheetError('sheet_not_found');
  return found;
}

/** A worksheet's rows, cell by cell: shared and inline strings, numbers, dates by their style, booleans and errors. */
function sheetRows(xml: string, strings: string[], styles: Styles, date1904: boolean): RowSource {
  return visit => {
    let rowNumber = 0;
    let column = 0;
    let cells = new Map<number, CellValue>();
    let inRow = false;
    let type = '';
    let style = 0;
    let field: 'v' | 't' | '' = '';
    let inInline = false;
    let phonetic = 0;
    let value = '';
    let hasValue = false;
    let stop = false;
    const finishCell = () => {
      if (!hasValue) return;
      cells.set(column, cellValue(type, value, style));
    };
    const cellValue = (t: string, raw: string, s: number): CellValue => {
      switch (t) {
        case 's': {
          const index = Number(raw);
          return Number.isInteger(index) && index >= 0 && index < strings.length ? strings[index]! : null;
        }
        case 'str':
        case 'inlineStr':
          return cellText(raw);
        case 'b':
          return raw.trim() === '1' || raw.trim().toLowerCase() === 'true';
        case 'e':
          return raw.trim();
        case 'd':
          return raw.trim();
        default: {
          const number = Number(raw);
          if (raw.trim() === '' || !Number.isFinite(number)) return raw.trim() === '' ? null : cellText(raw);
          return styles.dates[s] ? excelDate(number, date1904) : number;
        }
      }
    };
    try {
      scanXml(
        xml,
        tag => {
          if (stop) throw STOP;
          switch (tag.name) {
            case 'row':
              if (tag.kind === 'close') {
                inRow = false;
                if (visit(rowNumber, cells) === true) {
                  stop = true;
                  throw STOP;
                }
              } else {
                const r = Number(attribute(tag.attributes, 'r'));
                rowNumber = Number.isInteger(r) && r > 0 ? r : rowNumber + 1;
                column = 0;
                cells = new Map();
                inRow = tag.kind === 'open';
                if (tag.kind === 'empty' && visit(rowNumber, cells) === true) {
                  stop = true;
                  throw STOP;
                }
              }
              break;
            case 'c':
              if (!inRow) break;
              if (tag.kind === 'close') {
                finishCell();
                break;
              }
              {
                const ref = attribute(tag.attributes, 'r');
                const letters = ref ? /^\$?([A-Za-z]{1,3})/.exec(ref)?.[1] : undefined;
                column = letters ? columnNumber(letters) : column + 1;
                type = attribute(tag.attributes, 't') ?? 'n';
                style = Number(attribute(tag.attributes, 's') ?? '0') || 0;
                value = '';
                hasValue = false;
                inInline = false;
              }
              break;
            case 'v':
              field = tag.kind === 'open' ? 'v' : '';
              if (tag.kind === 'open') {
                value = '';
                hasValue = true;
              }
              break;
            case 'is':
              inInline = tag.kind === 'open';
              if (tag.kind === 'open') {
                value = '';
                hasValue = true;
                type = 'inlineStr';
              }
              break;
            case 'rPh':
              if (tag.kind === 'open') phonetic += 1;
              else if (tag.kind === 'close') phonetic = Math.max(0, phonetic - 1);
              break;
            case 't':
              if (inInline && phonetic === 0) field = tag.kind === 'open' ? 't' : '';
              break;
            default:
              break;
          }
        },
        text => {
          if (field !== '' && value.length <= MAX_CELL_CHARS) value += decodeEntities(text);
        },
      );
    } catch (error) {
      if (error !== STOP) throw error;
    }
  };
}

const STOP = Symbol('stop');

// -------------------------------------------------------------------------------------------------------------- the csv

/** The text of a CSV file: UTF-8 (a BOM is dropped), UTF-16 with a BOM, else Windows-1252 as older systems write. */
function decodeCsv(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes.subarray(2));
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes.subarray(2));
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: false }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

const DELIMITERS = [';', '\t', ',', '|'] as const;

/**
 * The delimiter a CSV text uses: of the candidates, the one that splits the first records into the same number of
 * fields (more than one) most consistently, quotes respected.
 */
function detectDelimiter(text: string): ',' | ';' | '\t' | '|' {
  const sample = text.slice(0, 64 * 1024);
  let best: (typeof DELIMITERS)[number] = ',';
  let bestScore = 0;
  for (const candidate of DELIMITERS) {
    const counts: number[] = [];
    for (const record of csvRecords(sample, candidate)) {
      if (record.length === 1 && record[0]!.trim() === '') continue;
      counts.push(record.length);
      if (counts.length >= 20) break;
    }
    if (counts.length === 0) continue;
    const tally = new Map<number, number>();
    for (const count of counts) tally.set(count, (tally.get(count) ?? 0) + 1);
    const [mode, times] = [...tally].sort((a, b) => b[1] - a[1] || b[0] - a[0])[0]!;
    if (mode < 2) continue;
    const score = (times / counts.length) * 1000 + mode;
    if (score > bestScore) {
      best = candidate;
      bestScore = score;
    }
  }
  return best;
}

/** Every record of a CSV text (RFC 4180: quoted fields, doubled quotes, line breaks in quotes). */
function* csvRecords(text: string, delimiter: string): Generator<string[]> {
  let field = '';
  let record: string[] = [];
  let quoted = false;
  let at = 0;
  const length = text.length;
  while (at < length) {
    const char = text[at]!;
    if (quoted) {
      if (char === '"') {
        if (text[at + 1] === '"') {
          if (field.length < MAX_CELL_CHARS) field += '"';
          at += 2;
          continue;
        }
        quoted = false;
      } else if (field.length < MAX_CELL_CHARS) {
        field += char;
      }
      at += 1;
      continue;
    }
    if (char === '"' && field === '') {
      quoted = true;
    } else if (char === delimiter) {
      record.push(field);
      field = '';
    } else if (char === '\n' || char === '\r') {
      record.push(field);
      yield record;
      record = [];
      field = '';
      if (char === '\r' && text[at + 1] === '\n') at += 1;
    } else if (field.length < MAX_CELL_CHARS) {
      field += char;
    }
    at += 1;
  }
  if (field !== '' || record.length > 0) {
    record.push(field);
    yield record;
  }
}

const COMMA_DECIMAL = /^[-+]?(?:\d{1,3}(?:\.\d{3})+|\d+),\d+$/;
const DOT_DECIMAL = /^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)\.\d+$/;

/** The decimal separator most numbers in the first records use; with a tie, the comma after a semicolon delimiter. */
function detectDecimalSeparator(text: string, delimiter: string): ',' | '.' {
  let comma = 0;
  let dot = 0;
  let seen = 0;
  for (const record of csvRecords(text, delimiter)) {
    for (const field of record) {
      const value = field.trim();
      if (COMMA_DECIMAL.test(value)) comma += 1;
      else if (DOT_DECIMAL.test(value)) dot += 1;
    }
    if ((seen += 1) >= 200) break;
  }
  if (comma !== dot) return comma > dot ? ',' : '.';
  return delimiter === ',' ? '.' : ',';
}

/**
 * A field as a number when it is written as one with the file's decimal separator (thousands separators allowed):
 * "1.000,50" with a comma, "1,000.50" with a dot. A number with a leading zero ("0045"), more than 15 digits, or
 * anything around it (a currency, a unit) stays text.
 */
function csvValue(field: string, decimal: ',' | '.'): CellValue {
  const value = field.trim();
  if (value === '') return null;
  const thousands = decimal === ',' ? '.' : ',';
  const pattern =
    decimal === ',' ? /^[-+]?(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?$/ : /^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/;
  if (!pattern.test(value)) return field.length > MAX_CELL_CHARS ? field.slice(0, MAX_CELL_CHARS) : field;
  const plain = value.split(thousands).join('').replace(decimal, '.');
  const digits = plain.replace(/[^0-9]/g, '');
  const integer = plain.replace(/^[-+]/, '').split('.')[0]!;
  if (digits.length > 15 || (integer.length > 1 && integer.startsWith('0'))) return field;
  const number = Number(plain);
  return Number.isFinite(number) ? number : field;
}

function openCsv(bytes: Uint8Array, name: string, options: CsvOptions): Workbook {
  let text = decodeCsv(bytes);
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  if (text.includes('\u0000')) throw new SpreadsheetError('not_spreadsheet');
  // Excel's hint on the first line: "sep=;".
  const hint = /^sep=(.)\r?\n/i.exec(text);
  let delimiter = options.delimiter ?? (hint?.[1] as CsvOptions['delimiter']);
  if (hint) text = text.slice(hint[0].length);
  if (!delimiter || !(DELIMITERS as readonly string[]).includes(delimiter)) delimiter = detectDelimiter(text);
  const decimal = options.decimalSeparator ?? detectDecimalSeparator(text, delimiter);
  const sheetName = name.replace(/\.[^.]*$/, '') || 'csv';
  const sheets: SheetInfo[] = [{ index: 1, name: sheetName, hidden: false }];
  return {
    format: 'csv',
    sheets,
    read(sheetRef, window) {
      const sheet = pickSheet(sheets, sheetRef);
      return windowRows(sheet.name, visit => {
        let rowNumber = 0;
        for (const record of csvRecords(text, delimiter)) {
          rowNumber += 1;
          const cells = new Map<number, CellValue>();
          record.forEach((field, i) => {
            const value = csvValue(field, decimal);
            if (value !== null) cells.set(i + 1, value);
          });
          if (visit(rowNumber, cells) === true) return;
        }
      }, window);
    },
  };
}
