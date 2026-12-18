/**
 * Files in and out of the person's mail and drives, on top of the shared attachments code (src/attachments.ts).
 *
 * In: a file comes as `contentBase64` (with a name and, if the sender knows it, a content type) and is checked with
 * decodeFileInput: strict base64, the size from its length before anything is decoded. Microsoft 365 takes any kind of
 * file (an Office document, a zip), not only the types the attachments code knows, so a file of another type is taken
 * as well, once its base64 and size have passed; its content type is then the one given (checked for form) or
 * application/octet-stream. A file of a known type gets the type read from its first bytes, never the one given.
 *
 * Out: a file is answered with a link from the host (fileLinks), made from the file's ids. Microsoft Graph's ids are
 * longer than the ids a link takes (at most 8 values of 100 characters from `A-Z a-z 0-9 . _ : -`), so each id is
 * written in that alphabet (any other character as `_` and two hex digits) and cut into pieces: `message0`,
 * `message1`, `attachment0` and so on. openFile puts them together again.
 */
import { Buffer } from 'node:buffer';
import { decodeFileInput, FILE_LINK_ID, FILE_TYPES, MAX_FILE_LINK_IDS, safeFileName, type FileType } from '../attachments.js';

/** Every type the attachments code knows: what a host may fill into a tool that puts a file in (the `file` mark). */
export const ALL_FILE_TYPES: readonly FileType[] = Object.freeze(Object.keys(FILE_TYPES) as FileType[]);

/** The largest file the tools put into a mail or a drive, in bytes. Larger than 4 MB (drive) or 3 MB (mail) goes in an upload session. */
export const MAX_FILE_BYTES = 20 * 1024 * 1024;
/** The longest base64 text of a file within MAX_FILE_BYTES. */
export const MAX_FILE_BASE64 = Math.ceil(MAX_FILE_BYTES / 3) * 4;

/** A file given to a tool was refused before anything was sent. The message is our own and repeats nothing of the input. */
export class FileRefusedError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'FileRefusedError';
  }
}

/** A checked file: its bytes, its content type and a safe name. */
export interface CheckedFile {
  bytes: Buffer;
  contentType: string;
  fileName: string;
}

/** decodeFileInput's refusal for a type outside the list, with every known type accepted. */
const OTHER_TYPE = `The file is not one of the accepted types: ${ALL_FILE_TYPES.join(', ')}.`;
/** A content type as a sender may give it for a file of another type. */
const CONTENT_TYPE = /^[a-z0-9.+-]+\/[a-z0-9.+-]+$/i;

/**
 * Check and decode a file given as base64, of any type, at most `maxBytes`. Throws FileRefusedError when the base64 is
 * not strict, the file is empty or too large, or a content type given for a file of another type is not one.
 */
export function decodeAnyFile(input: { fileName?: string; contentBase64: string; contentType?: string }, maxBytes = MAX_FILE_BYTES): CheckedFile {
  // The given content type is left out here: a known type is read from the bytes.
  const decoded = decodeFileInput({ fileName: input.fileName ?? '', contentBase64: input.contentBase64 }, { maxBytes, types: ALL_FILE_TYPES });
  if (decoded.ok) {
    return { bytes: Buffer.from(decoded.bytes.buffer, decoded.bytes.byteOffset, decoded.bytes.byteLength), contentType: decoded.contentType, fileName: decoded.fileName };
  }
  // Only the type check comes after the base64 and size checks, so a file refused for its type has passed them.
  if (decoded.message !== OTHER_TYPE) throw new FileRefusedError(decoded.message);
  const given = input.contentType?.trim();
  if (given !== undefined && given !== '' && !CONTENT_TYPE.test(given)) throw new FileRefusedError('The given contentType is not a content type.');
  return {
    bytes: Buffer.from(input.contentBase64, 'base64'),
    contentType: given ? given : 'application/octet-stream',
    fileName: safeFileName(input.fileName, 'attachment'),
  };
}

// ------------------------------------------------------------------------------------------------------- link ids

/** Characters kept as they are in a link id; any other is written as `_` and two hex digits. */
const PLAIN = /[A-Za-z0-9.:-]/;
/** The longest piece of one id in a link. */
const PIECE = 100;

function escapeId(value: string): string | undefined {
  let out = '';
  for (const char of value) {
    if (PLAIN.test(char)) out += char;
    else {
      const code = char.codePointAt(0)!;
      if (code > 0xff) return undefined;
      out += `_${code.toString(16).padStart(2, '0')}`;
    }
  }
  return out;
}

function unescapeId(value: string): string | undefined {
  let out = '';
  for (let index = 0; index < value.length; index += 1) {
    const char = value[index]!;
    if (char !== '_') {
      out += char;
      continue;
    }
    const hex = value.slice(index + 1, index + 3);
    if (!/^[0-9a-f]{2}$/.test(hex)) return undefined;
    const decoded = String.fromCharCode(parseInt(hex, 16));
    // One way to write each id: a character that may stand as it is is never escaped.
    if (PLAIN.test(decoded)) return undefined;
    out += decoded;
    index += 2;
  }
  return out;
}

/**
 * The ids of a file as a link takes them: each id escaped and cut into pieces named `<name><n>`. Undefined when they
 * do not fit in MAX_FILE_LINK_IDS pieces (or an id holds a character outside Latin-1).
 */
export function packFileIds(ids: Record<string, string | undefined>): Record<string, string> | undefined {
  const packed: Record<string, string> = {};
  for (const [name, value] of Object.entries(ids)) {
    if (value === undefined) continue;
    const escaped = escapeId(value);
    if (escaped === undefined || escaped === '') return undefined;
    for (let piece = 0; piece * PIECE < escaped.length; piece += 1) packed[`${name}${piece}`] = escaped.slice(piece * PIECE, (piece + 1) * PIECE);
  }
  const entries = Object.entries(packed);
  if (entries.length === 0 || entries.length > MAX_FILE_LINK_IDS) return undefined;
  if (!entries.every(([name, value]) => FILE_LINK_ID.test(name) && FILE_LINK_ID.test(value))) return undefined;
  return packed;
}

/**
 * The ids again from the pieces packFileIds made: `required` names must be there, `optional` ones may be. Undefined
 * for anything else: an unknown or missing piece, a gap, a piece that is not full before the last, or a bad escape.
 */
export function unpackFileIds(
  packed: Record<string, string>,
  required: readonly string[],
  optional: readonly string[] = [],
): Record<string, string> | undefined {
  const names = [...required, ...optional];
  const pieces = new Map<string, string[]>();
  for (const [key, value] of Object.entries(packed)) {
    const match = /^([a-z]+)(\d)$/.exec(key);
    if (!match || !names.includes(match[1]!) || typeof value !== 'string' || !FILE_LINK_ID.test(value)) return undefined;
    const list = pieces.get(match[1]!) ?? [];
    list[Number(match[2])] = value;
    pieces.set(match[1]!, list);
  }
  const out: Record<string, string> = {};
  for (const name of names) {
    const list = pieces.get(name);
    if (!list) {
      if (required.includes(name)) return undefined;
      continue;
    }
    for (let index = 0; index < list.length; index += 1) {
      const piece = list[index];
      if (piece === undefined) return undefined;
      if (index < list.length - 1 && piece.length !== PIECE) return undefined;
    }
    const value = unescapeId(list.join(''));
    if (value === undefined || value === '') return undefined;
    out[name] = value;
  }
  return out;
}
