import {
  GRAPH_DEFAULT_AUTHORITY_HOST,
  GRAPH_DEFAULT_BASE_URL,
  GRAPH_DEFAULT_SCOPE,
  GRAPH_DEFAULT_TIMEOUT_MS,
  GraphClient,
  type GraphClientOptions,
  type GraphQueryValue,
} from './graph/client.js';
import { failureFrom, failureMetadata, GraphHttpError, type FailureMetadata } from './errors.js';

export { failureMetadata } from './errors.js';
import {
  addGroupMember,
  assignLicense,
  createTemporaryAccessPass,
  createUser,
  deleteTemporaryAccessPass,
  listSubscribedSkus,
  pimSelfActivateRole,
  removeGroupMember,
  removeLicense,
  resetPassword,
  setManager,
  setUsageLocation,
  updateUser,
  type UpdateUserInput,
} from './graph/operations.js';
import { BatchRefusedError, batchChangedNothing, batchSummary, MAX_BATCH_ITEMS, type BatchOutcome } from './batch.js';
import {
  addGroupMembers,
  assignLicenses,
  batchInputSchema,
  createEvents,
  createUsers,
  markMessages,
  moveMessages,
  removeGroupMembers,
  updateUsers,
} from './graph/batches.js';
import { pathSegment } from './graph/path.js';
import * as personal from './graph/personal.js';
import { eventListSchema, findMeetingTimesInForm, listEventsInForm, meetingTimesSchema } from './graph/calendar.js';
import type { z } from 'zod/v4';
import { RefusedError } from './graph/personal.js';
import * as spreadsheets from './graph/spreadsheets.js';
import { ProtectedTargetError, protectionPolicyFromEnv, type ProtectionPolicy } from './graph/protection.js';
import { PERSONAL_TOOL_NAMES, personalTools } from './personal-tools.js';
import {
  FILE_LINK_REFUSED,
  FILE_LINKS_UNAVAILABLE,
  fileLinkIdsInForm,
  isFileType,
  safeFileName,
  type FileLinkRequest,
  type FileLinkResult,
  type FileLinks,
  type FileType,
  type InlineImage,
} from './attachments.js';
import { FileRefusedError } from './graph/files.js';
import * as personalFiles from './graph/personal-files.js';

export {
  FILE_LINK_REFUSED,
  FILE_LINKS_UNAVAILABLE,
  FILE_TYPES,
  MAX_INLINE_IMAGE_BYTES,
  type FileLinkRequest,
  type FileLinkResult,
  type FileLinks,
  type FileReference as GatewayFileReference,
  type FileType as GatewayFileType,
} from './attachments.js';

export {
  MICROSOFT365_DELEGATED_PERMISSIONS,
  READ_BY_POST,
  permissionCovers,
  type DelegatedPermission,
} from './personal-tools.js';
export { REFUSAL_TEXT, type RefusalCode } from './graph/personal.js';

export type GatewayRiskLevel = 'read' | 'write' | 'destructive';
export type GatewayJsonValue = string | number | boolean | null | GatewayJsonValue[] | { [key: string]: GatewayJsonValue };
export type GatewayJsonObject = { [key: string]: GatewayJsonValue };

export { MAX_BATCH_ITEMS } from './batch.js';
export type { BatchItemOutcome as GatewayBatchItemOutcome, BatchOutcome as GatewayBatchOutcome, BatchStatus as GatewayBatchStatus } from './batch.js';

/**
 * A batch tool (src/batch.ts): it changes many independent rows in one call. The rows are in the input field
 * `itemsField` (always `items`), 1 to `maxItems` of them (never more than MAX_BATCH_ITEMS, 200). Every row is checked
 * before anything is sent, and a successful answer's `structuredContent` is a GatewayBatchOutcome: counts, and one
 * outcome per row (`ok`, `failed` with a reason, or `unknown`: may have been carried out), tied to its row by `index`.
 *
 * For the host's log: `itemLogFields` names the fields of a row that are safe to log (ids, numbers, dates, enums; never
 * names, e-mail addresses, login names or free text), so the host can write one line per row before it calls the tool,
 * and one outcome per row after it. The call is one call for the host's permission check: the role that may use the
 * tool may use it for every row. Each batch tool does what one single tool does, with the same checks per row.
 */
export interface GatewayBatch {
  readonly itemsField: 'items';
  readonly maxItems: number;
  readonly itemLogFields: readonly string[];
}

/**
 * A tool that puts a file into Microsoft 365 (src/attachments.ts): `field` is the input field that takes the file as
 * base64, `nameField` and `typeField` the fields for its name and content type, each a string in the input schema.
 * `maxBytes` is the largest file, decoded. `types` are the types a host may fill in itself (keys of FILE_TYPES); the
 * tool takes any kind of file from the AI as well (an Office document, a zip). The server checks the file again.
 */
export interface GatewayFileField {
  readonly field: string;
  readonly nameField?: string;
  readonly typeField?: string;
  readonly maxBytes: number;
  readonly types: readonly FileType[];
}

/** An image in an answer (`shown`): base64 JPEG or PNG of at most MAX_INLINE_IMAGE_BYTES. */
export type GatewayImageContent = InlineImage;

export interface GatewayToolDefinition {
  name: string;
  title: string;
  description: string;
  riskLevel: GatewayRiskLevel;
  enabledByDefault: boolean;
  inputSchema: GatewayJsonObject;
  /**
   * The fixed form of the tool's answer (MCP outputSchema), as JSON Schema with an object root, when the tool has one.
   * A successful call then returns its data as `structuredContent` in this form, so a host can list the form and check
   * each answer against it. An answer that does not fit goes on as text only, without structuredContent. Absent for a
   * tool that passes Microsoft Graph's data on as it is.
   */
  outputSchema?: GatewayJsonObject;
  /** Present on a batch tool only (see GatewayBatch). */
  batch?: GatewayBatch;
  /** Present on a tool that puts a file into Microsoft 365 only (see GatewayFileField). */
  file?: GatewayFileField;
}

/**
 * Metadata about a failed call, on an error result whose cause is known: the HTTP status Microsoft Graph answered
 * with, and its request id when a response header gives one as a UUID or hex id. For a host that counts failures
 * without reading their text. Never the response body, Graph's error code or message, or the input.
 */
export type GatewayFailure = FailureMetadata;

export interface GatewayToolResult {
  content: Array<{ type: 'text'; text: string }>;
  structuredContent?: GatewayJsonValue;
  isError?: boolean;
  /** On an error result from Microsoft Graph only (host mode): its HTTP status and request id (see GatewayFailure). */
  failure?: GatewayFailure;
  /**
   * A small image the answer shows (a JPEG or PNG file of at most MAX_INLINE_IMAGE_BYTES, from get_attachment or
   * get_file_content), in MCP content form, for the host to put after `content`. Absent on other answers and on errors.
   */
  shown?: GatewayImageContent[];
}

/**
 * An opened file (openFile), or the error result that stopped it. `body` streams the bytes from Microsoft 365 as they
 * arrive: nothing is read ahead or kept. `fileName` is the file's current name, made safe for a download.
 */
export type GatewayOpenedFile =
  | { ok: true; body: ReadableStream<Uint8Array>; fileName: string; contentType: string; sizeBytes?: number }
  | { ok: false; result: GatewayToolResult };

/** The tools that show a file as a link, and so the tools openFile opens files for. */
export const FILE_LINK_TOOLS: readonly string[] = Object.freeze(['get_attachment', 'get_file_content']);

export interface Microsoft365GatewayOptions extends GraphClientOptions {
  /**
   * Guardrails for reset_password, Temporary Access Pass and group membership.
   * Defaults to the environment (MS_ENABLE_PASSWORD_RESET, MS_ENABLE_TAP,
   * MS_PROTECTED_USERS, MS_PROTECTED_GROUPS); password reset and TAP are refused
   * unless explicitly enabled.
   */
  protection?: Partial<ProtectionPolicy>;
  /**
   * Instance policy from the embedding host. When given, the instance is in
   * host mode: it reads nothing from the environment (no MS_* variable, not
   * even for the protection policy, which then defaults to everything refused),
   * it needs `accessToken` (the host fetches the access for its tenant), write
   * tools are refused unless `enableWrites` is true, and `disabledTools` are
   * left out of `tools` and refused. Errors are fixed texts that carry only the
   * Graph HTTP status, never Graph's own text. A host serving several tenants
   * should always pass it.
   */
  policy?: Microsoft365InstancePolicy;
  /**
   * Short-lived file links. get_attachment and get_file_content call it with the tool's name, the file's ids (1 to 8
   * short, plain values) and its name, type and size, and answer with the host's https link and its expiry instead of
   * the bytes. When the link is opened, the host streams the file with `openFile` and the same tool and ids. Without
   * a hook those tools are refused (FILE_LINKS_UNAVAILABLE).
   */
  fileLinks?: FileLinks;
}

/**
 * Which access the host's token is:
 *   - "application": an app-only access to a tenant (client credentials). The directory tools (users, groups,
 *     licences) are offered.
 *   - "delegated": one person's own access (authorization code, then refresh), for their own mail, calendar and files.
 *     Only the personal tools are offered, and Microsoft Graph keeps them to what that person can reach.
 */
export type Microsoft365Access = 'application' | 'delegated';

/** Policy given by an embedding host for one gateway instance. */
export interface Microsoft365InstancePolicy {
  /** The kind of access the token is, and so which tools are offered. Default "application". */
  access?: Microsoft365Access;
  /** Allow write and destructive tools. Default false. */
  enableWrites?: boolean;
  /** Tools turned off on this instance. Must name gateway tools. */
  disabledTools?: readonly string[];
}

export class GatewayConfigError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'GatewayConfigError';
  }
}

/** One Microsoft Graph request a tool may make: the method and the path, with `{...}` for a value from the input. */
export interface GatewayUpstreamOperation {
  readonly method: 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';
  readonly path: string;
}

/** A tool catalog entry: the gateway definition plus the Graph requests the tool may make. */
export interface GatewayToolCatalogEntry {
  readonly name: string;
  readonly title: string;
  readonly description: string;
  readonly riskLevel: GatewayRiskLevel;
  readonly enabledByDefault: boolean;
  readonly inputSchema: { readonly [key: string]: unknown };
  /** The fixed form of the tool's answer, when it has one (see GatewayToolDefinition.outputSchema). */
  readonly outputSchema?: { readonly [key: string]: unknown };
  /** Present on a batch tool only (see GatewayBatch). */
  readonly batch?: GatewayBatch;
  /** Present on a tool that puts a file into Microsoft 365 only (see GatewayFileField). */
  readonly file?: GatewayFileField;
  readonly upstream: readonly GatewayUpstreamOperation[];
  /**
   * True when the tool can read more than its name says (anything in the
   * directory, chosen by the input). No gateway tool is broad: every read
   * names what it reads (users, groups, licences, the person's own mail,
   * calendar or files).
   */
  readonly broad: boolean;
  /** The access the tool is made for: "application" (the directory tools) or "delegated" (the person's own data). */
  readonly access: Microsoft365Access;
  /** For a delegated tool: the delegated Graph permissions its requests need (the least Microsoft documents), main one first. */
  readonly permissions?: readonly string[];
}

const userRef = { type: 'string', description: 'User object id (GUID) or userPrincipalName.' } satisfies GatewayJsonObject;
const groupRef = { type: 'string', description: 'Group object id (GUID).' } satisfies GatewayJsonObject;
const licenseRef = {
  type: 'string',
  description: 'License as a friendly name (e.g. "E3"), skuPartNumber (e.g. "ENTERPRISEPACK"), or SKU GUID.',
} satisfies GatewayJsonObject;
const readListProps = {
  top: { type: 'number', minimum: 1, maximum: 999 },
  filter: { type: 'string', description: 'OData $filter expression.' },
  select: { type: 'array', items: { type: 'string' } },
  orderby: { type: 'string', description: 'OData $orderby expression.' },
} satisfies Record<string, GatewayJsonObject>;

/** The directory tools (users, groups, licences), made for an app-only access. */
const directoryTools: GatewayToolDefinition[] = [
  {
    name: 'get_user',
    title: 'Get Microsoft 365 user',
    description: 'Fetch one user by object id or userPrincipalName.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: {
      type: 'object',
      required: ['user'],
      properties: { user: userRef, select: { type: 'array', items: { type: 'string' } } },
      additionalProperties: false,
    },
  },
  {
    name: 'list_users',
    title: 'List Microsoft 365 users',
    description: 'List users with optional $top, $filter, $select, and $orderby.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: { type: 'object', properties: { ...readListProps }, additionalProperties: false },
  },
  {
    name: 'list_subscribed_skus',
    title: 'List subscribed SKUs',
    description: 'List tenant subscribed SKUs for license lookup and seat availability.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: { type: 'object', properties: {}, additionalProperties: false },
  },
  {
    name: 'list_groups',
    title: 'List Microsoft 365 groups',
    description: 'List groups with optional $top, $filter, $select, and $orderby.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: { type: 'object', properties: { ...readListProps }, additionalProperties: false },
  },
  {
    name: 'get_group',
    title: 'Get Microsoft 365 group',
    description: 'Fetch one group by object id.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: {
      type: 'object',
      required: ['groupId'],
      properties: { groupId: groupRef, select: { type: 'array', items: { type: 'string' } } },
      additionalProperties: false,
    },
  },
  {
    name: 'list_group_members',
    title: 'List group members',
    description: 'List the members of a group.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: {
      type: 'object',
      required: ['groupId'],
      properties: { groupId: groupRef, top: { type: 'number', minimum: 1, maximum: 999 } },
      additionalProperties: false,
    },
  },
  {
    name: 'get_user_license_details',
    title: 'Get user license details',
    description: 'List the licenses currently assigned to a user.',
    riskLevel: 'read',
    enabledByDefault: true,
    inputSchema: { type: 'object', required: ['user'], properties: { user: userRef }, additionalProperties: false },
  },
  {
    name: 'create_user',
    title: 'Create Microsoft 365 user',
    description: 'Create a user with a generated temporary password. Returns the temporary password.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['displayName', 'userPrincipalName'],
      properties: {
        displayName: { type: 'string' },
        userPrincipalName: { type: 'string' },
        mailNickname: { type: 'string' },
        password: { type: 'string', description: 'Optional. A strong temporary password is generated when omitted.' },
        usageLocation: { type: 'string', description: 'ISO 3166-1 alpha-2 country code, e.g. "DK".' },
        accountEnabled: { type: 'boolean' },
        forceChangePasswordNextSignIn: { type: 'boolean' },
        checkExisting: { type: 'boolean', description: 'Defaults to true: fail if the UPN already exists.' },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'assign_license',
    title: 'Assign license to user',
    description: 'Assign a license, setting usageLocation first when required.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user', 'license'],
      properties: {
        user: userRef,
        license: licenseRef,
        usageLocation: { type: 'string', description: 'ISO 3166-1 alpha-2 country code, set before assignment.' },
        disabledPlans: { type: 'array', items: { type: 'string' } },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'remove_license',
    title: 'Remove license from user',
    description: 'Remove a license from a user.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user', 'license'],
      properties: { user: userRef, license: licenseRef },
      additionalProperties: false,
    },
  },
  {
    name: 'add_group_member',
    title: 'Add group member',
    description: 'Add a user to a group. Idempotent when already a member.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['groupId', 'userId'],
      properties: { groupId: groupRef, userId: userRef },
      additionalProperties: false,
    },
  },
  {
    name: 'remove_group_member',
    title: 'Remove group member',
    description: 'Remove a user from a group. Idempotent when not a member.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['groupId', 'userId'],
      properties: { groupId: groupRef, userId: userRef },
      additionalProperties: false,
    },
  },
  {
    name: 'set_usage_location',
    title: 'Set user usage location',
    description: 'Set a user usageLocation (required before license assignment).',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user', 'usageLocation'],
      properties: { user: userRef, usageLocation: { type: 'string', description: 'ISO 3166-1 alpha-2 country code.' } },
      additionalProperties: false,
    },
  },
  {
    name: 'update_user',
    title: 'Update Microsoft 365 user',
    description:
      'Update attributes on an existing user (PATCH). Use accountEnabled to enable/disable an existing account. Only provided fields change.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user'],
      properties: {
        user: userRef,
        accountEnabled: { type: 'boolean' },
        displayName: { type: 'string' },
        givenName: { type: 'string' },
        surname: { type: 'string' },
        jobTitle: { type: 'string' },
        department: { type: 'string' },
        companyName: { type: 'string' },
        employeeType: { type: 'string' },
        mobilePhone: { type: 'string' },
        streetAddress: { type: 'string' },
        city: { type: 'string' },
        postalCode: { type: 'string' },
        state: { type: 'string' },
        country: { type: 'string' },
        officeLocation: { type: 'string' },
        usageLocation: { type: 'string', description: 'ISO 3166-1 alpha-2 country code.' },
        otherMails: { type: 'array', items: { type: 'string' } },
        businessPhones: { type: 'array', items: { type: 'string' } },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'reset_password',
    title: 'Reset user password',
    description:
      'Give an existing user a new temporary password, which they must change at next sign-in. Returns it once.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user'],
      properties: { user: userRef },
      additionalProperties: false,
    },
  },
  {
    name: 'set_manager',
    title: 'Set user manager',
    description: "Set a user's manager by object id or userPrincipalName.",
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user', 'manager'],
      properties: { user: userRef, manager: userRef },
      additionalProperties: false,
    },
  },
  {
    name: 'create_temporary_access_pass',
    title: 'Create Temporary Access Pass',
    description:
      'Create a Temporary Access Pass (multi-use by default), regenerated until alphanumeric. lifetimeInMinutes is bounded by the tenant TAP policy. Returns the passcode; deliver out-of-band.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user'],
      properties: {
        user: userRef,
        lifetimeInMinutes: { type: 'number', minimum: 10, maximum: 43200 },
        isUsableOnce: { type: 'boolean' },
        startDateTime: { type: 'string', description: 'ISO 8601 activation time (future-dating supported).' },
        requireAlphanumeric: { type: 'boolean', description: 'Default true.' },
        maxAttempts: { type: 'number', minimum: 1, maximum: 20 },
      },
      additionalProperties: false,
    },
  },
  {
    name: 'delete_temporary_access_pass',
    title: 'Delete Temporary Access Pass',
    description: "Delete a user's Temporary Access Pass. With methodId deletes that pass; otherwise deletes all.",
    riskLevel: 'destructive',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['user'],
      properties: { user: userRef, methodId: { type: 'string' } },
      additionalProperties: false,
    },
  },
  {
    name: 'activate_pim_role',
    title: 'Activate PIM role (self)',
    description:
      'Just-in-time PIM elevation: the delegated caller self-activates one of their own eligible directory roles for a bounded window (e.g. Authentication Administrator for TAP). Requires a delegated token; fails if not eligible.',
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: {
      type: 'object',
      required: ['roleDefinitionId'],
      properties: {
        roleDefinitionId: { type: 'string', description: 'Role definition/template GUID to activate.' },
        duration: { type: 'string', description: 'ISO 8601 duration of the activation window (default PT1H).' },
        justification: { type: 'string' },
        directoryScopeId: { type: 'string', description: "Directory scope; '/' (tenant) by default." },
      },
      additionalProperties: false,
    },
  },
];

/** A directory tool's input schema, without the fields given, as the row of its batch tool. */
function directoryRow(name: string, omit: readonly string[] = []): GatewayJsonObject {
  const tool = directoryTools.find(entry => entry.name === name);
  if (!tool) throw new Error(`No directory tool ${name}`);
  const row = structuredClone(tool.inputSchema);
  for (const key of omit) delete (row.properties as GatewayJsonObject)[key];
  return row;
}

const BATCH_NOTE =
  'Every row is checked before anything is sent, then each row passes the same checks as its single tool just before it is written; the writes go through Microsoft Graph JSON batching, 20 per request. The answer has one outcome per row (ok, failed with the reason, or unknown: may have been carried out). Repeat only rows that failed.';

/**
 * The batch tools on the directory (src/batch.ts): each does what one single tool does, for up to 200 rows, with the
 * same checks per row (the privileged-target guard for every existing user and group), and writes through `$batch`.
 * Like the single tools, none of them can give anyone a directory role.
 */
const directoryBatchTools: GatewayToolDefinition[] = [
  {
    name: 'create_users',
    title: 'Create Microsoft 365 users',
    description: `Create up to ${MAX_BATCH_ITEMS} users in one call, as create_user, each with a temporary password (generated when omitted), returned per row. A userPrincipalName that already exists is not sent. ${BATCH_NOTE}`,
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: batchInputSchema(directoryRow('create_user', ['checkExisting'])),
    batch: { itemsField: 'items', maxItems: MAX_BATCH_ITEMS, itemLogFields: ['usageLocation', 'accountEnabled'] },
  },
  {
    name: 'update_users',
    title: 'Update Microsoft 365 users',
    description: `Update attributes on up to ${MAX_BATCH_ITEMS} existing users in one call, as update_user (e.g. the same department on many users, or disable several leavers). Only provided fields change. ${BATCH_NOTE}`,
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: batchInputSchema(directoryRow('update_user')),
    batch: { itemsField: 'items', maxItems: MAX_BATCH_ITEMS, itemLogFields: ['accountEnabled', 'usageLocation'] },
  },
  {
    name: 'assign_licenses',
    title: 'Assign licenses to users',
    description: `Assign a license to each of up to ${MAX_BATCH_ITEMS} users in one call, as assign_license: usageLocation is set first when given, and a row is not sent when no seat is left. ${BATCH_NOTE}`,
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: batchInputSchema(directoryRow('assign_license')),
    batch: { itemsField: 'items', maxItems: MAX_BATCH_ITEMS, itemLogFields: ['license', 'usageLocation'] },
  },
  {
    name: 'add_group_members',
    title: 'Add group members',
    description: `Add up to ${MAX_BATCH_ITEMS} users to groups in one call (one user and one group per row), as add_group_member. A user who is already a member counts as done. ${BATCH_NOTE}`,
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: batchInputSchema(directoryRow('add_group_member')),
    batch: { itemsField: 'items', maxItems: MAX_BATCH_ITEMS, itemLogFields: ['groupId'] },
  },
  {
    name: 'remove_group_members',
    title: 'Remove group members',
    description: `Remove up to ${MAX_BATCH_ITEMS} users from groups in one call (one user and one group per row), as remove_group_member. A user who is not a member counts as done. ${BATCH_NOTE}`,
    riskLevel: 'write',
    enabledByDefault: false,
    inputSchema: batchInputSchema(directoryRow('remove_group_member')),
    batch: { itemsField: 'items', maxItems: MAX_BATCH_ITEMS, itemLogFields: ['groupId'] },
  },
];

/** Every gateway tool: the directory tools and their batch tools, then the personal tools (personal-tools.ts). */
export const microsoft365GatewayTools: GatewayToolDefinition[] = [
  ...directoryTools,
  ...directoryBatchTools,
  ...personalTools.map(({ upstream: _upstream, permissions: _permissions, ...definition }) => structuredClone(definition) as GatewayToolDefinition),
];

/** The protection guard's lookups for a user (assertUserNotPrivileged). */
const USER_GUARD_LOOKUPS: readonly GatewayUpstreamOperation[] = [
  { method: 'GET', path: '/users/{user}' },
  { method: 'GET', path: '/users/{user}/transitiveMemberOf' },
  { method: 'GET', path: '/roleManagement/directory/roleAssignments' },
];

/** The guard's lookups for a group membership change: the group (assertGroupNotProtected) and the user. */
const GROUP_GUARD_LOOKUPS: readonly GatewayUpstreamOperation[] = [{ method: 'GET', path: '/groups/{group}' }, ...USER_GUARD_LOOKUPS];

/** The Graph requests each gateway tool may make (the guard's directory lookups included where it runs). */
const UPSTREAM: Readonly<Record<string, readonly GatewayUpstreamOperation[]>> = {
  get_user: [{ method: 'GET', path: '/users/{user}' }],
  list_users: [{ method: 'GET', path: '/users' }],
  list_subscribed_skus: [{ method: 'GET', path: '/subscribedSkus' }],
  list_groups: [{ method: 'GET', path: '/groups' }],
  get_group: [{ method: 'GET', path: '/groups/{group}' }],
  list_group_members: [{ method: 'GET', path: '/groups/{group}/members' }],
  get_user_license_details: [{ method: 'GET', path: '/users/{user}/licenseDetails' }],
  create_user: [
    { method: 'GET', path: '/users/{user}' },
    { method: 'POST', path: '/users' },
  ],
  assign_license: [
    ...USER_GUARD_LOOKUPS,
    { method: 'GET', path: '/subscribedSkus' },
    { method: 'GET', path: '/users/{user}' },
    { method: 'PATCH', path: '/users/{user}' },
    { method: 'POST', path: '/users/{user}/assignLicense' },
  ],
  remove_license: [
    ...USER_GUARD_LOOKUPS,
    { method: 'GET', path: '/subscribedSkus' },
    { method: 'POST', path: '/users/{user}/assignLicense' },
  ],
  add_group_member: [...GROUP_GUARD_LOOKUPS, { method: 'POST', path: '/groups/{group}/members/$ref' }],
  remove_group_member: [
    ...GROUP_GUARD_LOOKUPS,
    { method: 'DELETE', path: '/groups/{group}/members/{user}/$ref' },
    // Only after a 404: whether the user is in the group's member list, before it reads as already removed.
    { method: 'GET', path: '/groups/{group}/members' },
  ],
  set_usage_location: [...USER_GUARD_LOOKUPS, { method: 'PATCH', path: '/users/{user}' }],
  update_user: [...USER_GUARD_LOOKUPS, { method: 'PATCH', path: '/users/{user}' }],
  reset_password: [...USER_GUARD_LOOKUPS, { method: 'PATCH', path: '/users/{user}' }],
  set_manager: [
    ...USER_GUARD_LOOKUPS,
    { method: 'GET', path: '/users/{manager}' },
    { method: 'PUT', path: '/users/{user}/manager/$ref' },
  ],
  create_temporary_access_pass: [
    ...USER_GUARD_LOOKUPS,
    { method: 'POST', path: '/users/{user}/authentication/temporaryAccessPassMethods' },
    { method: 'DELETE', path: '/users/{user}/authentication/temporaryAccessPassMethods/{method}' },
  ],
  delete_temporary_access_pass: [
    ...USER_GUARD_LOOKUPS,
    { method: 'GET', path: '/users/{user}/authentication/temporaryAccessPassMethods' },
    { method: 'DELETE', path: '/users/{user}/authentication/temporaryAccessPassMethods/{method}' },
  ],
  activate_pim_role: [
    { method: 'GET', path: '/me' },
    { method: 'POST', path: '/roleManagement/directory/roleAssignmentScheduleRequests' },
  ],
};

/** The JSON batch request that carries the writes of a batch tool; each write is listed with its single tool's requests. */
const GRAPH_BATCH: GatewayUpstreamOperation = { method: 'POST', path: '/$batch' };

/** Each directory batch tool's requests: its single tool's, and the batch request. */
const BATCH_UPSTREAM: Readonly<Record<string, readonly GatewayUpstreamOperation[]>> = {
  create_users: [...(UPSTREAM.create_user ?? []), GRAPH_BATCH],
  update_users: [...(UPSTREAM.update_user ?? []), GRAPH_BATCH],
  assign_licenses: [...(UPSTREAM.assign_license ?? []), GRAPH_BATCH],
  add_group_members: [...(UPSTREAM.add_group_member ?? []), GRAPH_BATCH],
  remove_group_members: [...(UPSTREAM.remove_group_member ?? []), GRAPH_BATCH],
};

/** A batch tool's `batch`, checked: 1 to MAX_BATCH_ITEMS rows, the same limit its input schema enforces. */
function checkedBatch(tool: GatewayToolDefinition): GatewayBatch {
  const batch = tool.batch as GatewayBatch;
  if (!Number.isInteger(batch.maxItems) || batch.maxItems < 1 || batch.maxItems > MAX_BATCH_ITEMS) {
    throw new Error(`${tool.name}: a batch tool takes 1 to ${MAX_BATCH_ITEMS} rows per call.`);
  }
  const items = (tool.inputSchema.properties as Record<string, { maxItems?: unknown }> | undefined)?.items;
  if (items?.maxItems !== batch.maxItems) throw new Error(`${tool.name}: batch.maxItems must equal the limit of its items.`);
  return { itemsField: 'items', maxItems: batch.maxItems, itemLogFields: [...batch.itemLogFields] };
}

/** A file tool's mark, checked: its fields are strings in the input schema, a positive size, known types. */
function checkedFile(tool: GatewayToolDefinition): GatewayFileField {
  const file = tool.file as GatewayFileField;
  if (!Number.isSafeInteger(file.maxBytes) || file.maxBytes < 1) throw new Error(`${tool.name}: file.maxBytes must be a positive whole number.`);
  if (file.types.length === 0 || !file.types.every(isFileType)) throw new Error(`${tool.name}: file.types must name known types.`);
  const properties = (tool.inputSchema.properties ?? {}) as Record<string, { type?: unknown }>;
  for (const field of [file.field, file.nameField, file.typeField]) {
    if (field !== undefined && properties[field]?.type !== 'string') throw new Error(`${tool.name}: the file field ${field} must be a string in the input schema.`);
  }
  return {
    field: file.field,
    ...(file.nameField === undefined ? {} : { nameField: file.nameField }),
    ...(file.typeField === undefined ? {} : { typeField: file.typeField }),
    maxBytes: file.maxBytes,
    types: [...file.types],
  };
}

function deepFreeze<T>(value: T): T {
  if (value && typeof value === 'object') {
    for (const entry of Object.values(value as Record<string, unknown>)) deepFreeze(entry);
    Object.freeze(value);
  }
  return value;
}

/**
 * The tool catalog: every gateway tool with its definition, the Graph
 * requests it may make and the broad mark, deeply frozen. Hosts can build
 * their own permission model from it without creating an instance.
 */
export const microsoft365ToolCatalog: readonly GatewayToolCatalogEntry[] = deepFreeze([
  ...[...directoryTools, ...directoryBatchTools].map(tool => {
    const upstream = UPSTREAM[tool.name] ?? BATCH_UPSTREAM[tool.name];
    if (!upstream) throw new Error(`No upstream list for the gateway tool ${tool.name}`);
    return {
      ...structuredClone(tool),
      ...(tool.batch ? { batch: checkedBatch(tool) } : {}),
      upstream: upstream.map(operation => ({ ...operation })),
      broad: false,
      access: 'application' as const,
    };
  }),
  ...personalTools.map(({ upstream, permissions, ...tool }) => ({
    ...(structuredClone(tool) as GatewayToolDefinition),
    ...(tool.batch ? { batch: checkedBatch(tool) } : {}),
    ...(tool.file ? { file: checkedFile(tool) } : {}),
    upstream: upstream.map(operation => ({ ...operation })),
    broad: false,
    access: 'delegated' as const,
    permissions: [...permissions],
  })),
]);

/** True for a batch tool's name. */
function isBatchTool(name: string): boolean {
  return microsoft365ToolCatalog.some(entry => entry.name === name && entry.batch !== undefined);
}

/** The kind of access each tool is offered for in host mode. */
const ACCESS_OF: ReadonlyMap<string, Microsoft365Access> = new Map(microsoft365ToolCatalog.map(entry => [entry.name, entry.access]));

const TOOL_NAMES: ReadonlySet<string> = new Set(microsoft365GatewayTools.map(tool => tool.name));

/**
 * Create one gateway instance. With `policy` it is in host mode (see
 * Microsoft365GatewayOptions.policy); without, it reads the environment as
 * the MCP server does.
 */
export function createMicrosoft365Gateway(options: Microsoft365GatewayOptions = {}) {
  if (options.policy !== undefined) return createHostGateway(options, options.policy);
  const { tools, callTool, openFile } = createEnvGateway(options);
  return { tools, callTool, openFile };
}

/** The only address a host-mode instance sends its token to. */
const HOST_MODE_BASE_URL = GRAPH_DEFAULT_BASE_URL;

/**
 * Tools a host-mode instance never offers: Microsoft Graph does not support application permissions for them, so an
 * access fetched with client credentials always fails
 * (https://learn.microsoft.com/en-us/graph/api/user-list-licensedetails, "Application: Not supported").
 */
export const HOST_MODE_UNSUPPORTED: readonly string[] = Object.freeze(['get_user_license_details']);

/** A bearer token as the host gives it: printable ASCII without spaces, of a sensible length. */
const BEARER = /^[\x21-\x7e]{16,16384}$/;

function createHostGateway(options: Microsoft365GatewayOptions, hostPolicy: Microsoft365InstancePolicy) {
  const accessToken: unknown = options.accessToken;
  if (typeof accessToken !== 'string' || !BEARER.test(accessToken)) {
    throw new GatewayConfigError(
      'A host-mode Microsoft 365 gateway requires options.accessToken. Host-mode instances read nothing from the environment.',
    );
  }
  // The token goes to Microsoft Graph and nowhere else: no other host, port, scheme or version.
  if (options.baseUrl !== undefined && options.baseUrl !== HOST_MODE_BASE_URL) {
    throw new GatewayConfigError(`A host-mode Microsoft 365 gateway only talks to ${HOST_MODE_BASE_URL}.`);
  }
  const access: unknown = hostPolicy.access ?? 'application';
  if (access !== 'application' && access !== 'delegated') throw new GatewayConfigError('policy.access must be "application" or "delegated".');
  const disabled = new Set<string>(access === 'application' ? HOST_MODE_UNSUPPORTED : []);
  for (const name of hostPolicy.disabledTools ?? []) {
    if (!TOOL_NAMES.has(name)) throw new GatewayConfigError(`policy.disabledTools names no gateway tool: ${String(name).slice(0, 100)}`);
    disabled.add(name);
  }
  const enableWrites = hostPolicy.enableWrites === true;
  // Every client option explicit: `??` in GraphClient falls back to the environment only on undefined.
  const inner = createEnvGateway(
    {
      tenantId: '',
      clientId: '',
      clientSecret: '',
      refreshToken: '',
      accessToken,
      baseUrl: HOST_MODE_BASE_URL,
      authorityHost: GRAPH_DEFAULT_AUTHORITY_HOST,
      scope: GRAPH_DEFAULT_SCOPE,
      timeoutMs: options.timeoutMs ?? GRAPH_DEFAULT_TIMEOUT_MS,
      ...(options.fetchImpl ? { fetchImpl: options.fetchImpl } : {}),
      ...(options.fileLinks ? { fileLinks: linksWithoutToken(options.fileLinks, accessToken) } : {}),
    },
    {
      allowPasswordReset: false,
      allowTap: false,
      protectedUsers: [],
      protectedGroups: [],
      ...definedOnly(options.protection ?? {}),
    },
  );
  const offered = (tool: GatewayToolDefinition) =>
    ACCESS_OF.get(tool.name) === access && !disabled.has(tool.name) && (tool.riskLevel === 'read' || enableWrites);
  const tools = microsoft365GatewayTools.filter(offered);
  const byName = new Map(tools.map(tool => [tool.name, tool]));

  return {
    tools,
    async callTool(toolName: string, input: GatewayJsonObject = {}): Promise<GatewayToolResult> {
      const tool = typeof toolName === 'string' ? byName.get(toolName) : undefined;
      if (!tool) return errorResult('Refused: the tool is not offered on this instance.');
      // A fixed code and text: nothing of the input (a field name, a value) is repeated.
      const invalid = invalidInput(tool, input);
      if (invalid) return withoutToken(errorResult(`Invalid input for ${tool.name}: ${INVALID_TEXT[invalid]}`), accessToken);
      try {
        // A withheld batch never reads as if nothing happened: its rows may have been carried out.
        const result = withoutToken(await inner.callTool(tool.name, input), accessToken, isBatchTool(tool.name));
        // Images are passed on as they are, but never one whose bytes hold the token.
        return imagesWithoutToken(result, accessToken);
      } catch (error) {
        return hostError(error, accessToken);
      }
    },

    /**
     * Open a file as a stream, for a link made through `fileLinks`: the tool and the ids the host got in its hook.
     * Only for a tool this instance offers (get_attachment, get_file_content), checked like a call of it. The bytes
     * are passed on as they arrive and nothing is kept; a stream that would pass on the instance's token is stopped.
     */
    async openFile(toolName: string, ids: Record<string, string>): Promise<GatewayOpenedFile> {
      const tool = typeof toolName === 'string' ? byName.get(toolName) : undefined;
      if (!tool || !FILE_LINK_TOOLS.includes(tool.name)) return { ok: false, result: errorResult('Refused: the tool does not show files on this instance.') };
      const checked = fileLinkIdsInForm(ids);
      if (!checked) return { ok: false, result: errorResult(OPEN_FILE_IDS_INVALID) };
      try {
        const opened = await inner.openFileOrThrow(tool.name, checked);
        const fileName = opened.fileName.includes(accessToken) ? 'file' : opened.fileName;
        const contentType = opened.contentType.includes(accessToken) ? 'application/octet-stream' : opened.contentType;
        return {
          ok: true,
          body: stopOnToken(opened.body, accessToken),
          fileName,
          contentType,
          ...(opened.sizeBytes === undefined ? {} : { sizeBytes: opened.sizeBytes }),
        };
      } catch (error) {
        return { ok: false, result: hostError(error, accessToken) };
      }
    },
  };
}

/** openFile's answer to ids that are not the ones a file tool gave its link. Fixed: it never repeats them. */
const OPEN_FILE_IDS_INVALID = 'Invalid input for openFile: the ids the tool gave to fileLinks are required.';

/** A failed host-mode call or openFile as a result: fixed texts, Graph's status and request id as metadata. */
function hostError(error: unknown, accessToken: string): GatewayToolResult {
  if (error instanceof GraphHttpError) {
    // The status and request id as metadata, checked against the token like the rest of the result, then
    // checked again for their form as the last step.
    const failed = errorResult(`Microsoft Graph request failed with HTTP ${error.status}`, failureWithoutToken(error, accessToken));
    return withFailureInForm(withoutToken(failed, accessToken));
  }
  if (error instanceof ProtectedTargetError) {
    // A refusal because a directory lookup failed at Graph keeps that HTTP failure's metadata.
    const refused = errorResult('Refused: the target is protected.', failureWithoutToken(error, accessToken));
    return withFailureInForm(withoutToken(refused, accessToken));
  }
  // A personal tool refused the change before anything was sent: a fixed text chosen by its code.
  if (error instanceof RefusedError) return errorResult(personal.REFUSAL_TEXT[error.code]);
  // A file refused before anything was sent, or a link the host did not give: our own texts, never the input.
  if (error instanceof FileRefusedError) return withoutToken(errorResult(error.message), accessToken);
  if (error instanceof Error && error.message === FILE_LINK_REFUSED) return errorResult(FILE_LINK_REFUSED);
  return errorResult('The Microsoft 365 call could not be completed.');
}

/**
 * openFile's error in the standalone gateway: fixed texts only, never Graph's text, a path or an id. Our own refusals
 * keep their fixed text; a Graph failure gives its HTTP status.
 */
function openFileError(error: unknown): GatewayToolResult {
  if (error instanceof RefusedError) return errorResult(personal.REFUSAL_TEXT[error.code]);
  if (error instanceof FileRefusedError) return errorResult(error.message);
  if (error instanceof GraphHttpError) return errorResult(`Microsoft Graph request failed with HTTP ${error.status}`);
  return errorResult('The file could not be opened.');
}

/** The text when the details of a file to link hold the instance's token. */
const FILE_LINK_TOKEN_REFUSED = 'The file cannot be linked: its details match the access of this instance.';

/** The host's fileLinks, never asked with a request that holds the instance's token. */
function linksWithoutToken(links: FileLinks, accessToken: string): FileLinks {
  return async request => {
    if (JSON.stringify(request).includes(accessToken)) throw new FileRefusedError(FILE_LINK_TOKEN_REFUSED);
    return links(request);
  };
}

/** The result without an image whose bytes or base64 hold the token, and with only JPEG or PNG images in form. */
function imagesWithoutToken(result: GatewayToolResult, accessToken: string): GatewayToolResult {
  const { shown, ...rest } = result;
  if (result.isError || !Array.isArray(shown)) return rest;
  const images = shown.filter(
    image =>
      image?.type === 'image' &&
      typeof image.data === 'string' &&
      (image.mimeType === 'image/jpeg' || image.mimeType === 'image/png') &&
      !image.data.includes(accessToken) &&
      !Buffer.from(image.data, 'base64').includes(accessToken),
  );
  return images.length > 0 ? { ...rest, shown: images.map((image): GatewayImageContent => ({ type: 'image', data: image.data, mimeType: image.mimeType })) } : rest;
}

/**
 * The stream with a check for the token: the piece that would complete it is never passed on, and the stream ends
 * with an error instead. A token cut over two pieces is found as well.
 */
function stopOnToken(body: ReadableStream<Uint8Array>, accessToken: string): ReadableStream<Uint8Array> {
  const token = Buffer.from(accessToken, 'utf8');
  let tail = Buffer.alloc(0);
  return body.pipeThrough(
    new TransformStream<Uint8Array, Uint8Array>({
      transform(chunk, controller) {
        const joined = Buffer.concat([tail, Buffer.from(chunk.buffer, chunk.byteOffset, chunk.byteLength)]);
        if (joined.includes(token)) {
          controller.error(new Error('The file was stopped.'));
          return;
        }
        tail = Buffer.from(joined.subarray(Math.max(0, joined.length - (token.length - 1))));
        controller.enqueue(chunk);
      },
    }),
  );
}

function definedOnly(value: Partial<ProtectionPolicy>): Partial<ProtectionPolicy> {
  return Object.fromEntries(Object.entries(value).filter(([, entry]) => entry !== undefined)) as Partial<ProtectionPolicy>;
}

type InvalidInput = 'not_object' | 'unknown_field' | 'wrong_type' | 'out_of_range' | 'missing_field' | 'row_count';

/** The fixed text for each kind of invalid input. */
const INVALID_TEXT: Readonly<Record<InvalidInput, string>> = {
  not_object: 'the input must be an object.',
  unknown_field: 'a field is not in the schema.',
  wrong_type: 'a field has the wrong type.',
  out_of_range: 'a number is outside its range, or a text is longer than the field takes.',
  missing_field: 'a required field is missing.',
  row_count: 'the number of rows is outside the range the tool takes.',
};

interface SchemaNode {
  type?: string;
  maxLength?: number;
  minimum?: number;
  maximum?: number;
  minItems?: number;
  maxItems?: number;
  items?: SchemaNode;
  properties?: Record<string, SchemaNode>;
  required?: string[];
}

/** Checks the input against the tool's schema: an object, known fields only, types, ranges, required fields. */
function invalidInput(tool: GatewayToolDefinition, input: unknown): InvalidInput | undefined {
  return invalidObject(tool.inputSchema as SchemaNode, input);
}

function invalidObject(schema: SchemaNode, input: unknown): InvalidInput | undefined {
  if (typeof input !== 'object' || input === null || Array.isArray(input)) return 'not_object';
  const properties = schema.properties ?? {};
  for (const [key, value] of Object.entries(input)) {
    const field = Object.prototype.hasOwnProperty.call(properties, key) ? properties[key] : undefined;
    if (!field) return 'unknown_field';
    const invalid = invalidValue(field, value);
    if (invalid) return invalid;
  }
  for (const key of schema.required ?? []) {
    if (!Object.prototype.hasOwnProperty.call(input, key)) return 'missing_field';
  }
  return undefined;
}

/**
 * One value against its schema. An array is of strings, unless its items are objects: the rows of a batch tool, each
 * checked like an input of its own.
 */
function invalidValue(schema: SchemaNode, value: unknown): InvalidInput | undefined {
  switch (schema.type) {
    case 'string':
      if (typeof value !== 'string') return 'wrong_type';
      return typeof schema.maxLength === 'number' && value.length > schema.maxLength ? 'out_of_range' : undefined;
    case 'number':
      if (typeof value !== 'number' || !Number.isFinite(value)) return 'wrong_type';
      if (typeof schema.minimum === 'number' && value < schema.minimum) return 'out_of_range';
      if (typeof schema.maximum === 'number' && value > schema.maximum) return 'out_of_range';
      return undefined;
    case 'boolean':
      return typeof value === 'boolean' ? undefined : 'wrong_type';
    case 'array': {
      if (!Array.isArray(value)) return 'wrong_type';
      if (typeof schema.minItems === 'number' && value.length < schema.minItems) return 'row_count';
      if (typeof schema.maxItems === 'number' && value.length > schema.maxItems) return 'row_count';
      if (schema.items?.type === 'object') {
        for (const row of value) {
          const invalid = invalidObject(schema.items, row);
          if (invalid) return invalid === 'not_object' ? 'wrong_type' : invalid;
        }
        return undefined;
      }
      return value.every(item => typeof item === 'string') ? undefined : 'wrong_type';
    }
    default:
      return undefined;
  }
}

/** Pieces of this many characters of the token may not appear in a request id. */
const TOKEN_PIECE = 6;

/** The failure metadata of an error (a Graph HTTP error, or a refusal caused by one), without a request id that shares a piece of TOKEN_PIECE characters with the token. */
function failureWithoutToken(error: unknown, token: string): GatewayFailure | undefined {
  const failure = error instanceof ProtectedTargetError ? failureFrom(error.status, error.requestId) : failureMetadata(error);
  const id = failure?.requestId;
  if (failure === undefined || id === undefined) return failure;
  for (let i = 0; i + TOKEN_PIECE <= id.length; i += 1) {
    if (token.includes(id.slice(i, i + TOKEN_PIECE))) return { httpStatus: failure.httpStatus };
  }
  return failure;
}

/**
 * The failure metadata as it must be when the result leaves: on an error result only, a status of 100-599 and a
 * request id in the form of one. Anything else is dropped, never passed on.
 */
function withFailureInForm(result: GatewayToolResult): GatewayToolResult {
  const { failure, ...rest } = result;
  if (!result.isError || failure === undefined || failure === null || typeof failure !== 'object') return rest;
  const checked = failureFrom(failure.httpStatus, failure.requestId);
  return checked === undefined ? rest : { ...rest, failure: checked };
}

/** The text of a batch's answer that was withheld: its rows may have been carried out. */
export const BATCH_RESULT_WITHHELD =
  'The answer was withheld. This was a batch: its rows may have been carried out, so check them in Microsoft 365 before repeating any of them.';

/** A result that holds the instance's token anywhere (it never should) is withheld whole. */
function withoutToken(result: GatewayToolResult, token: string, batch = false): GatewayToolResult {
  if (!JSON.stringify(result).includes(token)) return result;
  return errorResult(batch ? BATCH_RESULT_WITHHELD : 'The answer was withheld.');
}

function createEnvGateway(options: Microsoft365GatewayOptions, fixedProtection?: ProtectionPolicy) {
  const { protection, policy: _policy, fileLinks, ...clientOptions } = options;
  const client = new GraphClient(clientOptions);
  /** The host's links for one tool: the request gets the tool's name, and its ids are checked for form. */
  const linksFor = (tool: string): personalFiles.ToolFileLinks | undefined => {
    if (!fileLinks) return undefined;
    return async file => {
      const ids = fileLinkIdsInForm(file.ids);
      if (!ids) throw new RefusedError('not_linkable');
      const size = file.sizeBytes;
      const request: FileLinkRequest = {
        tool,
        ids,
        fileName: safeFileName(file.fileName),
        contentType: file.contentType,
        ...(typeof size === 'number' && Number.isSafeInteger(size) && size >= 0 ? { sizeBytes: size } : {}),
      };
      let link: FileLinkResult;
      try {
        link = await fileLinks(request);
      } catch (error) {
        if (error instanceof FileRefusedError) throw error;
        throw new Error(FILE_LINK_REFUSED);
      }
      return link;
    };
  };
  /** Opens a file for openFile, by the tool that linked it and the ids it gave; throws on any failure. */
  const openFileOrThrow = async (toolName: string, ids: Record<string, string>): Promise<personalFiles.OpenedFile> => {
    if (toolName === 'get_attachment') {
      const input = personalFiles.attachmentIds(ids);
      if (!input) throw new FileRefusedError(OPEN_FILE_IDS_INVALID);
      return personalFiles.openAttachment(client, input);
    }
    if (toolName === 'get_file_content') {
      const input = personalFiles.driveFileIds(ids);
      if (!input) throw new FileRefusedError(OPEN_FILE_IDS_INVALID);
      return personalFiles.openDriveFile(client, input);
    }
    throw new FileRefusedError('Refused: the tool does not show files.');
  };
  const policy: ProtectionPolicy = fixedProtection ?? { ...protectionPolicyFromEnv() };
  if (!fixedProtection) {
    for (const [key, value] of Object.entries(protection ?? {})) {
      if (value !== undefined) (policy as unknown as Record<string, unknown>)[key] = value;
    }
  }

  return {
    tools: microsoft365GatewayTools,
    openFileOrThrow,
    /** Open a file as a stream, for a link made through `fileLinks` (see the host-mode openFile). */
    async openFile(toolName: string, ids: Record<string, string>): Promise<GatewayOpenedFile> {
      const checked = fileLinkIdsInForm(ids);
      if (!checked) return { ok: false, result: errorResult(OPEN_FILE_IDS_INVALID) };
      try {
        const opened = await openFileOrThrow(toolName, checked);
        return { ok: true, ...opened };
      } catch (error) {
        return { ok: false, result: openFileError(error) };
      }
    },
    async callTool(toolName: string, input: GatewayJsonObject = {}): Promise<GatewayToolResult> {
      switch (toolName) {
        case 'get_user':
          return jsonResult(
            'Fetched user.',
            await client.get(`/users/${pathSegment(requiredString(input.user, 'user'), 'user')}`, readQuery(input)),
          );

        case 'list_users':
          return jsonResult('Fetched users.', await client.get('/users', readQuery(input)));

        case 'list_subscribed_skus':
          return jsonResult('Fetched subscribed SKUs.', await listSubscribedSkus(client));

        case 'list_groups':
          return jsonResult('Fetched groups.', await client.get('/groups', readQuery(input)));

        case 'get_group':
          return jsonResult(
            'Fetched group.',
            await client.get(`/groups/${pathSegment(requiredString(input.groupId, 'groupId'), 'groupId')}`, readQuery(input)),
          );

        case 'list_group_members':
          return jsonResult(
            'Fetched group members.',
            await client.get(`/groups/${pathSegment(requiredString(input.groupId, 'groupId'), 'groupId')}/members`, readQuery(input)),
          );

        case 'get_user_license_details':
          return jsonResult(
            'Fetched user license details.',
            await client.get(`/users/${pathSegment(requiredString(input.user, 'user'), 'user')}/licenseDetails`),
          );

        case 'create_user':
          return jsonResult(
            'Created user.',
            await createUser(client, {
              displayName: requiredString(input.displayName, 'displayName'),
              userPrincipalName: requiredString(input.userPrincipalName, 'userPrincipalName'),
              mailNickname: stringValue(input.mailNickname),
              password: stringValue(input.password),
              usageLocation: stringValue(input.usageLocation),
              accountEnabled: booleanValue(input.accountEnabled),
              forceChangePasswordNextSignIn: booleanValue(input.forceChangePasswordNextSignIn),
              checkExisting: booleanValue(input.checkExisting),
            }),
          );

        case 'assign_license':
          return jsonResult(
            'Assigned license.',
            await assignLicense(client, {
              userId: requiredString(input.user, 'user'),
              license: requiredString(input.license, 'license'),
              usageLocation: stringValue(input.usageLocation),
              disabledPlans: stringArray(input.disabledPlans),
            }, policy),
          );

        case 'remove_license':
          return jsonResult(
            'Removed license.',
            await removeLicense(client, {
              userId: requiredString(input.user, 'user'),
              license: requiredString(input.license, 'license'),
            }, policy),
          );

        case 'add_group_member':
          return jsonResult(
            'Added group member.',
            await addGroupMember(client, requiredString(input.groupId, 'groupId'), requiredString(input.userId, 'userId'), policy),
          );

        case 'remove_group_member':
          return jsonResult(
            'Removed group member.',
            await removeGroupMember(client, requiredString(input.groupId, 'groupId'), requiredString(input.userId, 'userId'), policy),
          );

        case 'set_usage_location':
          return jsonResult(
            'Set usage location.',
            await setUsageLocation(client, requiredString(input.user, 'user'), requiredString(input.usageLocation, 'usageLocation'), policy),
          );

        case 'update_user':
          return jsonResult(
            'Updated user.',
            await updateUser(client, requiredString(input.user, 'user'), updateUserPatch(input), policy),
          );

        case 'reset_password':
          return jsonResult(
            'Reset password.',
            await resetPassword(client, requiredString(input.user, 'user'), policy),
          );

        case 'set_manager':
          return jsonResult(
            'Set manager.',
            await setManager(client, requiredString(input.user, 'user'), requiredString(input.manager, 'manager'), policy),
          );

        case 'create_temporary_access_pass':
          return jsonResult(
            'Created Temporary Access Pass.',
            await createTemporaryAccessPass(client, requiredString(input.user, 'user'), {
              lifetimeInMinutes: numberValue(input.lifetimeInMinutes),
              isUsableOnce: booleanValue(input.isUsableOnce),
              startDateTime: stringValue(input.startDateTime),
              requireAlphanumeric: booleanValue(input.requireAlphanumeric),
              maxAttempts: numberValue(input.maxAttempts),
            }, policy),
          );

        case 'delete_temporary_access_pass':
          return jsonResult(
            'Deleted Temporary Access Pass.',
            await deleteTemporaryAccessPass(client, requiredString(input.user, 'user'), stringValue(input.methodId), policy),
          );

        case 'activate_pim_role':
          return jsonResult(
            'Activated PIM role.',
            await pimSelfActivateRole(client, {
              roleDefinitionId: requiredString(input.roleDefinitionId, 'roleDefinitionId'),
              duration: stringValue(input.duration),
              justification: stringValue(input.justification),
              directoryScopeId: stringValue(input.directoryScopeId),
            }),
          );

        case 'create_users':
          return batchResult(createUsers(client, rowsOf(input, row => ({
            displayName: stringValue(row.displayName),
            userPrincipalName: stringValue(row.userPrincipalName),
            mailNickname: stringValue(row.mailNickname),
            password: stringValue(row.password),
            usageLocation: stringValue(row.usageLocation),
            accountEnabled: booleanValue(row.accountEnabled),
            forceChangePasswordNextSignIn: booleanValue(row.forceChangePasswordNextSignIn),
          }))));

        case 'update_users':
          return batchResult(updateUsers(client, rowsOf(input, row => ({ user: stringValue(row.user), ...updateUserPatch(row) })), policy));

        case 'assign_licenses':
          return batchResult(assignLicenses(client, rowsOf(input, row => ({
            user: stringValue(row.user),
            license: stringValue(row.license),
            usageLocation: stringValue(row.usageLocation),
            disabledPlans: stringArray(row.disabledPlans),
          })), policy));

        case 'add_group_members':
          return batchResult(addGroupMembers(client, rowsOf(input, groupMemberRow), policy));

        case 'remove_group_members':
          return batchResult(removeGroupMembers(client, rowsOf(input, groupMemberRow), policy));

        default:
          if (PERSONAL_TOOL_NAMES.has(toolName)) return callPersonalTool(client, toolName, input, linksFor(toolName));
          return errorResult(`Unsupported Microsoft 365 gateway tool: ${toolName}`);
      }
    },
  };
}

/** A string as given, untrimmed (a body, a file's text), or undefined when it is not a string. */
function rawString(value: GatewayJsonValue | undefined): string | undefined {
  return typeof value === 'string' ? value : undefined;
}

/** Runs one personal tool on the person's own data. A value the tool does not take is a RefusedError. */
async function callPersonalTool(
  client: GraphClient,
  toolName: string,
  input: GatewayJsonObject,
  links: personalFiles.ToolFileLinks | undefined,
): Promise<GatewayToolResult> {
  const s = (name: string) => stringValue(input[name]);
  const req = (name: string) => requiredString(input[name], name);
  const n = (name: string) => numberValue(input[name]);
  const b = (name: string) => booleanValue(input[name]);
  const list = (name: string) => stringArray(input[name]);
  const draft = (): personal.DraftInput => ({
    subject: rawString(input.subject),
    body: rawString(input.body),
    bodyType: s('bodyType'),
    to: list('to'),
    cc: list('cc'),
    bcc: list('bcc'),
    importance: s('importance'),
  });
  const event = (): personal.EventInput => ({
    subject: rawString(input.subject),
    start: s('start'),
    end: s('end'),
    timeZone: s('timeZone'),
    allDay: b('allDay'),
    body: rawString(input.body),
    bodyType: s('bodyType'),
    location: rawString(input.location),
    attendees: list('attendees'),
    optionalAttendees: list('optionalAttendees'),
    isOnlineMeeting: b('isOnlineMeeting'),
    showAs: s('showAs'),
  });
  /** The file of a mail tool's input, checked before anything is sent; undefined when none is given. */
  const file = () => personal.mailFile({ fileName: rawString(input.fileName), contentBase64: rawString(input.contentBase64), contentType: s('contentType') });
  const collectOptions = (): spreadsheets.CollectOptions => ({
    sheet: s('sheet'),
    allSheets: b('allSheets'),
    headerRow: n('headerRow'),
    maxFiles: n('maxFiles'),
    maxRows: n('maxRows'),
    delimiter: rawString(input.delimiter),
    decimalSeparator: s('decimalSeparator'),
  });
  switch (toolName) {
    case 'get_my_profile':
      return jsonResult('Fetched profile.', await personal.getMyProfile(client));
    case 'search_mail':
      return jsonResult(
        'Fetched messages.',
        await personal.searchMail(client, {
          query: s('query'),
          from: s('from'),
          folder: s('folder'),
          unreadOnly: b('unreadOnly'),
          receivedAfter: s('receivedAfter'),
          receivedBefore: s('receivedBefore'),
          hasAttachments: b('hasAttachments'),
          attachmentType: s('attachmentType'),
          top: n('top'),
          skip: n('skip'),
        }),
      );
    case 'read_spreadsheet': {
      const sheet = await spreadsheets.readSpreadsheet(client, {
        itemId: s('itemId'),
        driveId: s('driveId'),
        messageId: s('messageId'),
        attachmentId: s('attachmentId'),
        sheet: s('sheet'),
        range: s('range'),
        headerRow: n('headerRow'),
        offset: n('offset'),
        limit: n('limit'),
        delimiter: rawString(input.delimiter),
        decimalSeparator: s('decimalSeparator'),
      });
      return jsonResult(`Read ${sheet.rows.length} of ${sheet.totalRows} rows from sheet ${sheet.sheet}.`, sheet);
    }
    case 'collect_spreadsheet_attachments': {
      const collected = await spreadsheets.collectSpreadsheetAttachments(client, {
        receivedAfter: req('receivedAfter'),
        receivedBefore: s('receivedBefore'),
        from: s('from'),
        folder: s('folder'),
        ...collectOptions(),
      });
      return jsonResult(collectSummary(collected), collected);
    }
    case 'collect_spreadsheets_in_folder': {
      const collected = await spreadsheets.collectSpreadsheetsInFolder(client, {
        driveId: s('driveId'),
        itemId: s('itemId'),
        modifiedAfter: s('modifiedAfter'),
        modifiedBefore: s('modifiedBefore'),
        ...collectOptions(),
      });
      return jsonResult(collectSummary(collected), collected);
    }
    case 'get_message':
      return jsonResult('Fetched message.', await personal.getMessage(client, req('messageId'), s('bodyType')));
    case 'get_conversation':
      return jsonResult('Fetched conversation.', await personal.getConversation(client, req('conversationId'), n('top')));
    case 'list_mail_folders':
      return jsonResult('Fetched mail folders.', await personal.listMailFolders(client, s('parentFolderId')));
    case 'list_attachments':
      return jsonResult('Fetched attachments.', await personal.listAttachments(client, req('messageId')));
    case 'get_attachment': {
      // Refused before anything is sent when the host gives no links.
      if (!links) return errorResult(FILE_LINKS_UNAVAILABLE);
      return linkedResult('Fetched a link to the attachment.', await personalFiles.getAttachment(client, { messageId: req('messageId'), attachmentId: req('attachmentId') }, links));
    }
    case 'get_attachment_text':
      return jsonResult('Fetched attachment.', await personal.getAttachmentText(client, req('messageId'), req('attachmentId')));
    case 'get_automatic_replies':
      return jsonResult('Fetched automatic replies.', await personal.getAutomaticReplies(client));
    case 'create_draft':
      return jsonResult('Created draft.', await personal.createDraft(client, draft(), file()));
    case 'add_draft_attachment': {
      const attachment = file();
      if (!attachment) throw new RefusedError('content_missing');
      return jsonResult('Attached file.', await personal.addDraftAttachment(client, req('messageId'), attachment));
    }
    case 'update_draft':
      return jsonResult('Updated draft.', await personal.updateDraft(client, req('messageId'), draft()));
    case 'create_reply_draft':
      return jsonResult('Created reply draft.', await personal.createReplyDraft(client, req('messageId'), rawString(input.comment), b('replyAll')));
    case 'create_forward_draft':
      return jsonResult('Created forward draft.', await personal.createForwardDraft(client, req('messageId'), list('to'), rawString(input.comment)));
    case 'delete_draft':
      return jsonResult('Deleted draft.', await personal.deleteDraft(client, req('messageId')));
    case 'move_message':
      return jsonResult('Moved message.', await personal.moveMessage(client, req('messageId'), req('destination')));
    case 'mark_message':
      return jsonResult(
        'Marked message.',
        await personal.markMessage(client, req('messageId'), { isRead: b('isRead'), flag: s('flag'), categories: list('categories') }),
      );
    case 'send_draft':
      return jsonResult('Sent draft.', await personal.sendDraft(client, req('messageId')));
    case 'send_mail':
      return jsonResult('Sent message.', await personal.sendMail(client, draft(), file()));
    case 'reply':
      return jsonResult('Sent reply.', await personal.reply(client, req('messageId'), rawString(input.comment) ?? '', b('replyAll')));
    case 'forward':
      return jsonResult('Forwarded message.', await personal.forward(client, req('messageId'), list('to') ?? [], rawString(input.comment)));
    case 'set_automatic_replies':
      return jsonResult(
        'Set automatic replies.',
        await personal.setAutomaticReplies(client, {
          status: req('status'),
          internalMessage: rawString(input.internalMessage),
          externalMessage: rawString(input.externalMessage),
          externalAudience: s('externalAudience'),
          start: s('start'),
          end: s('end'),
          timeZone: s('timeZone'),
        }),
      );
    case 'list_calendars':
      return jsonResult('Fetched calendars.', await personal.listCalendars(client));
    case 'list_events':
      return formResult(
        'Fetched events.',
        eventListSchema,
        await listEventsInForm(client, { start: req('start'), end: req('end'), calendarId: s('calendarId'), top: n('top'), timeZone: s('timeZone') }),
      );
    case 'get_event':
      return jsonResult('Fetched event.', await personal.getEvent(client, req('eventId'), s('timeZone')));
    case 'get_schedule':
      return jsonResult(
        'Fetched schedule.',
        await personal.getSchedule(client, {
          people: list('people') ?? [],
          start: req('start'),
          end: req('end'),
          timeZone: s('timeZone'),
          intervalMinutes: n('intervalMinutes'),
        }),
      );
    case 'find_meeting_times':
      return formResult(
        'Fetched meeting time suggestions.',
        meetingTimesSchema,
        await findMeetingTimesInForm(client, {
          attendees: list('attendees') ?? [],
          durationMinutes: n('durationMinutes') ?? 30,
          start: s('start'),
          end: s('end'),
          timeZone: s('timeZone'),
          maxCandidates: n('maxCandidates'),
        }),
      );
    case 'create_event':
      return jsonResult('Created event.', await personal.createEvent(client, { ...event(), calendarId: s('calendarId') }));
    case 'update_event':
      return jsonResult('Updated event.', await personal.updateEvent(client, req('eventId'), event()));
    case 'respond_to_event':
      return jsonResult(
        'Answered invitation.',
        await personal.respondToEvent(client, req('eventId'), { response: req('response'), comment: rawString(input.comment), sendResponse: b('sendResponse') }),
      );
    case 'cancel_event':
      return jsonResult('Cancelled meeting.', await personal.cancelEvent(client, req('eventId'), rawString(input.comment)));
    case 'delete_event':
      return jsonResult('Deleted appointment.', await personal.deleteEvent(client, req('eventId')));
    case 'search_files':
      return jsonResult('Fetched files.', await personal.searchFiles(client, req('query'), n('top'), n('from')));
    case 'list_folder':
      return jsonResult('Fetched folder.', await personal.listFolder(client, s('driveId'), s('itemId'), n('top')));
    case 'get_file':
      return jsonResult('Fetched file.', await personal.getFile(client, s('driveId'), req('itemId')));
    case 'read_file_text':
      return jsonResult('Fetched file text.', await personal.readFileText(client, s('driveId'), req('itemId')));
    case 'get_file_content': {
      if (!links) return errorResult(FILE_LINKS_UNAVAILABLE);
      return linkedResult('Fetched a link to the file.', await personalFiles.getFileContent(client, { driveId: s('driveId'), itemId: req('itemId') }, links));
    }
    case 'search_sites':
      return jsonResult('Fetched sites.', await personal.searchSites(client, req('query')));
    case 'list_site_drives':
      return jsonResult('Fetched document libraries.', await personal.listSiteDrives(client, req('siteId')));
    case 'upload_file':
      return jsonResult(
        'Uploaded file.',
        await personal.uploadFile(client, {
          name: req('name'),
          driveId: s('driveId'),
          parentId: s('parentId'),
          text: rawString(input.text),
          contentBase64: rawString(input.contentBase64),
          contentType: s('contentType'),
        }),
      );
    case 'upload_file_version':
      return jsonResult(
        'Uploaded new version.',
        await personal.uploadFileVersion(client, {
          driveId: s('driveId'),
          itemId: req('itemId'),
          text: rawString(input.text),
          contentBase64: rawString(input.contentBase64),
          contentType: s('contentType'),
        }),
      );
    case 'create_folder':
      return jsonResult('Created folder.', await personal.createFolder(client, { name: req('name'), driveId: s('driveId'), parentId: s('parentId') }));
    case 'move_file':
      return jsonResult(
        'Moved file.',
        await personal.moveFile(client, { driveId: s('driveId'), itemId: req('itemId'), newName: s('newName'), newParentId: s('newParentId') }),
      );
    case 'move_messages':
      return batchResult(moveMessages(client, rowsOf(input, row => ({ messageId: stringValue(row.messageId), destination: stringValue(row.destination) }))));
    case 'mark_messages':
      return batchResult(
        markMessages(client, rowsOf(input, row => ({
          messageId: stringValue(row.messageId),
          isRead: booleanValue(row.isRead),
          flag: stringValue(row.flag),
          categories: stringArray(row.categories),
        }))),
      );
    case 'create_events':
      return batchResult(
        createEvents(client, rowsOf(input, row => ({
          subject: rawString(row.subject),
          start: stringValue(row.start),
          end: stringValue(row.end),
          timeZone: stringValue(row.timeZone),
          allDay: booleanValue(row.allDay),
          body: rawString(row.body),
          bodyType: stringValue(row.bodyType),
          location: rawString(row.location),
          attendees: stringArray(row.attendees),
          optionalAttendees: stringArray(row.optionalAttendees),
          isOnlineMeeting: booleanValue(row.isOnlineMeeting),
          showAs: stringValue(row.showAs),
          calendarId: stringValue(row.calendarId),
        }))),
      );
    default:
      return errorResult(`Unsupported Microsoft 365 gateway tool: ${toolName}`);
  }
}

/** The short text of a collecting call's answer: how much was read, and the limit it reached. */
function collectSummary(collected: { rows: unknown[]; filesRead: number; filesNotRead: number; truncated?: string }): string {
  const limit = collected.truncated ? ` Stopped at the ${collected.truncated.replace('_', ' ')}; narrow the period or folder, or raise maxFiles or maxRows.` : '';
  return `Read ${collected.rows.length} rows from ${collected.filesRead} files; ${collected.filesNotRead} not read.${limit}`;
}

function readQuery(input: GatewayJsonObject): Record<string, GraphQueryValue> {
  const query: Record<string, GraphQueryValue> = {};
  const top = numberValue(input.top);
  if (top !== undefined) query.$top = top;
  const filter = stringValue(input.filter);
  if (filter) query.$filter = filter;
  const orderby = stringValue(input.orderby);
  if (orderby) query.$orderby = orderby;
  const select = stringArray(input.select);
  if (select && select.length) query.$select = select.join(',');
  return query;
}

function stringValue(value: GatewayJsonValue | undefined): string | undefined {
  return typeof value === 'string' && value.trim().length > 0 ? value.trim() : undefined;
}

function requiredString(value: GatewayJsonValue | undefined, name: string): string {
  const parsed = stringValue(value);
  if (!parsed) {
    throw new Error(`Missing required input: ${name}`);
  }
  return parsed;
}

function numberValue(value: GatewayJsonValue | undefined): number | undefined {
  return typeof value === 'number' ? value : undefined;
}

function booleanValue(value: GatewayJsonValue | undefined): boolean | undefined {
  return typeof value === 'boolean' ? value : undefined;
}

function stringArray(value: GatewayJsonValue | undefined): string[] | undefined {
  if (!Array.isArray(value)) {
    return undefined;
  }
  return value.filter((item): item is string => typeof item === 'string');
}

const UPDATE_USER_STRING_FIELDS = [
  'displayName',
  'givenName',
  'surname',
  'jobTitle',
  'department',
  'companyName',
  'employeeType',
  'mobilePhone',
  'streetAddress',
  'city',
  'postalCode',
  'state',
  'country',
  'officeLocation',
  'usageLocation',
] as const;

function updateUserPatch(input: GatewayJsonObject): UpdateUserInput {
  const patch: UpdateUserInput = {};
  for (const field of UPDATE_USER_STRING_FIELDS) {
    const value = stringValue(input[field]);
    if (value !== undefined) patch[field] = value;
  }
  const accountEnabled = booleanValue(input.accountEnabled);
  if (accountEnabled !== undefined) patch.accountEnabled = accountEnabled;
  const otherMails = stringArray(input.otherMails);
  if (otherMails) patch.otherMails = otherMails;
  const businessPhones = stringArray(input.businessPhones);
  if (businessPhones) patch.businessPhones = businessPhones;
  return patch;
}

/** The rows of a batch tool's input, each as `parse` reads it; a row that is not an object reads as an empty one. */
function rowsOf<T>(input: GatewayJsonObject, parse: (row: GatewayJsonObject) => T): T[] {
  const items = Array.isArray(input.items) ? input.items : [];
  return items.map(item => parse(typeof item === 'object' && item !== null && !Array.isArray(item) ? item : {}));
}

function groupMemberRow(row: GatewayJsonObject): { groupId?: string; userId?: string } {
  return { groupId: stringValue(row.groupId), userId: stringValue(row.userId) };
}

/**
 * A batch's answer (src/batch.ts): the summary for the AI, and the outcome per row as structuredContent. An error only
 * when every row certainly failed, or when a row did not pass the check and nothing was sent.
 */
async function batchResult(run: Promise<BatchOutcome>): Promise<GatewayToolResult> {
  let outcome: BatchOutcome;
  try {
    outcome = await run;
  } catch (error) {
    // The check's text names the rows by index and repeats nothing of their values.
    if (error instanceof BatchRefusedError) return errorResult(error.message);
    throw error;
  }
  const result = jsonResult(batchSummary(outcome), outcome);
  return batchChangedNothing(outcome) ? { ...result, isError: true } : result;
}

/** A file as a link: the reference as data, and a small image of it in `shown`. */
function linkedResult(text: string, linked: personalFiles.LinkedFile): GatewayToolResult {
  const result = jsonResult(text, linked.reference);
  return linked.image ? { ...result, shown: [linked.image] } : result;
}

function jsonResult(text: string, structuredContent: unknown): GatewayToolResult {
  return {
    content: [{ type: 'text', text }],
    structuredContent: JSON.parse(JSON.stringify(structuredContent ?? null)) as GatewayJsonValue,
  };
}

/** In front of an answer that did not fit the tool's fixed form: the call went through, the data is below as text. */
export const OUTPUT_NOT_IN_FORM_NOTE =
  "The call succeeded, but the answer did not match the tool's declared output form, so it is given as text only below. Do not repeat the call.";

/**
 * The answer of a tool with a fixed form: its data as structuredContent once it fits the form. One that does not fit
 * is never refused: it goes on as text only, behind a note that the call succeeded, marked as an error for the
 * protocol only, because a client that has the form refuses a successful answer without structuredContent.
 */
function formResult(text: string, form: z.ZodType, data: unknown): GatewayToolResult {
  if (form.safeParse(data).success) return jsonResult(text, data);
  return { isError: true, content: [{ type: 'text', text: OUTPUT_NOT_IN_FORM_NOTE }, { type: 'text', text: JSON.stringify(data ?? null) }] };
}

function errorResult(text: string, failure?: GatewayFailure): GatewayToolResult {
  return {
    isError: true,
    content: [{ type: 'text', text }],
    ...(failure ? { failure } : {}),
  };
}
