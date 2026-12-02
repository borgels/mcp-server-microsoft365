import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { z } from 'zod/v4';
import { formatUnknownError } from '../errors.js';
import { type GraphClient, type GraphQueryValue } from '../graph/client.js';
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
} from '../graph/operations.js';
import { BatchRefusedError, batchChangedNothing, batchItems, batchOutputShape, batchSummary, MAX_BATCH_ITEMS, type BatchOutcome } from '../batch.js';
import { addGroupMembers, assignLicenses, createUsers, removeGroupMembers, updateUsers } from '../graph/batches.js';
import { pathSegment } from '../graph/path.js';
import { protectionPolicyFromEnv, type ProtectionPolicy } from '../graph/protection.js';

export const READ_TOOL_ANNOTATIONS = {
  readOnlyHint: true,
  destructiveHint: false,
  idempotentHint: true,
  openWorldHint: true,
} as const;

export const WRITE_TOOL_ANNOTATIONS = {
  readOnlyHint: false,
  destructiveHint: false,
  idempotentHint: false,
  openWorldHint: true,
} as const;

export const DESTRUCTIVE_TOOL_ANNOTATIONS = {
  readOnlyHint: false,
  destructiveHint: true,
  idempotentHint: true,
  openWorldHint: true,
} as const;

const userRef = z.string().trim().min(1);
const groupId = z.string().trim().min(1);
const license = z.string().trim().min(1);
const usageLocation = z
  .string()
  .trim()
  .regex(/^[A-Za-z]{2}$/, 'Use an ISO 3166-1 alpha-2 country code, e.g. "DK".');
const selectShape = z.array(z.string().trim().min(1)).max(50).optional();
/** The fields update_user (and each row of update_users) may change. */
const updateUserShape = {
  accountEnabled: z.boolean().optional(),
  displayName: z.string().trim().min(1).optional(),
  givenName: z.string().trim().min(1).optional(),
  surname: z.string().trim().min(1).optional(),
  jobTitle: z.string().trim().min(1).optional(),
  department: z.string().trim().min(1).optional(),
  companyName: z.string().trim().min(1).optional(),
  employeeType: z.string().trim().min(1).optional(),
  mobilePhone: z.string().trim().min(1).optional(),
  streetAddress: z.string().trim().min(1).optional(),
  city: z.string().trim().min(1).optional(),
  postalCode: z.string().trim().min(1).optional(),
  state: z.string().trim().min(1).optional(),
  country: z.string().trim().min(1).optional(),
  officeLocation: z.string().trim().min(1).optional(),
  usageLocation: usageLocation.optional(),
  otherMails: z.array(z.string().trim().min(1)).max(10).optional(),
  businessPhones: z.array(z.string().trim().min(1)).max(10).optional(),
};
const listShape = {
  top: z.number().int().min(1).max(999).optional(),
  filter: z.string().trim().min(1).optional(),
  select: selectShape,
  orderby: z.string().trim().min(1).optional(),
};

export interface RegisterToolsOptions {
  /** Register write/destructive tools. Off by default: the container then exposes read tools only. */
  enableWrites?: boolean;
  /**
   * Guardrails for every tool that changes an existing user: the privileged-target
   * check runs before update_user, set_usage_location, set_manager, the licence and
   * group membership tools, reset_password and the Temporary Access Pass tools.
   * Defaults to the environment (MS_ENABLE_PASSWORD_RESET, MS_ENABLE_TAP,
   * MS_PROTECTED_USERS, MS_PROTECTED_GROUPS). reset_password is registered only when
   * allowPasswordReset is true, the TAP tools only when allowTap is true.
   */
  protection?: ProtectionPolicy;
}

type RegisterTool = McpServer['registerTool'];

/**
 * Returns a registerTool that silently skips tools whose annotations are not
 * read-only when writes are disabled. Gating on the annotation (not on a name
 * list) means a new write tool is off by default until someone flips the flag.
 */
function gatedRegistrar(server: McpServer, enableWrites: boolean): RegisterTool {
  return ((name: string, config: { annotations?: { readOnlyHint?: boolean } }, cb: unknown) => {
    if (!enableWrites && config.annotations?.readOnlyHint !== true) return undefined;
    return (server.registerTool as unknown as (...args: unknown[]) => unknown)(name, config, cb);
  }) as unknown as RegisterTool;
}

export function registerMicrosoft365Tools(server: McpServer, client: GraphClient, options: RegisterToolsOptions = {}): void {
  const enableWrites = options.enableWrites ?? false;
  const policy = options.protection ?? protectionPolicyFromEnv();
  const register = gatedRegistrar(server, enableWrites);
  const registerIf = (enabled: boolean): RegisterTool =>
    enabled ? register : ((() => undefined) as unknown as RegisterTool);
  register(
    'get_user',
    {
      title: 'Get Microsoft 365 User',
      description: 'Fetch one user by object id or userPrincipalName.',
      inputSchema: { user: userRef, select: selectShape },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () => jsonToolResult(await client.get(`/users/${pathSegment(input.user, 'user')}`, readQuery(input)))),
  );

  register(
    'list_users',
    {
      title: 'List Microsoft 365 Users',
      description: 'List users with optional $top, $filter, $select, and $orderby.',
      inputSchema: { ...listShape },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await client.get('/users', readQuery(input)))),
  );

  register(
    'list_subscribed_skus',
    {
      title: 'List Subscribed SKUs',
      description: 'List tenant subscribed SKUs for license lookup and seat availability.',
      inputSchema: {},
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async () => runTool(async () => jsonToolResult(await listSubscribedSkus(client))),
  );

  register(
    'list_groups',
    {
      title: 'List Microsoft 365 Groups',
      description: 'List groups with optional $top, $filter, $select, and $orderby.',
      inputSchema: { ...listShape },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await client.get('/groups', readQuery(input)))),
  );

  register(
    'get_group',
    {
      title: 'Get Microsoft 365 Group',
      description: 'Fetch one group by object id.',
      inputSchema: { groupId, select: selectShape },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () => jsonToolResult(await client.get(`/groups/${pathSegment(input.groupId, 'groupId')}`, readQuery(input)))),
  );

  register(
    'list_group_members',
    {
      title: 'List Group Members',
      description: 'List the members of a group.',
      inputSchema: { groupId, top: z.number().int().min(1).max(999).optional() },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () =>
        jsonToolResult(await client.get(`/groups/${pathSegment(input.groupId, 'groupId')}/members`, readQuery(input))),
      ),
  );

  register(
    'get_user_license_details',
    {
      title: 'Get User License Details',
      description: 'List the licenses currently assigned to a user.',
      inputSchema: { user: userRef },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () => jsonToolResult(await client.get(`/users/${pathSegment(input.user, 'user')}/licenseDetails`))),
  );

  // --- Intune (read) ---------------------------------------------------------
  // Needs DeviceManagementManagedDevices.Read.All / DeviceManagementConfiguration.Read.All.

  register(
    'list_user_devices',
    {
      title: 'List a User\'s Intune Devices',
      description:
        'Managed devices enrolled for a user (Intune): operating system and version, model, compliance state, last check-in, ownership. Use it before asking a requester which device they use.',
      inputSchema: { user: userRef, select: selectShape },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () =>
        jsonToolResult(
          await client.get(`/users/${pathSegment(input.user, 'user')}/managedDevices`, {
            $select: (input.select ?? ['id', 'deviceName', 'operatingSystem', 'osVersion', 'model', 'manufacturer', 'complianceState', 'managedDeviceOwnerType', 'lastSyncDateTime', 'enrolledDateTime', 'azureADDeviceId']).join(','),
          }),
        ),
      ),
  );

  register(
    'list_managed_devices',
    {
      title: 'List Intune Managed Devices',
      description: 'All managed devices in the tenant with optional $filter (e.g. "operatingSystem eq \'macOS\'"), $select, $top.',
      inputSchema: { ...listShape },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await client.get('/deviceManagement/managedDevices', readQuery(input)))),
  );

  register(
    'list_device_configurations',
    {
      title: 'List Intune Configuration Profiles',
      description:
        'Device configuration profiles (Intune → Devices → Configuration), with their group assignments when includeAssignments is true. Use it to check whether a policy actually restricts what a requester describes.',
      inputSchema: { ...listShape, includeAssignments: z.boolean().optional() },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () =>
        jsonToolResult(
          await client.get('/deviceManagement/deviceConfigurations', {
            ...readQuery(input),
            ...(input.includeAssignments ? { $expand: 'assignments' } : {}),
          }),
        ),
      ),
  );

  register(
    'list_compliance_policies',
    {
      title: 'List Intune Compliance Policies',
      description: 'Device compliance policies with their group assignments when includeAssignments is true.',
      inputSchema: { ...listShape, includeAssignments: z.boolean().optional() },
      annotations: READ_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () =>
        jsonToolResult(
          await client.get('/deviceManagement/deviceCompliancePolicies', {
            ...readQuery(input),
            ...(input.includeAssignments ? { $expand: 'assignments' } : {}),
          }),
        ),
      ),
  );

  register(
    'create_user',
    {
      title: 'Create Microsoft 365 User',
      description:
        'Create a user with a generated temporary password. Returns the temporary password; store it securely and share out-of-band.',
      inputSchema: {
        displayName: z.string().trim().min(1),
        userPrincipalName: z.string().trim().min(3),
        mailNickname: z.string().trim().min(1).optional(),
        password: z.string().min(8).optional(),
        usageLocation: usageLocation.optional(),
        accountEnabled: z.boolean().optional(),
        forceChangePasswordNextSignIn: z.boolean().optional(),
        checkExisting: z.boolean().optional(),
      },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await createUser(client, input))),
  );

  register(
    'assign_license',
    {
      title: 'Assign License To User',
      description:
        'Assign a license to a user. Sets usageLocation first when provided; fails clearly if the user has no usageLocation.',
      inputSchema: {
        user: userRef,
        license,
        usageLocation: usageLocation.optional(),
        disabledPlans: z.array(z.string().trim().min(1)).max(200).optional(),
      },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () =>
        jsonToolResult(
          await assignLicense(client, {
            userId: input.user,
            license: input.license,
            usageLocation: input.usageLocation,
            disabledPlans: input.disabledPlans,
          }, policy),
        ),
      ),
  );

  register(
    'remove_license',
    {
      title: 'Remove License From User',
      description: 'Remove a license from a user.',
      inputSchema: { user: userRef, license },
      annotations: DESTRUCTIVE_TOOL_ANNOTATIONS,
    },
    async input =>
      runTool(async () => jsonToolResult(await removeLicense(client, { userId: input.user, license: input.license }, policy))),
  );

  register(
    'add_group_member',
    {
      title: 'Add Group Member',
      description: 'Add a user to a group. Idempotent when the user is already a member.',
      inputSchema: { groupId, userId: userRef },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await addGroupMember(client, input.groupId, input.userId, policy))),
  );

  register(
    'remove_group_member',
    {
      title: 'Remove Group Member',
      description: 'Remove a user from a group. Idempotent when the user is not a member.',
      inputSchema: { groupId, userId: userRef },
      annotations: DESTRUCTIVE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await removeGroupMember(client, input.groupId, input.userId, policy))),
  );

  register(
    'set_usage_location',
    {
      title: 'Set User Usage Location',
      description: 'Set a user usageLocation (required before license assignment).',
      inputSchema: { user: userRef, usageLocation },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await setUsageLocation(client, input.user, input.usageLocation, policy))),
  );

  register(
    'update_user',
    {
      title: 'Update Microsoft 365 User',
      description:
        'Update attributes on an existing user (PATCH). Use accountEnabled to enable/disable an existing account (e.g. activate a pre-created hire or disable a leaver). Only provided fields are changed.',
      inputSchema: { user: userRef, ...updateUserShape },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => {
      const { user, ...patch } = input;
      return runTool(async () => jsonToolResult(await updateUser(client, user, patch, policy)));
    },
  );

  registerIf(policy.allowPasswordReset)(
    'reset_password',
    {
      title: 'Reset User Password',
      description:
        'Give an existing (non-privileged) user a new temporary password, which they must change at next sign-in. Returns it once. Use when someone has to get into an account for the first time and the password from creation is gone, stale, or was seen by more people than it should have been.',
      inputSchema: { user: userRef },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await resetPassword(client, input.user, policy))),
  );

  register(
    'set_manager',
    {
      title: 'Set User Manager',
      description: "Set a user's manager. Provide the manager's object id or userPrincipalName.",
      inputSchema: { user: userRef, manager: userRef },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await setManager(client, input.user, input.manager, policy))),
  );

  registerIf(policy.allowTap)(
    'create_temporary_access_pass',
    {
      title: 'Create Temporary Access Pass',
      description:
        'Create a Temporary Access Pass (TAP) for passwordless first sign-in / MFA setup. Multi-use by default; regenerated until the passcode is alphanumeric so it is easy to relay. lifetimeInMinutes is bounded by the tenant TAP policy. Returns the passcode; deliver it out-of-band.',
      inputSchema: {
        user: userRef,
        lifetimeInMinutes: z.number().int().min(10).max(43200).optional(),
        isUsableOnce: z.boolean().optional(),
        startDateTime: z.string().trim().min(1).optional(),
        requireAlphanumeric: z.boolean().optional(),
        maxAttempts: z.number().int().min(1).max(20).optional(),
      },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => {
      const { user, ...tap } = input;
      return runTool(async () => jsonToolResult(await createTemporaryAccessPass(client, user, tap, policy)));
    },
  );

  registerIf(policy.allowTap)(
    'delete_temporary_access_pass',
    {
      title: 'Delete Temporary Access Pass',
      description: "Delete a user's Temporary Access Pass. With methodId deletes that pass; otherwise deletes every TAP on the user.",
      inputSchema: { user: userRef, methodId: z.string().trim().min(1).optional() },
      annotations: DESTRUCTIVE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await deleteTemporaryAccessPass(client, input.user, input.methodId, policy))),
  );

  // --- Changes in batch (src/batch.ts) -------------------------------------------
  // Each does what one single tool above does, for up to 200 rows, with the same checks per row, and writes through
  // Microsoft Graph JSON batching (20 per request). The answer has one outcome per row.

  const batchNote =
    'Every row is checked before anything is sent; the answer has one outcome per row (ok, failed with the reason, or unknown: may have been carried out). Repeat only rows that failed.';
  const batchConfig = { outputSchema: batchOutputShape() };

  register(
    'create_users',
    {
      title: 'Create Microsoft 365 Users',
      description: `Create up to ${MAX_BATCH_ITEMS} users in one call, as create_user, each with a temporary password (generated when omitted), returned per row. ${batchNote}`,
      inputSchema: {
        items: batchItems(
          z.strictObject({
            displayName: z.string().trim().min(1),
            userPrincipalName: z.string().trim().min(3),
            mailNickname: z.string().trim().min(1).optional(),
            password: z.string().min(8).optional(),
            usageLocation: usageLocation.optional(),
            accountEnabled: z.boolean().optional(),
            forceChangePasswordNextSignIn: z.boolean().optional(),
          }),
        ),
      },
      ...batchConfig,
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runBatchTool(() => createUsers(client, input.items)),
  );

  register(
    'update_users',
    {
      title: 'Update Microsoft 365 Users',
      description: `Update attributes on up to ${MAX_BATCH_ITEMS} existing users in one call, as update_user. Only provided fields change. ${batchNote}`,
      inputSchema: { items: batchItems(z.strictObject({ user: userRef, ...updateUserShape })) },
      ...batchConfig,
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runBatchTool(() => updateUsers(client, input.items, policy)),
  );

  register(
    'assign_licenses',
    {
      title: 'Assign Licenses To Users',
      description: `Assign a license to each of up to ${MAX_BATCH_ITEMS} users in one call, as assign_license. ${batchNote}`,
      inputSchema: {
        items: batchItems(
          z.strictObject({
            user: userRef,
            license,
            usageLocation: usageLocation.optional(),
            disabledPlans: z.array(z.string().trim().min(1)).max(200).optional(),
          }),
        ),
      },
      ...batchConfig,
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runBatchTool(() => assignLicenses(client, input.items, policy)),
  );

  register(
    'add_group_members',
    {
      title: 'Add Group Members',
      description: `Add up to ${MAX_BATCH_ITEMS} users to groups in one call (one group and one user per row), as add_group_member. ${batchNote}`,
      inputSchema: { items: batchItems(z.strictObject({ groupId, userId: userRef })) },
      ...batchConfig,
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runBatchTool(() => addGroupMembers(client, input.items, policy)),
  );

  register(
    'remove_group_members',
    {
      title: 'Remove Group Members',
      description: `Remove up to ${MAX_BATCH_ITEMS} users from groups in one call (one group and one user per row), as remove_group_member. ${batchNote}`,
      inputSchema: { items: batchItems(z.strictObject({ groupId, userId: userRef })) },
      ...batchConfig,
      annotations: DESTRUCTIVE_TOOL_ANNOTATIONS,
    },
    async input => runBatchTool(() => removeGroupMembers(client, input.items, policy)),
  );

  register(
    'activate_pim_role',
    {
      title: 'Activate PIM Role (self)',
      description:
        'Just-in-time PIM elevation: the delegated caller self-activates one of their own ELIGIBLE directory roles (e.g. Authentication Administrator, needed for Temporary Access Pass) for a bounded window. Requires a delegated token; fails if the caller is not eligible.',
      inputSchema: {
        roleDefinitionId: z.string().trim().min(1),
        duration: z.string().trim().min(1).optional(),
        justification: z.string().trim().min(1).optional(),
        directoryScopeId: z.string().trim().min(1).optional(),
      },
      annotations: WRITE_TOOL_ANNOTATIONS,
    },
    async input => runTool(async () => jsonToolResult(await pimSelfActivateRole(client, input))),
  );
}

async function runTool(call: () => Promise<ReturnType<typeof jsonToolResult>>) {
  try {
    return await call();
  } catch (error) {
    return {
      isError: true,
      content: [{ type: 'text' as const, text: formatUnknownError(error) }],
    };
  }
}

/**
 * A batch tool's answer: what happened to the rows first, then the outcome per row (also as structuredContent). An
 * error only when every row certainly failed, or when a row did not pass the check and nothing was sent.
 */
async function runBatchTool(run: () => Promise<BatchOutcome>) {
  let outcome: BatchOutcome;
  try {
    outcome = await run();
  } catch (error) {
    const text = error instanceof BatchRefusedError ? error.message : formatUnknownError(error);
    return { isError: true, content: [{ type: 'text' as const, text }] };
  }
  return {
    ...(batchChangedNothing(outcome) ? { isError: true } : {}),
    content: [
      { type: 'text' as const, text: batchSummary(outcome) },
      { type: 'text' as const, text: JSON.stringify(outcome, null, 2) },
    ],
    structuredContent: outcome as unknown as Record<string, unknown>,
  };
}

function readQuery(input: {
  top?: number;
  filter?: string;
  select?: string[];
  orderby?: string;
}): Record<string, GraphQueryValue> {
  const query: Record<string, GraphQueryValue> = {};
  if (input.top !== undefined) query.$top = input.top;
  if (input.filter) query.$filter = input.filter;
  if (input.orderby) query.$orderby = input.orderby;
  if (input.select && input.select.length) query.$select = input.select.join(',');
  return query;
}

function jsonToolResult(data: unknown) {
  return {
    content: [
      {
        type: 'text' as const,
        text: JSON.stringify(data, null, 2),
      },
    ],
  };
}
