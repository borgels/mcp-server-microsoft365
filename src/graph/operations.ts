import { randomBytes } from 'node:crypto';
import { GraphHttpError } from '../errors.js';
import type { GraphClient } from './client.js';
import { resolveSkuId, type SkuResolution, type SubscribedSku } from './licenses.js';
import { assertSafePathParam, pathSegment } from './path.js';
import {
  assertGroupNotProtected,
  assertUserNotPrivileged,
  listAll,
  ProtectedTargetError,
  protectionPolicyFromEnv,
  type ProtectionPolicy,
} from './protection.js';

export interface CreateUserInput {
  displayName: string;
  userPrincipalName: string;
  mailNickname?: string;
  password?: string;
  usageLocation?: string;
  accountEnabled?: boolean;
  forceChangePasswordNextSignIn?: boolean;
  /** Defaults to true: GET the UPN first and fail clearly if it already exists. */
  checkExisting?: boolean;
}

export interface CreateUserResult {
  id: string;
  /** False when the new object was still not addressable by UPN when we gave up waiting. */
  replicated: boolean;
  userPrincipalName: string;
  displayName: string;
  usageLocation?: string;
  temporaryPassword: string;
  generatedPassword: boolean;
}

export interface AssignLicenseInput {
  userId: string;
  license: string;
  usageLocation?: string;
  disabledPlans?: string[];
}

export interface RemoveLicenseInput {
  userId: string;
  license: string;
}

/**
 * Generate a strong temporary password: base64url random material plus a
 * complexity suffix guaranteeing upper, lower, digit, and symbol classes.
 */
export function generateTempPassword(): string {
  const material = randomBytes(18).toString('base64url').replace(/[-_]/g, '');
  return `${material}Aa1!`;
}

export async function upnExists(client: GraphClient, userPrincipalName: string): Promise<boolean> {
  try {
    await client.get(`/users/${pathSegment(userPrincipalName, 'userPrincipalName')}`, { $select: 'id' });
    return true;
  } catch (error) {
    if (error instanceof GraphHttpError && error.status === 404) {
      return false;
    }
    throw error;
  }
}

/**
 * Wait until a newly created user answers by userPrincipalName.
 *
 * Entra replicates a new directory object asynchronously: the POST returns an
 * id, and for a few seconds afterwards a write that addresses the same user by
 * UPN still gets `404 Request_ResourceNotFound`. Seen live one second after
 * creation, on `PUT /users/{upn}/manager/$ref`, which aborted an
 * onboarding that had only just started.
 *
 * The caller cannot reasonably be asked to sleep, and retrying every 404 would
 * slow down the paths that legitimately expect one (removeManager treats it as
 * "no manager set"), so the wait belongs here: the one place that knows an
 * object was JUST created and is therefore expected to appear.
 */
async function waitForUser(client: GraphClient, userPrincipalName: string, attempts = 8, delayMs = 1_500): Promise<boolean> {
  for (let attempt = 0; attempt < attempts; attempt += 1) {
    if (await upnExists(client, userPrincipalName)) return true;
    await new Promise(resolve => setTimeout(resolve, delayMs));
  }
  return upnExists(client, userPrincipalName);
}

export async function createUser(client: GraphClient, input: CreateUserInput): Promise<CreateUserResult> {
  const userPrincipalName = input.userPrincipalName.trim();
  const displayName = input.displayName.trim();
  const mailNickname = (input.mailNickname?.trim() || defaultMailNickname(userPrincipalName));

  if (input.checkExisting !== false && (await upnExists(client, userPrincipalName))) {
    throw new Error(
      `A user with userPrincipalName "${userPrincipalName}" already exists. Choose a different UPN or update the existing user.`,
    );
  }

  const generatedPassword = !input.password;
  const password = input.password ?? generateTempPassword();

  const body: Record<string, unknown> = {
    accountEnabled: input.accountEnabled ?? true,
    displayName,
    mailNickname,
    userPrincipalName,
    passwordProfile: {
      password,
      forceChangePasswordNextSignIn: input.forceChangePasswordNextSignIn ?? true,
    },
  };

  if (input.usageLocation) {
    body.usageLocation = input.usageLocation;
  }

  const response = await client.post<{ id: string; userPrincipalName: string; displayName: string; usageLocation?: string }>(
    '/users',
    body,
  );

  const created = response.data;
  // Do not hand back a user the next call cannot address yet.
  const replicated = await waitForUser(client, created.userPrincipalName ?? userPrincipalName);

  return {
    id: created.id,
    replicated,
    userPrincipalName: created.userPrincipalName ?? userPrincipalName,
    displayName: created.displayName ?? displayName,
    usageLocation: created.usageLocation ?? input.usageLocation,
    temporaryPassword: password,
    generatedPassword,
  };
}

export async function setUsageLocation(
  client: GraphClient,
  userId: string,
  usageLocation: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; usageLocation: string }> {
  const objectId = await assertUserNotPrivileged(client, userId, policy);
  await patchUsageLocation(client, objectId, usageLocation);
  return { userId, usageLocation };
}

/** The PATCH itself, for callers that have run the guard already. */
async function patchUsageLocation(client: GraphClient, userId: string, usageLocation: string): Promise<void> {
  await client.patch(`/users/${pathSegment(userId, 'userId')}`, { usageLocation });
}

export async function listSubscribedSkus(client: GraphClient): Promise<SubscribedSku[]> {
  const response = await client.get<{ value?: SubscribedSku[] }>('/subscribedSkus');
  return response.data?.value ?? [];
}

export async function getUserUsageLocation(client: GraphClient, userId: string): Promise<string | undefined> {
  const response = await client.get<{ usageLocation?: string | null }>(`/users/${pathSegment(userId, 'userId')}`, {
    $select: 'usageLocation',
  });
  const location = response.data?.usageLocation;
  return location ? location : undefined;
}

export async function assignLicense(
  client: GraphClient,
  input: AssignLicenseInput,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; assigned: SkuResolution; usageLocation: string }> {
  assertSafePathParam(input.userId, 'userId');
  // Every request below addresses the object the guard checked, by its object id.
  const objectId = await assertUserNotPrivileged(client, input.userId, policy);
  // usageLocation MUST be set before assigning a license, otherwise Graph
  // rejects the assignment with an "invalid usage location" error.
  let usageLocation = input.usageLocation?.trim();
  if (usageLocation) {
    await patchUsageLocation(client, objectId, usageLocation);
  } else {
    usageLocation = await getUserUsageLocation(client, objectId);
    if (!usageLocation) {
      throw new Error(
        `Cannot assign a license: user ${input.userId} has no usageLocation set. Provide a usageLocation (ISO 3166-1 alpha-2, e.g. "DK") so it can be set before the license is assigned.`,
      );
    }
  }

  const skus = await listSubscribedSkus(client);
  const resolved = resolveSkuId(skus, input.license);
  if (!resolved) {
    throw new Error(
      `Could not resolve license "${input.license}" against the tenant's subscribed SKUs. Available SKUs: ${describeSkus(skus)}.`,
    );
  }

  if (resolved.available <= 0) {
    throw new Error(
      `No available seats for license "${resolved.skuPartNumber}" (enabled=${resolved.enabled}, consumed=${resolved.consumed}). Free a seat or buy more before assigning.`,
    );
  }

  await client.post(`/users/${pathSegment(objectId, 'userId')}/assignLicense`, {
    addLicenses: [{ skuId: resolved.skuId, disabledPlans: input.disabledPlans ?? [] }],
    removeLicenses: [],
  });

  return { userId: input.userId, assigned: resolved, usageLocation };
}

export async function removeLicense(
  client: GraphClient,
  input: RemoveLicenseInput,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; removed: SkuResolution }> {
  assertSafePathParam(input.userId, 'userId');
  const objectId = await assertUserNotPrivileged(client, input.userId, policy);
  const skus = await listSubscribedSkus(client);
  const resolved = resolveSkuId(skus, input.license);
  if (!resolved) {
    throw new Error(
      `Could not resolve license "${input.license}" against the tenant's subscribed SKUs. Available SKUs: ${describeSkus(skus)}.`,
    );
  }

  await client.post(`/users/${pathSegment(objectId, 'userId')}/assignLicense`, {
    addLicenses: [],
    removeLicenses: [resolved.skuId],
  });

  return { userId: input.userId, removed: resolved };
}

export async function addGroupMember(
  client: GraphClient,
  groupId: string,
  userId: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ groupId: string; userId: string; added: boolean; alreadyMember: boolean }> {
  // The group and the user as the guard found them: a reference by login name is not a valid directory object.
  const groupObjectId = await assertGroupNotProtected(client, groupId, policy);
  const userObjectId = await assertUserNotPrivileged(client, userId, policy);
  try {
    await client.post(`/groups/${pathSegment(groupObjectId, 'groupId')}/members/$ref`, {
      '@odata.id': client.directoryObjectUrl(userObjectId),
    });
    return { groupId, userId, added: true, alreadyMember: false };
  } catch (error) {
    if (isAlreadyMemberError(error)) {
      return { groupId, userId, added: false, alreadyMember: true };
    }
    throw error;
  }
}

export async function removeGroupMember(
  client: GraphClient,
  groupId: string,
  userId: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ groupId: string; userId: string; removed: boolean; alreadyAbsent: boolean }> {
  // Graph removes a member by object id only: a login name in the path gives 404, which must never read as "not a
  // member". The ids are the ones the guard checked.
  const groupObjectId = await assertGroupNotProtected(client, groupId, policy);
  const userObjectId = await assertUserNotPrivileged(client, userId, policy);
  try {
    await client.delete(`/groups/${pathSegment(groupObjectId, 'groupId')}/members/${pathSegment(userObjectId, 'userId')}/$ref`);
    return { groupId, userId, removed: true, alreadyAbsent: false };
  } catch (error) {
    // A 404 is "already removed" only when the group's own member list shows the user is not in it. If the list says
    // the user is a member, or cannot be read, the original error stands.
    if (error instanceof GraphHttpError && error.status === 404 && !(await isDirectMember(client, groupObjectId, userObjectId))) {
      return { groupId, userId, removed: false, alreadyAbsent: true };
    }
    throw error;
  }
}

/** Whether `userObjectId` is a direct member of the group. Throws when the member list cannot be read. */
export async function isDirectMember(client: GraphClient, groupObjectId: string, userObjectId: string): Promise<boolean> {
  const members = await listAll<{ id?: string }>(client, `/groups/${pathSegment(groupObjectId, 'groupId')}/members`, {
    $select: 'id',
    $top: '999',
  });
  const wanted = userObjectId.toLowerCase();
  return members.some(member => typeof member.id === 'string' && member.id.toLowerCase() === wanted);
}

/** Attributes that {@link updateUser} may PATCH onto an existing user. */
export interface UpdateUserInput {
  accountEnabled?: boolean;
  displayName?: string;
  givenName?: string;
  surname?: string;
  jobTitle?: string;
  department?: string;
  companyName?: string;
  employeeType?: string;
  mobilePhone?: string;
  streetAddress?: string;
  city?: string;
  postalCode?: string;
  state?: string;
  country?: string;
  officeLocation?: string;
  usageLocation?: string;
  otherMails?: string[];
  businessPhones?: string[];
}

export const UPDATE_USER_FIELDS: readonly (keyof UpdateUserInput)[] = [
  'accountEnabled',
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
  'otherMails',
  'businessPhones',
];

/**
 * PATCH a curated set of attributes onto an existing user. Enables/disables the
 * account (`accountEnabled`) and updates profile fields; only keys present in
 * the input are sent. Graph returns 204 No Content on success.
 */
export async function updateUser(
  client: GraphClient,
  userId: string,
  patch: UpdateUserInput,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; updated: string[] }> {
  const body: Record<string, unknown> = {};
  for (const key of UPDATE_USER_FIELDS) {
    if (patch[key] !== undefined) {
      body[key] = patch[key];
    }
  }

  const updated = Object.keys(body);
  if (updated.length === 0) {
    throw new Error('updateUser requires at least one field to change.');
  }

  const objectId = await assertUserNotPrivileged(client, userId, policy);
  await client.patch(`/users/${pathSegment(objectId, 'userId')}`, body);
  return { userId, updated };
}

/**
 * Give an existing user a fresh temporary password, to be changed at next sign-in.
 *
 * The one case that needs it: someone must get into an account they have never
 * used, and the password from creation is gone, stale or was seen by more people
 * than it should have been. The new one is returned once and never stored here.
 */
export async function resetPassword(
  client: GraphClient,
  userId: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; temporaryPassword: string; forceChangePasswordNextSignIn: true }> {
  if (!policy.allowPasswordReset) {
    throw new ProtectedTargetError('Password reset is disabled. Set MS_ENABLE_PASSWORD_RESET=true (in addition to MS_ENABLE_WRITES=true) to allow it.');
  }
  const objectId = await assertUserNotPrivileged(client, userId, policy);
  const temporaryPassword = generateTempPassword();
  await client.request({
    method: 'PATCH',
    path: `/users/${pathSegment(objectId, 'userId')}`,
    body: { passwordProfile: { password: temporaryPassword, forceChangePasswordNextSignIn: true } },
  });
  return { userId, temporaryPassword, forceChangePasswordNextSignIn: true };
}

/** Set a user's manager (`manager/$ref`). Pass an object id or userPrincipalName. */
export async function setManager(
  client: GraphClient,
  userId: string,
  managerId: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; managerId: string; managerObjectId: string }> {
  // The user whose manager changes is the object that is written, so it must be an ordinary user. The manager is
  // only referenced: its own account is not changed, and an administrator may well be someone's manager.
  const objectId = await assertUserNotPrivileged(client, userId, policy);
  // /directoryObjects addresses an OBJECT ID and nothing else. The tool takes a
  // userRef like every other tool here, so a UPN arrives routinely and produced
  // `400 Request_BadRequest: Invalid object identifier 'manager@example.com'`.
  // Resolve it rather than making every caller remember.
  const managerObjectId = await resolveObjectId(client, managerId);
  await client.request({
    method: 'PUT',
    path: `/users/${pathSegment(objectId, 'userId')}/manager/$ref`,
    body: { '@odata.id': client.directoryObjectUrl(managerObjectId) },
  });
  return { userId, managerId, managerObjectId };
}

export const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** An object id passes through; anything else is looked up as a user. */
async function resolveObjectId(client: GraphClient, ref: string): Promise<string> {
  if (OBJECT_ID.test(ref.trim())) return ref.trim();
  const response = await client.get<{ id?: string }>(`/users/${pathSegment(ref, 'ref')}`, { $select: 'id' });
  const id = response.data?.id;
  if (!id) throw new Error(`Could not resolve "${ref}" to a directory object id.`);
  return id;
}

/** Remove a user's manager assignment. Idempotent when no manager is set. */
export async function removeManager(
  client: GraphClient,
  userId: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; removed: boolean }> {
  const objectId = await assertUserNotPrivileged(client, userId, policy);
  try {
    await client.delete(`/users/${pathSegment(objectId, 'userId')}/manager/$ref`);
    return { userId, removed: true };
  } catch (error) {
    if (error instanceof GraphHttpError && error.status === 404) {
      return { userId, removed: false };
    }
    throw error;
  }
}

export interface CreateTapInput {
  /** Minutes the pass is valid. Bounded by the tenant TAP policy (Graph errors if it exceeds the cap). */
  lifetimeInMinutes?: number;
  /** Multi-use when false (default), single-use when true. */
  isUsableOnce?: boolean;
  /** ISO 8601 activation time; the pass is valid from this moment (future-dating supported). */
  startDateTime?: string;
  /** When true (default), regenerate until the passcode is purely alphanumeric. */
  requireAlphanumeric?: boolean;
  /** Max regeneration attempts when requiring alphanumeric (default 8). */
  maxAttempts?: number;
}

interface GraphTapMethod {
  id: string;
  temporaryAccessPass: string;
  isUsableOnce?: boolean;
  lifetimeInMinutes?: number;
  startDateTime?: string;
  methodUsabilityReason?: string;
}

export interface CreateTapResult {
  userId: string;
  id: string;
  temporaryAccessPass: string;
  isUsableOnce: boolean;
  lifetimeInMinutes?: number;
  startDateTime?: string;
  methodUsabilityReason?: string;
  attempts: number;
}

const ALPHANUMERIC = /^[A-Za-z0-9]+$/;

function tapMethodsPath(userId: string): string {
  return `/users/${pathSegment(userId, 'userId')}/authentication/temporaryAccessPassMethods`;
}

/**
 * Create a Temporary Access Pass for a user. Some tenants issue passcodes
 * containing symbols (e.g. `^@#$`); when {@link CreateTapInput.requireAlphanumeric}
 * is set (the default) any non-alphanumeric pass is deleted and regenerated up
 * to `maxAttempts` times so the pass is easy to relay over SMS/print/email.
 */
export async function createTemporaryAccessPass(
  client: GraphClient,
  userId: string,
  input: CreateTapInput = {},
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<CreateTapResult> {
  assertTapAllowed(policy);
  const path = tapMethodsPath(await assertUserNotPrivileged(client, userId, policy));
  const requireAlphanumeric = input.requireAlphanumeric !== false;
  const maxAttempts = Math.max(1, input.maxAttempts ?? 8);

  const body: Record<string, unknown> = { isUsableOnce: input.isUsableOnce ?? false };
  if (input.lifetimeInMinutes !== undefined) body.lifetimeInMinutes = input.lifetimeInMinutes;
  if (input.startDateTime) body.startDateTime = input.startDateTime;

  let attempts = 0;
  while (attempts < maxAttempts) {
    attempts += 1;
    const response = await client.post<GraphTapMethod>(path, body);
    const tap = response.data;

    if (!requireAlphanumeric || ALPHANUMERIC.test(tap.temporaryAccessPass)) {
      return {
        userId,
        id: tap.id,
        temporaryAccessPass: tap.temporaryAccessPass,
        isUsableOnce: tap.isUsableOnce ?? (input.isUsableOnce ?? false),
        lifetimeInMinutes: tap.lifetimeInMinutes,
        startDateTime: tap.startDateTime,
        methodUsabilityReason: tap.methodUsabilityReason,
        attempts,
      };
    }

    // Non-alphanumeric passcode: delete it and try again.
    await client.delete(`${path}/${pathSegment(tap.id, 'id')}`);
  }

  throw new Error(
    `Could not generate an alphanumeric Temporary Access Pass after ${maxAttempts} attempts. Retry or set requireAlphanumeric=false.`,
  );
}

/**
 * Delete a user's Temporary Access Pass. With `methodId`, deletes that pass;
 * otherwise deletes every TAP currently on the user.
 */
export async function deleteTemporaryAccessPass(
  client: GraphClient,
  userId: string,
  methodId?: string,
  policy: ProtectionPolicy = protectionPolicyFromEnv(),
): Promise<{ userId: string; deleted: string[] }> {
  assertTapAllowed(policy);
  const path = tapMethodsPath(await assertUserNotPrivileged(client, userId, policy));

  if (methodId) {
    await client.delete(`${path}/${pathSegment(methodId, 'methodId')}`);
    return { userId, deleted: [methodId] };
  }

  const existing = await client.get<{ value?: GraphTapMethod[] }>(path);
  const ids = (existing.data?.value ?? []).map(method => method.id);
  for (const id of ids) {
    await client.delete(`${path}/${pathSegment(id, 'id')}`);
  }
  return { userId, deleted: ids };
}

export interface PimSelfActivateInput {
  /** Role definition/template GUID to activate (e.g. Authentication Administrator). */
  roleDefinitionId: string;
  /** ISO 8601 duration of the activation window (default PT1H). */
  duration?: string;
  justification?: string;
  /** Directory scope; '/' (tenant) by default. */
  directoryScopeId?: string;
}

export interface PimSelfActivateResult {
  id: string;
  status: string;
  roleDefinitionId: string;
  principalId: string;
  duration: string;
}

/**
 * Just-in-time PIM elevation: the *delegated* caller self-activates one of their
 * own ELIGIBLE directory roles for a bounded window. Requires a delegated token
 * (there is no signed-in user under app-only). Succeeds only if the caller is
 * PIM-eligible for the role — otherwise Graph rejects it, which the caller treats
 * as "not permitted" and degrades gracefully.
 */
export async function pimSelfActivateRole(
  client: GraphClient,
  input: PimSelfActivateInput,
): Promise<PimSelfActivateResult> {
  const me = await client.get<{ id?: string }>('/me', { $select: 'id' });
  const principalId = me.data?.id;
  if (!principalId) {
    throw new Error('Could not resolve the signed-in user; PIM self-activation requires a delegated token.');
  }

  const duration = input.duration ?? 'PT1H';
  const body = {
    action: 'selfActivate',
    principalId,
    roleDefinitionId: input.roleDefinitionId,
    directoryScopeId: input.directoryScopeId ?? '/',
    justification: input.justification ?? 'mcp-server-microsoft365: just-in-time activation for an automated task',
    scheduleInfo: {
      startDateTime: new Date().toISOString(),
      expiration: { type: 'afterDuration', duration },
    },
  };

  const response = await client.post<{ id: string; status?: string }>(
    '/roleManagement/directory/roleAssignmentScheduleRequests',
    body,
  );
  return {
    id: response.data.id,
    status: response.data.status ?? 'Provisioned',
    roleDefinitionId: input.roleDefinitionId,
    principalId,
    duration,
  };
}

function assertTapAllowed(policy: ProtectionPolicy): void {
  if (!policy.allowTap) {
    throw new ProtectedTargetError('Temporary Access Pass management is disabled. Set MS_ENABLE_TAP=true (in addition to MS_ENABLE_WRITES=true) to allow it.');
  }
}

function isAlreadyMemberError(error: unknown): boolean {
  if (!(error instanceof GraphHttpError)) {
    return false;
  }
  if (error.status !== 400) {
    return false;
  }
  return /already exist|already a member|added object references already exist/i.test(error.message);
}

export function defaultMailNickname(userPrincipalName: string): string {
  const local = userPrincipalName.split('@')[0] ?? userPrincipalName;
  const cleaned = local.replace(/[^A-Za-z0-9._-]/g, '');
  return cleaned || 'user';
}

function describeSkus(skus: readonly SubscribedSku[]): string {
  if (!skus.length) {
    return '(none)';
  }
  return skus
    .map(sku => `${sku.skuPartNumber} (${(sku.prepaidUnits?.enabled ?? 0) - (sku.consumedUnits ?? 0)} available)`)
    .join(', ');
}
