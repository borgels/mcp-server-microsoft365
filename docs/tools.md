# Tools

## Scope

Read tools (enabled by default):

- `get_user`, `list_users`
- `list_subscribed_skus` (license lookup and seat availability)
- `list_groups`, `get_group`, `list_group_members`
- `get_user_license_details`

Write tools (disabled by default):

- `create_user`
- `update_user` (PATCH attributes on an existing user, incl. `accountEnabled` to enable/disable — e.g. activate a pre-created hire or disable a leaver)
- `set_manager`
- `assign_license`, `remove_license`
- `add_group_member`, `remove_group_member`
- `set_usage_location`
- `create_temporary_access_pass` (passwordless first sign-in / MFA setup; regenerated until alphanumeric), `delete_temporary_access_pass`
- `activate_pim_role` (just-in-time PIM self-activation of an *eligible* directory role, e.g. Authentication Administrator for TAP — delegated mode only)

Changes in batch (disabled by default, like the write tools): each does what one
single tool does, for **1 to 200 rows per call** (`items`), with the same checks
per row, and writes through Microsoft Graph JSON batching (`POST /$batch`, 20
requests per batch request; 4 against one mailbox):

| Batch tool | Single tool |
| --- | --- |
| `create_users` | `create_user` (a login name that exists is not sent; each row returns its temporary password) |
| `update_users` | `update_user` |
| `assign_licenses` | `assign_license` (free seats are counted across the call) |
| `add_group_members` | `add_group_member` |
| `remove_group_members` | `remove_group_member` |
| `move_messages` | `move_message` (personal, delegated access) |
| `mark_messages` | `mark_message` (personal, delegated access) |
| `create_events` | `create_event` (personal, delegated access) |

Every row is checked before anything is sent: one bad row and nothing is sent,
and the error names the row (`items[3]`). Then each row passes its single tool's
checks just before its chunk is sent, the privileged-target guard included, so a
batch can never change an administrator or a role-assignable group; a row
refused there is `failed` and the others go on. The answer has one outcome per
row: `ok`, `failed` (certainly not carried out, with the reason) or `unknown`
(it may have been carried out: check it before repeating it). After a 401, 403
or 429 no more chunks are sent. In the gateway catalog each batch tool has
`batch: { itemsField: 'items', maxItems, itemLogFields }`, the fields of a row
that are safe to log (ids, dates, enums; never names, addresses or free text).

## Intune (read)

`list_user_devices`, `list_managed_devices`, `list_device_configurations` and
`list_compliance_policies` read Intune through Graph (`/users/{id}/managedDevices`,
`/deviceManagement/...`). They need the application permissions
`DeviceManagementManagedDevices.Read.All` and `DeviceManagementConfiguration.Read.All`.
Pass `includeAssignments: true` to expand group assignments on policies.

## Provisioning workflow

1. `list_subscribed_skus` to see which licenses exist and how many seats are
   free.
2. `create_user` with a `displayName` and `userPrincipalName`. A strong
   temporary password is generated when you do not supply one, and returned in
   the result with `forceChangePasswordNextSignIn` set. Store it securely and
   share it out-of-band. `create_user` fails clearly if the UPN already exists.
3. `assign_license` with a friendly name (`E3`), a `skuPartNumber`
   (`ENTERPRISEPACK`), or a SKU GUID. Pass `usageLocation` on the same call for a
   brand-new user.
4. `add_group_member` to place the user in the right groups. It is idempotent:
   an already-a-member response is treated as success.

### The usageLocation gotcha

Microsoft Graph rejects a license assignment for a user with no `usageLocation`
(the classic "License assignment failed because of an invalid usage location"
error). This server sets `usageLocation` **first**:

- If you pass `usageLocation` to `assign_license`, it is `PATCH`ed onto the user
  before the license is assigned.
- If you do not, the server reads the user's current `usageLocation` and returns
  a clear, actionable error when it is missing — rather than letting Graph fail
  cryptically.

`usageLocation` is an ISO 3166-1 alpha-2 country code, e.g. `DK`.

### License resolution

`assign_license` / `remove_license` accept a friendly name, a `skuPartNumber`,
or a SKU GUID. The server fetches `/subscribedSkus` (no `$filter`; it matches
client-side) and:

- matches a GUID directly against `skuId`;
- otherwise matches `skuPartNumber` case-insensitively;
- otherwise maps a friendly name (e.g. `E3` → `ENTERPRISEPACK` / `SPE_E3`,
  `E5` → `ENTERPRISEPREMIUM` / `SPE_E5`) to the first candidate the tenant owns;
- checks availability (`prepaidUnits.enabled - consumedUnits`) and refuses to
  assign when no seats are free.

## Rate limiting

On HTTP 429, the raised `GraphHttpError` carries the `Retry-After` value and the
Graph `request-id`, so callers can retry.
