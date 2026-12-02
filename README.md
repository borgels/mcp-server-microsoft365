# mcp-server-microsoft365

TypeScript MCP server for Microsoft 365 / Entra ID via Microsoft Graph. It runs
app-only (client-credentials) and is intentionally boring good: typed,
documented, read-first, least-privilege, credential-sane, and idempotent where
Graph allows it. Its focus is identity provisioning — create a user, assign a
license, manage group membership — plus the supporting reads you need to do that
safely.

This is an independent, unofficial project. It is not developed, endorsed or supported by Microsoft.

> **Disclaimer:** "Microsoft
> 365", "Microsoft Graph", and "Entra ID" are referenced only to describe what
> this server talks to. You need your own Entra ID app registration, and use of
> Microsoft Graph is subject to Microsoft's own terms.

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

## Authentication modes

The server authenticates to Graph in one of three ways, chosen by which options
are set (never as tool arguments):

- **App-only (client credentials)** — `MS_TENANT_ID` + `MS_CLIENT_ID` + `MS_CLIENT_SECRET`. Acts as the app; requires the application permissions below.
- **Delegated (on-behalf-of a user)** — a `refreshToken` option / `MS_REFRESH_TOKEN` (plus the app's `MS_CLIENT_ID`/`MS_CLIENT_SECRET`/`MS_TENANT_ID`). The server mints short-lived **delegated** access tokens via the `refresh_token` grant, so calls act as the consenting user and are **bounded by that user's own roles**. Entra rotates the refresh token on use; the latest is exposed on the client (`latestRefreshToken`) so the host can persist it. `activate_pim_role` only works in this mode.
- **Static token** — a pre-fetched `MS_ACCESS_TOKEN` / `accessToken` (short-circuits the grants).

## Least-privilege application permissions

Grant the app registration only what it needs, then admin-consent:

| Task | Application permission |
| --- | --- |
| Read users and groups | `User.Read.All` |
| Create users | `User.Create` (or `User.ReadWrite.All`) |
| Update users / set manager / enable-disable | `User.ReadWrite.All` |
| Read license/SKU state | `LicenseAssignment.Read.All` |
| Assign / remove licenses | `LicenseAssignment.ReadWrite.All` |
| Manage group membership | `GroupMember.ReadWrite.All` |
| Create / delete Temporary Access Pass | `UserAuthenticationMethod.ReadWrite.All` |
| Privileged-target check (before every change to an existing user) | `RoleManagement.Read.Directory` + `GroupMember.Read.All` (or `Directory.Read.All`) |
| Read Intune devices (`list_user_devices`, `list_managed_devices`) | `DeviceManagementManagedDevices.Read.All` |
| Read Intune configuration / compliance policies | `DeviceManagementConfiguration.Read.All` |
| JIT PIM role activation (`activate_pim_role`, delegated) | delegated `RoleManagement.ReadWrite.Directory` (bounded by the user's eligible roles) |

`User.Create` is narrower than `User.ReadWrite.All`; use it when you only need to
provision new users. `update_user` and `set_manager` require `User.ReadWrite.All`.
Reading SKUs (`/subscribedSkus`) is covered by `LicenseAssignment.Read.All`.

**Temporary Access Pass** additionally requires the app to hold the **Authentication
Administrator** (or Privileged Authentication Administrator) directory role —
`UserAuthenticationMethod.ReadWrite.All` alone is not sufficient to manage another
user's authentication methods. Assign the role to the app's service principal in
**Entra ID → Roles and administrators**, and ensure the tenant's TAP policy is
enabled (it also caps `lifetimeInMinutes`).

## App registration and admin consent

1. In the Entra admin center, register an application (single tenant).
2. Under **Certificates & secrets**, create a client secret and copy its value.
3. Under **API permissions**, add the Microsoft Graph *Application* permissions
   above, then click **Grant admin consent**.
4. Copy the **Directory (tenant) ID** and **Application (client) ID**.

## Setup

Install dependencies and build the CLI:

```sh
npm install
npm run build
```

Provide credentials through the environment. The server never accepts them as
tool arguments.

```sh
export MS_TENANT_ID="contoso.onmicrosoft.com"   # or the tenant GUID
export MS_CLIENT_ID="your-application-client-id"
export MS_CLIENT_SECRET="your-client-secret"
```

Optional settings:

```sh
export MS_GRAPH_BASE_URL="https://graph.microsoft.com/v1.0"
export MS_TIMEOUT_MS=30000
# export MS_AUTHORITY_HOST="https://login.microsoftonline.com"
```

If another process manages tokens, provide a bearer token directly:

```sh
export MS_ACCESS_TOKEN="your-access-token"
```

## Claude or Cursor config

Use the stdio server for local MCP clients:

```json
{
  "mcpServers": {
    "microsoft365": {
      "command": "node",
      "args": ["/absolute/path/to/mcp-server-microsoft365/dist/transports/stdio.js"],
      "env": {
        "MS_TENANT_ID": "contoso.onmicrosoft.com",
        "MS_CLIENT_ID": "your-application-client-id",
        "MS_CLIENT_SECRET": "your-client-secret"
      }
    }
  }
}
```

During development:

```json
{
  "mcpServers": {
    "microsoft365": {
      "command": "npm",
      "args": ["run", "dev", "--prefix", "/absolute/path/to/mcp-server-microsoft365"],
      "env": {
        "MS_TENANT_ID": "contoso.onmicrosoft.com",
        "MS_CLIENT_ID": "your-application-client-id",
        "MS_CLIENT_SECRET": "your-client-secret"
      }
    }
  }
}
```

## Intune (read)

`list_user_devices`, `list_managed_devices`, `list_device_configurations` and
`list_compliance_policies` read Intune through Graph (`/users/{id}/managedDevices`,
`/deviceManagement/...`). They need the application permissions
`DeviceManagementManagedDevices.Read.All` and `DeviceManagementConfiguration.Read.All`.
Pass `includeAssignments: true` to expand group assignments on policies.

## Write gating

All write and destructive tools (`create_user`, `assign_license`, `add_group_member`,
`create_temporary_access_pass`, ...) are **only registered when `MS_ENABLE_WRITES=true`**.
The default is read-only, so a container started without the flag exposes the seven
read tools and nothing else; callers see write tools as unknown rather than forbidden.
Gating is by tool annotation (`readOnlyHint`), so a new write tool is off by default.

### Account-takeover operations

Password reset and Temporary Access Pass hand a working credential to whoever
called the tool, so they have their own opt-in on top of `MS_ENABLE_WRITES=true`:

| Variable | Default | Effect |
| --- | --- | --- |
| `MS_ENABLE_PASSWORD_RESET` | `false` | Registers `reset_password` (only exactly `true` enables it). |
| `MS_ENABLE_TAP` | `false` | Registers `create_temporary_access_pass` / `delete_temporary_access_pass`. |
| `MS_PROTECTED_USERS` | empty | Comma-separated object ids / UPNs / mail addresses that are always refused. |
| `MS_PROTECTED_GROUPS` | empty | Comma-separated group object ids / display names / mailNicknames that are always refused. |

Before every change to an existing user (`update_user`, `set_usage_location`,
`set_manager`, `assign_license`, `remove_license`, `add_group_member`,
`remove_group_member`, `reset_password`, `create_temporary_access_pass` and
`delete_temporary_access_pass`) the server checks the user, and for a group
membership the group, and **refuses** when:

- the user holds a directory role (`transitiveMemberOf` contains a `directoryRole`)
  or has any entry in `/roleManagement/directory/roleAssignments` (including
  administrative-unit scoped roles);
- the user is a member of a role-assignable group, or of a group in `MS_PROTECTED_GROUPS`;
- the user matches `MS_PROTECTED_USERS`;
- the group is role-assignable (`isAssignableToRole=true`) or is in `MS_PROTECTED_GROUPS`.

If any of these lookups fails (missing permission, throttling, unexpected
response) the operation is refused: the check fails closed. Privileged accounts
are meant to be handled by a human in the Entra portal. For `set_manager` the
user whose manager changes is checked; the manager is only referenced, so an
administrator can still be someone's manager. `create_user` makes a new account
and is not checked. The change itself addresses the user (and group) by the
object id the check found, also when the tool was given a login name. PIM-*eligible* (not
active) role holders are not detected by these lookups; list such accounts in
`MS_PROTECTED_USERS`.

### Identifier validation

Identifiers that end up in a Graph URL path (user, group, method ids) must not be
empty, `.` or `..`, and must not contain `/`, `\`, `?`, `#` or percent-encoded
`.`, `/` or `\`. Guest accounts whose UPN contains `#EXT#` must therefore be
addressed by object id.

## Streamable HTTP transport

```sh
npm run dev:http
```

The HTTP transport binds to `127.0.0.1` by default and serves `POST /mcp` and an
unauthenticated `GET /healthz` (`{"status":"ok"}`).

- `MCP_HTTP_TOKEN` requires `Authorization: Bearer <token>` on `/mcp` (compared in
  constant time). It must be at least 32 printable ASCII characters, e.g.
  `openssl rand -hex 32`.
- The server **refuses to start** when it binds to a non-loopback address
  (`MCP_HTTP_HOST`/`HOST`, e.g. `0.0.0.0` in a container) or has
  `MCP_ALLOW_ANY_ORIGIN=true` without `MCP_HTTP_TOKEN`. Set
  `MCP_HTTP_ALLOW_UNAUTHENTICATED=true` only if access is restricted by other means.
- Failed authentication is counted per client address: after
  `MCP_AUTH_FAILURE_LIMIT` failures (default `20`, `0` disables) within
  `MCP_AUTH_FAILURE_WINDOW_MS` (default `60000`) further failures get `429` with
  `Retry-After`. Requests with a valid token are never throttled.
- On a loopback bind the `Host` header must be a localhost name or the bind address
  (DNS-rebinding protection). `MCP_ALLOWED_HOSTS` (comma-separated host names, no
  port) replaces that list and also enables the check on other binds.
- `MCP_ALLOWED_ORIGINS` (comma-separated, exact match) lists the browser origins allowed to call `/mcp`. When it is set it replaces the default, which allows only localhost origins.
- `MCP_MAX_BODY_BYTES` defaults to `10485760` (10 MiB).
- `PORT`, `MCP_MAX_BODY_BYTES`, `MS_TIMEOUT_MS` and the boolean flags are validated
  at startup; an invalid value stops the server with a message naming the variable.

Microsoft Graph and token requests never follow HTTP redirects, so the bearer
token and client secret are only sent to the configured hosts.

## Security model

- The server acts with **one shared Microsoft Graph identity**: the app
  registration (or the delegated user / static token) configured in the
  environment. Every MCP client that can call it gets that identity's access.
- Per-user authorization belongs in an identity-aware gateway in front of the
  server; `MCP_HTTP_TOKEN` authenticates the caller as a whole, not individual users.
- Tool access is not data access: limiting the tool list (for example with
  `MS_ENABLE_WRITES`) does not limit what the Graph identity may read or change.
  Grant the app only the permissions it needs.
- The HTTP server does not terminate TLS. Put it behind a TLS-terminating proxy
  or keep it on a private network.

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

## Gateway export

The `./gateway` subpath exports a tool contract for embedding in another host:

```ts
import { createMicrosoft365Gateway, microsoft365GatewayTools } from 'mcp-server-microsoft365/gateway';

const gateway = createMicrosoft365Gateway({ tenantId, clientId, clientSecret });
const result = await gateway.callTool('list_subscribed_skus');
```

`microsoft365GatewayTools` lists the same tool surface as the MCP server, with
`riskLevel` and `enabledByDefault` so the host can gate writes. Read tools are
`enabledByDefault: true`; every write tool is `enabledByDefault: false`.

### Host mode (several tenants in one process)

```ts
import { createMicrosoft365Gateway, microsoft365ToolCatalog } from 'mcp-server-microsoft365/gateway';

// One instance per call, with an access token the host has just fetched for the tenant
// (client credentials with its own certificate, scope https://graph.microsoft.com/.default).
const gateway = createMicrosoft365Gateway({
  accessToken: await tokens.accessToken(tenantId),
  policy: { enableWrites: false },
});
const users = await gateway.callTool('list_users', { top: 50 });
```

- **`policy` turns on host mode.** The instance reads no `MS_*` variable, not
  even for the protection policy, which then refuses everything it guards
  unless `protection` says otherwise. Writes are refused unless
  `policy.enableWrites` is true; `policy.disabledTools` (gateway tool names)
  are left out of `tools` and refused.
- **`accessToken` is required.** The host is the token provider: it fetches
  and renews the token, and creates an instance per call. The instance sends
  it to `https://graph.microsoft.com/v1.0` only; any other `baseUrl` is
  refused when the instance is created.
- **Input is checked before any request** against the tool's schema (known
  fields, types, minimum and maximum, required fields). The error is a fixed
  text that repeats nothing of the input.
- **Errors carry only the Graph HTTP status**, never Graph's text, and a
  result that holds the token is withheld. An error result from Graph (an
  HTTP error or a redirect, which is not followed) also has
  `failure: { httpStatus, requestId? }`: the status, and Graph's request id
  (`request-id`, then the other `REQUEST_ID_HEADERS` in `src/errors.ts`) only
  when it is a hex id of 8 to 64 characters (one run of hex digits, or groups
  of four or more joined by single hyphens, as in a UUID), does not hold the
  shape of a personal number and shares no piece of the token, so a host can
  count failures without reading their text. A refusal because a protection
  lookup failed at Graph carries that failure's metadata too.
- **Not offered with an app-only token:** `get_user_license_details`
  (Microsoft Graph does not support application permissions for
  `GET /users/{id}/licenseDetails`).
- **`microsoft365ToolCatalog`** is a deeply frozen list of every tool with its
  `upstream` Graph requests (method and path template, the protection
  guard's lookups included), `broad` (false for all), `access`
  (`application` or `delegated`) and, for a delegated tool, the delegated
  `permissions` its requests need (the main one first; `move_message` also
  needs `User.Read` to read the person's own addresses). A test holds it against the requests each tool
  actually makes.

### The person's own mail, calendar and files (delegated, host mode)

With `policy.access: 'delegated'` the host gives one person's own access
token (authorization code, then refresh, both done by the host), and the
instance offers only the personal tools. Every one of them works on `/me`,
a drive or SharePoint site the person reaches, or Microsoft Search; none
takes a user or a mailbox, so Microsoft Graph decides whose data it is.

```ts
const gateway = createMicrosoft365Gateway({
  accessToken: await tokens.personAccessToken(personId),
  policy: { access: 'delegated', enableWrites: true },
});
const mail = await gateway.callTool('search_mail', { query: 'tilbud', top: 10 });
```

| Area | Read | Change |
| --- | --- | --- |
| Profile | `get_my_profile` | |
| Mail | `search_mail`, `get_message`, `get_conversation`, `list_mail_folders`, `list_attachments`, `get_attachment_text`, `get_automatic_replies` | drafts: `create_draft`, `update_draft`, `create_reply_draft`, `create_forward_draft`, `delete_draft`; organising: `move_message`, `mark_message`, in batch `move_messages`, `mark_messages`; sending: `send_draft`, `send_mail`, `reply`, `forward`; `set_automatic_replies` |
| Calendar | `list_calendars`, `list_events`, `get_event`, `get_schedule`, `find_meeting_times` | `create_event` (in batch `create_events`), `update_event`, `respond_to_event`, `cancel_event`, `delete_event` |
| Files | `search_files`, `list_folder`, `get_file`, `read_file_text`, `search_sites`, `list_site_drives` | `upload_file`, `upload_file_version`, `create_folder`, `move_file` |
| Spreadsheets | `read_spreadsheet`, `collect_spreadsheet_attachments`, `collect_spreadsheets_in_folder` | |

Refused before anything is sent, with a fixed text (`REFUSAL_TEXT`):
changing or deleting a message that is not a draft, deleting an event that
has attendees or that the person does not organise (cancel or decline it
instead), moving a message the person has sent (not a draft, sent by the
person) to Deleted Items wherever it lies, moving anything into the
recoverable items folders. Moving to Deleted Items needs the person's profile
with an address, the message's `isDraft` and a sender address: when any of
them is missing, or a lookup the checks need fails, nothing is moved. Uploads never replace an existing file of the
same name (`upload_file_version` makes a new version instead, and the earlier
ones stay in the version history). `read_file_text` and
`get_attachment_text` read text files of at most 1 MB; a file's content is
fetched at the short-lived download address Graph redirects to, which must
be on `*.sharepoint.com`, without the access token.

Spreadsheets (.xlsx, .xlsm, .csv, .tsv) are read in memory and never kept:
`read_spreadsheet` gives the sheets and a page of rows of one sheet or area,
with column names from the header row; `collect_spreadsheet_attachments`
gathers the rows of every spreadsheet attached to the mail of a period, and
`collect_spreadsheets_in_folder` those in one folder, in one table with
where each row came from and a list of the files not read and why. Formulas
give the value Excel saved and are never evaluated. Files over 10 MB are
refused before they are fetched; every part of a workbook is unpacked with a
hard output cap (64 MB a part, 128 MB a workbook) whatever the zip claims;
a collecting call reads at most 100 files and returns at most 20,000 rows.
Old .xls, .xlsb and password-protected workbooks are refused with their own
reason. `search_mail` can keep to messages with attachments
(`hasAttachments`) or with an attachment of one kind (`attachmentType`).

Not tools, on purpose: inbox rules and forwarding settings, mailbox settings
other than the automatic reply, permanent deletion of mail, deletion of sent
mail, deletion of files and versions, sharing links and permissions, and
members of sites, teams and groups.

Delegated permissions for an app registration (`MICROSOFT365_DELEGATED_PERMISSIONS`,
besides `openid`, `profile`, `email` and `offline_access`):

| Permission | Tools |
| --- | --- |
| `User.Read` | `get_my_profile` |
| `Mail.ReadWrite` | the mail reads (`Mail.Read`, also `read_spreadsheet` on an attachment and `collect_spreadsheet_attachments`), drafts, `move_message`, `mark_message` |
| `Mail.Send` | `send_draft`, `send_mail`, `reply`, `forward` |
| `MailboxSettings.ReadWrite` | `get_automatic_replies`, `set_automatic_replies` |
| `Calendars.ReadWrite` | the calendar reads (`Calendars.Read`) and changes |
| `Calendars.Read.Shared` | `find_meeting_times` |
| `Files.ReadWrite.All` | the file reads (`Files.Read.All`) and changes, in OneDrive and SharePoint |
| `Sites.Read.All` | `search_sites`, `list_site_drives` |

Microsoft marks `Files.ReadWrite.All` and `Sites.Read.All` as not needing an
administrator's consent, but the organisation's own consent policy can still
require one (many organisations let users consent only to verified
publishers, or to nothing); an administrator can consent for everyone once.
Sign the person in at the customer's own tenant
(`https://login.microsoftonline.com/{tenant-id}/oauth2/v2.0/authorize`), not
at `common`.

## Live smoke test

The normal test suite uses mocked `fetch`. With real credentials in the
environment you can run a read-only live smoke test that counts subscribed SKUs:

```sh
npm run smoke:live
```

## Security and audit

- Credentials are read from environment variables only.
- `MS_GRAPH_BASE_URL` must be `https://`; loopback `http://` is allowed for local
  mocks.
- Formatted errors redact Authorization headers, client secrets, access tokens,
  and token-like material.
- Write tools are disabled by default and surfaced with write/destructive
  annotations.
- The Streamable HTTP transport binds to `127.0.0.1` by default.

Security reports: security@borgels.com.

## License

The code is source-available under the [Functional Source License, Version 1.1, ALv2 Future License](LICENSE) (FSL-1.1-ALv2).

In plain words:

- **Allowed:** reading the code, running it, changing it, using it inside your own organisation (also commercially), using it for non-commercial education and research, and contributing changes back.
- **Not allowed:** making it, or something built from it, available to others as a commercial product or service that competes with it, for example a hosted service with the same functionality.
- **Becomes Apache-2.0:** each version is also licensed under the Apache License 2.0 from two years after it is released.
- **Earlier versions:** versions released before 0.5.0 were licensed under Apache-2.0 and remain so.

The terms in [LICENSE](LICENSE) are what apply; this summary does not replace them. See also [NOTICE](NOTICE).
