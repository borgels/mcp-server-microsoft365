# Configuration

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

## Claude or Cursor during development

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
