# mcp-server-microsoft365

A [Model Context Protocol](https://modelcontextprotocol.io) server for Microsoft 365 and Entra ID through Microsoft Graph. It lets Claude, or any other MCP-capable assistant, help the person who runs IT in a company: create a user, assign a license, put people in the right groups, see who has which license and which devices are enrolled in Intune. Embedded in a host, it also works on one person's own mail, calendar and files.

This is an independent, unofficial project. It is not developed, endorsed or supported by Microsoft.

> **Disclaimer:** "Microsoft
> 365", "Microsoft Graph", and "Entra ID" are referenced only to describe what
> this server talks to. You need your own Entra ID app registration, and use of
> Microsoft Graph is subject to Microsoft's own terms.

- **Reads by default.** Changes are registered only when you turn them on; password reset and Temporary Access Pass need a second switch.
- **Administrators are off limits.** Before every change to an existing user, the server checks that the user holds no directory role and is not in a role-assignable or protected group, and refuses if the check cannot be made.
- **Built to be run for others.** Credentials are never tool arguments, errors are redacted, and a host can run one instance per tenant.

## What you can ask

The answers below are shortened. The company, people and numbers are made up.

**"Create Sara Lund as a new user in Sales, give her an E3 license and add her to the Sales and All staff groups."**
> Created sara.lund@contoso.example with a temporary password she must change at first sign-in, set usage location DK, assigned Microsoft 365 E3 (12 seats left) and added her to Sales and All staff.

Uses `create_user`, `assign_license` and `add_group_member`.

**"How many E3 and Business Premium licenses do we have free?"**
> E3: 12 of 150 free. Business Premium: none of 40 free, so a new hire needs one bought or freed first.

Uses `list_subscribed_skus`.

**"Jonas Berg left on Friday. Disable his account and remove his licenses."**
> Disabled jonas.berg@contoso.example and removed Microsoft 365 E3 and Visio Plan 2. He is still in 6 groups; say if he should be removed from them too.

Uses `update_user`, `get_user_license_details` and `remove_license`.

**"Add these eight new warehouse staff to the Warehouse group."**
> 8 added in one call; 1 was already a member.

Uses `add_group_members`.

**"Which laptops assigned to the finance team are not compliant?"**
> 2 of 9: one has not checked in for 34 days, and one is missing disk encryption.

Uses `list_group_members` and `list_user_devices`.

## What it covers

| Area | What the assistant can do |
|---|---|
| Users | Read; create, update, enable or disable, set manager and usage location, also many at once |
| Licenses | Seats per license; assign and remove, by friendly name (`E3`), part number or id |
| Groups | Read groups and members; add and remove members, also many at once |
| Sign-in help *(extra opt-in)* | Password reset, Temporary Access Pass, just-in-time activation of an eligible role (delegated) |
| Intune | Devices, configuration and compliance policies (read) |
| Mail, calendar, files *(embedded, delegated)* | The person's own mail, drafts, calendar, OneDrive and SharePoint files and spreadsheets; attachments and files out as links, and files on mail and in drives |

Never: giving administrator roles, or changing a user who has one. Every tool and the provisioning workflow are in [docs/tools.md](docs/tools.md).

## Quick start

Requires Node.js 22 or later and an app registration in Entra ID with the Graph permissions you need ([docs/configuration.md](docs/configuration.md#least-privilege-application-permissions)). Build from source:

```bash
git clone https://github.com/borgels/mcp-server-microsoft365.git
cd mcp-server-microsoft365
npm ci
npm run build
# the stdio server is then: node dist/transports/stdio.js
```

### Claude or Cursor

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

Add `MS_ENABLE_WRITES=true` to allow changes. Authentication modes, permissions, write gating and the HTTP transport are in [docs/configuration.md](docs/configuration.md).

## Security in short

- Every caller acts with one shared Graph identity: the app, or the user it acts for. Grant the app only the permissions it needs, and put per-user access control in a gateway in front of the server.
- Credentials are read from the environment only and are redacted from errors; tokens are sent only to the configured Graph and sign-in hosts, and redirects are never followed.
- Accounts with directory roles, role-assignable groups and the users and groups you list as protected are always refused.
- Users, groups, mail and files contain personal data, which reaches the language model your client uses.

The security model is in [docs/security.md](docs/security.md). Report vulnerabilities as described in [SECURITY.md](SECURITY.md).

## Documentation

- [docs/tools.md](docs/tools.md): every tool, batch changes, Intune, the provisioning workflow and rate limiting.
- [docs/configuration.md](docs/configuration.md): authentication modes, permissions, app registration, settings, write gating and the HTTP transport.
- [docs/security.md](docs/security.md): security model and audit.
- [docs/embedding.md](docs/embedding.md): running the tools inside your own application (`./gateway`), host mode and the person's own mail, calendar and files.
- [docs/development.md](docs/development.md): the live smoke test.
- [CHANGELOG.md](CHANGELOG.md) and [CONTRIBUTING.md](CONTRIBUTING.md).

## License

The code is source-available under the [Functional Source License, Version 1.1, ALv2 Future License](LICENSE) (FSL-1.1-ALv2).

In plain words:

- **Allowed:** reading the code, running it, changing it, using it inside your own organisation (also commercially), using it for non-commercial education and research, and contributing changes back.
- **Not allowed:** making it, or something built from it, available to others as a commercial product or service that competes with it, for example a hosted service with the same functionality.
- **Becomes Apache-2.0:** each version is also licensed under the Apache License 2.0 from two years after it is released.
- **Earlier versions:** versions released before 0.5.0 were licensed under Apache-2.0 and remain so.

The terms in [LICENSE](LICENSE) are what apply; this summary does not replace them. See also [NOTICE](NOTICE).
