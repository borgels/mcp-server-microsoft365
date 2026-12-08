# Security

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
