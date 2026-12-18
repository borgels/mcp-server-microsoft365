# Embedding (`./gateway`)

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
| Mail | `search_mail`, `get_message`, `get_conversation`, `list_mail_folders`, `list_attachments`, `get_attachment`, `get_attachment_text`, `get_automatic_replies` | drafts: `create_draft`, `update_draft`, `add_draft_attachment`, `create_reply_draft`, `create_forward_draft`, `delete_draft`; organising: `move_message`, `mark_message`, in batch `move_messages`, `mark_messages`; sending: `send_draft`, `send_mail`, `reply`, `forward`; `set_automatic_replies` |
| Calendar | `list_calendars`, `list_events`, `get_event`, `get_schedule`, `find_meeting_times` | `create_event` (in batch `create_events`), `update_event`, `respond_to_event`, `cancel_event`, `delete_event` |
| Files | `search_files`, `list_folder`, `get_file`, `get_file_content`, `read_file_text`, `search_sites`, `list_site_drives` | `upload_file`, `upload_file_version`, `create_folder`, `move_file` |
| Spreadsheets | `read_spreadsheet`, `collect_spreadsheet_attachments`, `collect_spreadsheets_in_folder` | |

`list_events` and `find_meeting_times` answer in a fixed form, given in the
catalog as `outputSchema`: totals for the whole period, `complete`, times as
ISO 8601 with offset, and Graph's own status codes (see CHANGELOG 0.10.0).
An answer that does not fit the form goes on as text only, without
`structuredContent`.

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

### Files: links out, files in

`get_attachment` (a mail attachment) and `get_file_content` (a file in
OneDrive or SharePoint) never put a file's bytes in their answer. They need
the host's `fileLinks` hook, and are refused before any request without it
(`FILE_LINKS_UNAVAILABLE`):

```ts
const gateway = createMicrosoft365Gateway({
  accessToken,
  policy: { access: 'delegated' },
  // Called with { tool, ids, fileName, contentType, sizeBytes? }; answers { url, expiresAt }.
  fileLinks: async file => links.create(file),
});
// When the link is opened:
const opened = await gateway.openFile(file.tool, file.ids);
if (opened.ok) respond(opened.body, opened.fileName, opened.contentType, opened.sizeBytes);
```

The tool reads the file's metadata, asks the host for a short-lived link and
answers with `{ fileName, contentType, sizeBytes?, url, expiresAt }`. A JPEG
or PNG of at most `MAX_INLINE_IMAGE_BYTES` (100 KB) is also given in the
result's `shown`, for the host to show after `content`. `openFile` reads the
metadata again and streams the file from Microsoft Graph as it arrives
(an attachment's `$value`; a drive file at the address Graph redirects to on
`*.sharepoint.com`, without the token): nothing is read ahead or kept. It
opens only for a tool the instance offers, with the ids that tool gave its
link, and stops a stream that would pass on the instance's token. Graph's ids
are longer than a link's ids take (at most 8 values of 100 characters from
`A-Z a-z 0-9 . _ : -`), so each id is written in that alphabet (any other
character as `_` and two hex digits) and cut into pieces (`message0`,
`message1`, `attachment0`, ...); treat them as opaque and give them back as
they came. An attached message or event, a link to a cloud file and a folder
are refused (`not_a_file`). A type a browser would run (HTML, SVG, script,
XML) is given as `application/octet-stream`.

A file goes in as base64 in `contentBase64`, with its name in `fileName`
(`name` for `upload_file`) and its type in `contentType`: `upload_file`,
`upload_file_version`, `send_mail` and `create_draft` (one file each) and
`add_draft_attachment` (one more file on a draft). The catalog marks these
tools with `file: { field, nameField?, typeField?, maxBytes, types }`, so a
host can fill the fields itself, for example with a file it copies from
another system. The base64 is checked strictly (standard alphabet, padded, no
line breaks) and the size from its length before anything is decoded, at
most 20 MB. Any kind of file is taken; a PDF, an image or XML gets the type
read from its first bytes, another file the type given (or
`application/octet-stream`). A file over 4 MB goes to a drive in an upload
session; a file over 3 MB goes on a message in an upload session on the
draft (`send_mail` writes a draft, puts the file on it and sends it; should
the file not go on, the unsent draft is deleted again). The pieces go to the
session's address on `*.sharepoint.com`, `outlook.office.com` or
`outlook.office365.com`, without the token.

### Spreadsheets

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
| `Mail.ReadWrite` | the mail reads (`Mail.Read`, also `get_attachment`, `read_spreadsheet` on an attachment and `collect_spreadsheet_attachments`), drafts and `add_draft_attachment`, `move_message`, `mark_message`, `send_mail` with a file over 3 MB |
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
