# Changelog

## 0.11.0

- Files out as links, never as bytes in an answer (`src/attachments.ts`, shared
  with the other servers):
  - `get_attachment` (read, `Mail.Read`): a mail attachment (a PDF invoice, a
    receipt, any file) as a short-lived link from the host's new `fileLinks`
    hook; a JPEG or PNG of at most 100 KB is also given as an image in the
    result's `shown`.
  - `get_file_content` (read, `Files.Read.All`): the same for a file in
    OneDrive or SharePoint.
  - `openFile(tool, ids)` on the gateway streams the file when the link is
    opened: an attachment's `$value`, or a drive file at the address Graph
    redirects to, without the token. Nothing is kept. Without `fileLinks`
    both tools are refused (`FILE_LINKS_UNAVAILABLE`) before any request.
- Files in, checked the same way as in the other servers (`decodeFileInput`):
  strict base64, the size from its length before decoding, at most 20 MB, and
  the type of a PDF, an image or XML read from its first bytes. Any kind of
  file is still taken.
  - `send_mail` and `create_draft` take one file (`fileName`, `contentBase64`,
    `contentType`); up to 3 MB in the request, larger in an upload session on
    the draft. `send_mail` with a large file writes a draft, puts the file on
    it and sends it; it now also needs `Mail.ReadWrite` (already in
    `MICROSOFT365_DELEGATED_PERMISSIONS`).
  - `add_draft_attachment` (write, `Mail.ReadWrite`): one more file on a draft.
  - `upload_file` and `upload_file_version` take files up to 20 MB (was 4 MB):
    over 4 MB in an upload session. Base64 with line breaks or white space is
    now refused.
  - The catalog marks every tool that puts a file in with `file: { field,
    nameField?, typeField?, maxBytes, types }`; `contentBase64` has a
    `maxLength`, and a text longer than a field's `maxLength` is refused in
    host mode (`out_of_range`).
- New refusals: `not_a_file`, `not_linkable`.

## 0.10.0

- A fixed answer form (MCP `outputSchema`) for two calendar reads, carried in
  the gateway catalog (`outputSchema` on `GatewayToolDefinition` and
  `GatewayToolCatalogEntry`, JSON Schema with an object root), so a host can
  check the answer and show it as it is. Names and input are unchanged.
  - `list_events`: the period (`period.from`, `period.to`), the zone the answer
    is in (`timeZone`), and every event of the period, read page by page (100
    a request, at most 1,000 events; `complete` is false when there are more,
    or when a page or an event could not be read). `totals` count all of them:
    `events`, `meetings` (not cancelled, not whole-day, with attendees),
    `meetingMinutes` (inside the period), `allDay`, `cancelled` and
    `notResponded`. `events` lists the first `top` (default 50), earliest
    first, each with `start` and `end` as ISO 8601 with offset (a whole-day
    event as dates), `minutes`, `isMeeting`, location, join link, organizer,
    attendees and their answers, and Graph's own codes for `response`,
    `showAs`, `sensitivity` and `type`.
  - `find_meeting_times`: the suggestions with most attendees free first, then
    Graph's confidence, then the earliest, each with `start`, `end`,
    `availableCount` of `attendeeCount`, every attendee's availability,
    `organizerAvailability`, rooms and Graph's reason; `emptySuggestionsReason`
    as Graph's code, or null; `complete` is false when Graph gave as many
    suggestions as `maxCandidates` asked for.
  - A value Graph did not give is `null`; a status code Graph adds later reads
    as the field's `unknown` (or default) value. An answer that does not fit
    its form goes on as text only, behind `OUTPUT_NOT_IN_FORM_NOTE`, without
    `structuredContent` and marked `isError` for the protocol only.
- `list_events` reads `start` and `end` without an offset in the `timeZone`
  given, as the tool says (they were read as UTC). Times are answered in that
  zone when it is an IANA zone (e.g. `Europe/Copenhagen`); for another zone
  name the answer is in UTC.

## 0.9.0

- Spreadsheets from mail and files (#64), all three `read`, on the person's own
  access (`Mail.Read`, `Files.Read.All`; no new consent):
  - `read_spreadsheet`: an .xlsx/.xlsm workbook or a .csv/.tsv file from
    OneDrive or SharePoint (`itemId`, `driveId`) or a mail attachment
    (`messageId`, `attachmentId`). The answer lists the sheets and gives the
    rows of one sheet or area (`sheet`, `range` in A1 notation) as a table with
    column names from the header row (`headerRow`, 0 for none), a page at a
    time (`offset`, `limit`, at most 5,000 rows and 100,000 cells per call,
    `nextOffset` and `truncated` saying which limit was reached). Formulas give
    the value Excel saved with them and are never evaluated; dates come as ISO
    dates by their cell style (1900 and 1904 date systems). CSV: comma,
    semicolon, tab or pipe, found from the file or given, Danish numbers
    (`1.234,50`) found or given (`decimalSeparator`), UTF-8, UTF-16 and
    Windows-1252; a number with a leading zero or more than 15 digits stays text.
  - `collect_spreadsheet_attachments`: the rows of every spreadsheet attached
    to the mail of a period (`receivedAfter`, `receivedBefore`, `from`,
    `folder`), in one table with `sender`, `received`, `fileName` and `sheet`
    first and the files' columns joined by name, plus a list of every file and
    whether it was read, or why not. `collect_spreadsheets_in_folder`: the same
    for the files in one folder (not its subfolders), with `fileName`,
    `modified` and `sheet`. At most 100 files, 20,000 rows, 200,000 cells and
    100 MB downloaded per call, of the newest 250 messages with attachments;
    `truncated` says which limit was reached. A 401, 403 or 429 stops the call.
  - Read in memory and never kept: nothing is written to disk or cached. The
    .xlsx reader is our own, on Node's zlib, with no new dependency: every part
    is inflated with a hard output cap (`maxOutputLength`, 64 MB a part, 128 MB
    a workbook), whatever sizes the zip claims, and at most 5,000 zip entries;
    files over 10 MB are refused before they are fetched. A DOCTYPE is refused,
    so no XML entity is ever expanded. Old .xls, .xlsb and password-protected
    workbooks are refused with their own reason.
- `search_mail`: `hasAttachments`, and `attachmentType` (`spreadsheet`, `xlsx`,
  `csv`, `pdf`, `word`, `image`), which keeps the messages found that have an
  attachment of that kind, each with those attachments listed (name, type,
  size; never content).
- `get_attachment_text` and `read_file_text` refuse an Excel file, and a CSV
  file over 1 MB, with `use_read_spreadsheet`, which names the tool that reads
  it. New refusal codes in `REFUSAL_TEXT`: `use_read_spreadsheet`,
  `source_missing`, `not_spreadsheet`, `spreadsheet_format`,
  `spreadsheet_too_large`, `spreadsheet_unpacked_too_large`,
  `spreadsheet_invalid`, `sheet_not_found`.
- A file's content is downloaded as bytes (it was decoded as UTF-8 and encoded
  again, which changed nothing for text but would have broken a workbook).

## 0.8.0

- Changes in batch (#61): `create_users`, `update_users`, `assign_licenses`,
  `add_group_members`, `remove_group_members` (directory) and `move_messages`,
  `mark_messages`, `create_events` (the person's own mail and calendar). Each
  does what one single tool does, for 1 to 200 rows per call (`items`), with
  the same checks per row: the form of every row before anything is sent
  (one bad row and nothing is sent), then the single tool's own checks just
  before the row is written (the privileged-target guard, an existing login
  name, the licence and its free seats counted across the call, the checks of
  a move). The writes go through Microsoft Graph JSON batching (`POST /$batch`,
  20 per request, 4 against one mailbox), and the answer has one outcome per
  row: `ok`, `failed` with our own reason, or `unknown`. A batch in which every
  row certainly failed is an error. After a 401, 403 or 429 no more chunks are
  sent.
- Gateway: `batch: { itemsField, maxItems, itemLogFields }` on the batch tools
  in `microsoft365GatewayTools` and `microsoft365ToolCatalog` (with
  `MAX_BATCH_ITEMS` and the `GatewayBatch*` types), so a host can log every row
  before the call. Host mode checks each row against the row schema and the
  number of rows, and a withheld batch answer says its rows may have been
  carried out (`BATCH_RESULT_WITHHELD`).
- `src/batch.ts` and its tests from the server template.

## 0.7.2

- CI and publish workflows check out the code with `persist-credentials: false`,
  so the GitHub token is not left in the checkout. No change to the server itself.
- Tests: a membership that first appears on a later page of the group's member
  list keeps a 404 on removal an error, and the group changes write to the
  object id the group lookup returned, not to the reference they were given.

## 0.7.1

- `delete_draft` is `write`, not `destructive`: it deletes only a draft that
  was never sent, and it goes to Deleted Items. It now also refuses a draft
  that is already in Deleted Items or the recoverable items (that would delete
  it for good), and sends nothing when a folder lookup fails. A host that
  keeps destructive tools from every role can now let a role delete its own
  drafts. `delete_event` stays `destructive`: whether invitations were ever
  sent for an appointment cannot be told for certain.
- Test: a move to the recoverable items folder given by its own id is refused.

## 0.7.0

- The person's own mail, calendar and files through `./gateway`, with one
  person's delegated access: `policy.access: 'delegated'` in host mode offers
  only the personal tools (40 of them: profile, mail, automatic reply,
  calendar, OneDrive and SharePoint files), and `'application'` (the default)
  only the directory tools, as before. Every personal tool works on `/me`, a
  drive or site the person reaches, or Microsoft Search; none takes a user or
  a mailbox (#49).
- Each personal tool names its Graph requests and the delegated permissions
  they need in `microsoft365ToolCatalog` (`access`, `permissions`);
  `MICROSOFT365_DELEGATED_PERMISSIONS` is the list for an app registration.
- Refused before anything is sent, with fixed texts (`REFUSAL_TEXT`):
  changing or deleting a message that is not a draft, deleting an event with
  attendees or one the person does not organise, moving a message the person
  has sent (not a draft, sender the person) to Deleted Items wherever it lies,
  moving anything into the recoverable items folders. Moving to Deleted Items
  fails closed: without the person's addresses, the message's isDraft and a
  sender address, or after a failed lookup, nothing is moved. No tool
  for inbox rules, forwarding settings, other mailbox settings, permanent
  deletion, deletion of sent mail, files or versions, sharing or members.
- `GraphClient.upload`, `redirectLocation` and `downloadPreauthenticated`
  (a SharePoint download address only, fetched without the token).

## 0.6.1

- Every change to an existing user addresses the object the protection guard
  checked, by the object id the directory gave, also when the tool was given a
  login name: profile, usage location, manager, licences, group membership,
  password reset and Temporary Access Passes. A login name in a group's member
  reference or in a removal by member is not accepted by Graph.
- `remove_group_member` removes by object id, and reads a 404 as "already
  removed" only when the group's member list shows that the user is not a
  direct member; if the user is still in the list, or the list cannot be
  read, the error stands. Before, a login name gave 404 and the tool reported
  success while the user kept the membership.
- `add_group_member` references the user's object id, not the login name.
- `microsoft365ToolCatalog`: `remove_group_member` lists the member list read.
- Tests: the host-mode test of a failed protection lookup turns password
  reset and Temporary Access Passes on, so it is the lookup that stops every
  tool, and it checks that the lookup was tried; the test that an ordinary
  user goes through no longer swallows errors.
- `RegisterToolsOptions.protection` describes the guard as it is from 0.6.0:
  before every tool that changes an existing user.

## 0.6.0

- The privileged-target guard runs before every change to an existing user,
  not only before password reset, Temporary Access Passes and group
  membership: `update_user`, `set_usage_location`, `set_manager` (the user
  whose manager changes), `assign_license`, `remove_license` and
  `delete_temporary_access_pass` now refuse a user who holds a directory role,
  has a role assignment, is in a role-assignable group or is listed in
  `MS_PROTECTED_USERS`, and refuse when that cannot be verified (the check
  fails closed). Nothing is sent to Graph in either case. These tools now need
  `RoleManagement.Read.Directory` as well. In host mode the refusal is the
  fixed `Refused: the target is protected.`
- `microsoft365ToolCatalog` lists the guard's lookups for those tools.
- Tests run every tool that changes an existing user against an administrator,
  a scoped role assignment, a refused lookup and a lookup that does not get
  through.

## 0.5.1

- Licensor and copyright holder corrected to Borgels Services ApS in `LICENSE`,
  `NOTICE` and `CONTRIBUTING.md`. The license is unchanged (FSL-1.1-ALv2).

## 0.5.0

- License changed from Apache-2.0 to the Functional Source License, Version 1.1,
  ALv2 Future License (FSL-1.1-ALv2). You may read, run, modify and use the code
  internally and contribute changes; offering it as a competing commercial
  product or service is not allowed. Each version becomes Apache-2.0 two years
  after its release. Versions released before 0.5.0 remain under Apache-2.0
  (see `NOTICE`).

## 0.4.0

- Host-mode gateway error results carry failure metadata: when Microsoft
  Graph answered with an HTTP error or a redirect (never followed), the
  result has `failure: { httpStatus, requestId? }`, so a host can count
  failures by status without reading their text. `requestId` is Graph's own
  id from a response header (`REQUEST_ID_HEADERS`: `request-id`,
  `client-request-id`, `x-ms-request-id` first), kept only when it is a hex
  id of 8 to 64 characters (one run of hex digits, or groups of four or more
  joined by single hyphens, as in a UUID), does not hold the shape of a
  personal number and shares no piece of six characters with the token. The
  text is unchanged. `GraphHttpError.requestId` now holds only an id in that
  form (the message keeps the header's value as before), errors from the
  token endpoint keep its request id too, and `failureMetadata` is exported
  from `./gateway` for an environment-mode instance, whose errors are thrown.
- A refusal because a protection lookup failed at Graph (`Refused: the
  target is protected.`) carries that failure's metadata, and an HTTP error
  whose body cannot be read is still raised with its status and request id
  (the body is left out) instead of being lost to the failed read.
- `microsoft365ToolCatalog`: `create_user` lists no PATCH, and password
  reset and temporary access passes list no group lookup (they do neither).
  The catalog test runs every tool to success against realistic Graph
  answers, so a failure can no longer hide a request.
- `package-lock.json`: the root package's version is 0.3.0.
- Development: tsup 9, vitest 5 and @types/node 26 (build and tests only;
  the published package is unchanged).
- `engines.node` is `>=22.18`: building from source (`prepare`) needs
  it for tsup 9, and Node 20 is no longer supported.

## 0.3.0

### Changes

- `./gateway`: host mode. `createMicrosoft365Gateway({ accessToken, policy })`
  with `policy: { enableWrites?, disabledTools? }` reads nothing from the
  environment: Graph at its own address, the host's access token (the host
  fetches it for the tenant, for example with a certificate), and the
  protection policy only from `protection`, otherwise everything refused.
  Write tools are refused unless `enableWrites` is true; disabled tools are
  left out of `tools`. Input is checked against the tool's schema (known
  fields, required fields, types) before any request. Errors are fixed texts
  with only the Graph HTTP status, and a result that holds the token is
  withheld. Without `policy` the gateway behaves as before.
- `./gateway`: `microsoft365ToolCatalog`, a deeply frozen catalog of every
  gateway tool with the Graph requests it may make (`upstream`) and the
  `broad` mark (false for all), held by a test against the requests each tool
  makes.
- Host mode sends the token to `https://graph.microsoft.com/v1.0` only;
  another `baseUrl` is refused. Validation errors are fixed texts (no field
  names or values) and enforce the schema's minimum and maximum.
  `get_user_license_details` is not offered in host mode: Graph does not
  support application permissions for it.

## 0.2.0

### Upgrade notes

- The HTTP server refuses to start on a non-loopback bind (`MCP_HTTP_HOST`/`HOST`,
  e.g. `0.0.0.0`) or with `MCP_ALLOW_ANY_ORIGIN=true` unless `MCP_HTTP_TOKEN` is set.
  `MCP_HTTP_ALLOW_UNAUTHENTICATED=true` restores the old behaviour explicitly.
- `MCP_HTTP_TOKEN` must be at least 32 printable ASCII characters.
- These settings are validated at startup and an invalid value stops the server
  instead of being read as `NaN` or ignored: integers `PORT` (1-65535),
  `MCP_MAX_BODY_BYTES` (>= 1), `MS_TIMEOUT_MS` (1-600000),
  `MCP_AUTH_FAILURE_LIMIT` (>= 0), `MCP_AUTH_FAILURE_WINDOW_MS` (>= 1); booleans
  `MCP_ALLOW_ANY_ORIGIN` and `MCP_HTTP_ALLOW_UNAUTHENTICATED` (`true/false`, `1/0`,
  `yes/no`, `on/off`); host names in `MCP_ALLOWED_HOSTS`. `MS_ENABLE_*` flags are
  unchanged and still need exactly `true`.
- The `Bearer` scheme in `Authorization` is now matched case-insensitively.

### Changes

- HTTP transport: failed-authentication limiting per client address (`429` with
  `Retry-After`; new `MCP_AUTH_FAILURE_LIMIT`, `MCP_AUTH_FAILURE_WINDOW_MS`), `Host`
  header check on loopback binds (new `MCP_ALLOWED_HOSTS`), `401` with
  `WWW-Authenticate`, `400` for invalid JSON, `413` before reading an oversized body,
  `GET /healthz`, graceful shutdown on `SIGTERM`/`SIGINT`.
- Microsoft Graph and token requests no longer follow redirects, so the bearer token
  and client secret cannot be forwarded to another host.
- Upstream error bodies are read up to 64 KB; error text is redacted before it is
  truncated.
- The default PIM activation justification names this server.
- Docker image is published only after CI passes, with SBOM and provenance; GitHub
  Actions are pinned to commit SHAs; dependency updates.

### Earlier unreleased changes

- Password reset and Temporary Access Pass require their own opt-in flags
  (`MS_ENABLE_PASSWORD_RESET`, `MS_ENABLE_TAP`) in addition to `MS_ENABLE_WRITES`.
- Password reset, TAP and group-membership operations refuse privileged targets
  (directory role holders, members of role-assignable groups, role-assignable
  groups, `MS_PROTECTED_USERS` / `MS_PROTECTED_GROUPS`) and fail closed when the
  check cannot be performed.
- Identifiers used in Graph URL paths are validated (no empty values, dot
  segments, separators or percent-encoded separators).
- Absolute `@odata.nextLink` URLs are only followed on the configured Graph origin.
- `MCP_HTTP_TOKEN` is compared in constant time.
- Replaced two backtracking regular expressions with linear-time code.
- Updated vulnerable production dependencies.

## 0.1.0

- Initial Microsoft 365 / Microsoft Graph (Entra ID) MCP server.
- Added stdio and Streamable HTTP transports.
- Added app-only (client-credentials) Graph client with in-memory token
  caching, safe base URL checks, and redacted errors.
- Added read tools for users, groups, group members, subscribed SKUs, and
  license details.
- Added write tools for user creation, license assignment/removal, group
  membership, and usage location, disabled by default.
- Added friendly license-name resolution against subscribed SKUs with
  availability checks.
- Added the `./gateway` export for embedding the tools in another host.
