# Office

## 1. Scope {#scope}

This spec defines the pi-dent-office extension: the `Office` tool, which reads and writes the
signed-in user's Microsoft 365 data (Outlook mail, the Outlook calendar, Microsoft Teams and
SharePoint) through Microsoft Graph [Graph]; the `/office` command; sign-in through the OAuth 2.0
device authorization grant [RFC 8628]; the token store; the configuration; and the package rules.

Host API relied on: an extension registers a tool with a `name`, `label`, `description`, a
parameter schema and an `execute` function, and a command with a name, a description and a
handler that receives the text after the command name. `execute` receives the parameters, an
abort signal, an update callback that shows a partial result in the UI, and a context that says
whether the session has a UI (`hasUI`), gives the session's working directory (`cwd`), and gives `notify`, which shows a message at a level
(`info`, `warning`, `error`) in the UI, and `confirm(title, message)`, which asks the user yes or
no and resolves to a boolean. `execute` returns `content` (text for the model) and
`details` (structured data). An error thrown by `execute` reaches the model as a tool error
carrying the error's message. The host fires `session_start` when a session starts.

A service is one of `outlook`, `calendar`, `teams` and `sharepoint` (which also covers OneDrive).
An account kind is `work` (a work or school account) or `personal` (a personal Microsoft account,
such as Outlook.com); each has its own client ID, tenant and scopes
([configuration](#configuration)). An account is the stored sign-in of one user for one client ID
and tenant ([token store](#token-store)).

## 2. Tool {#tool}

### 2.1 Registration {#registration}

The extension MUST register exactly one tool, with `name` `Office` and `label` `Office`.

| Parameter      | Type             | Meaning                                                                                |
| -------------- | ---------------- | -------------------------------------------------------------------------------------- |
| `service`      | string           | A service                                                                              |
| `account`      | string           | An account kind; default per [account choice](#account-choice)                         |
| `action`       | string           | An action of [actions](#actions)                                                       |
| `id`           | string           | The id of a message, event or drive item                                               |
| `attachmentId` | string           | The id of a mail attachment                                                            |
| `query`        | string           | Search text                                                                            |
| `folder`       | string           | A mail folder: a well-known name such as `inbox`, `sentitems`, or a folder id          |
| `count`        | integer          | The most items to list, 1 to 50 inclusive; default 10                                  |
| `to`           | array of strings | Recipient email addresses                                                              |
| `cc`           | array of strings | Copy recipient email addresses                                                         |
| `subject`      | string           | A mail or event subject                                                                |
| `body`         | string           | Plain text: a mail body, reply, chat or channel message, event body or comment         |
| `replyAll`     | boolean          | Reply to all recipients, sent or as a draft; default `false`                           |
| `start`        | string           | An ISO 8601 date-time                                                                  |
| `end`          | string           | An ISO 8601 date-time                                                                  |
| `timeZone`     | string           | The time zone of `start` and `end` for event writes; default `UTC`                     |
| `attendees`    | array of strings | Attendee email addresses                                                               |
| `location`     | string           | An event location                                                                      |
| `online`       | boolean          | Create the event as a Teams meeting; default `false`                                   |
| `response`     | string           | `accept`, `decline` or `tentative`                                                     |
| `teamId`       | string           | A team id                                                                              |
| `channelId`    | string           | A channel id                                                                           |
| `chatId`       | string           | A chat id                                                                              |
| `siteId`       | string           | A SharePoint site id                                                                   |
| `driveId`      | string           | A drive (document library) id                                                          |
| `path`         | string           | A path inside a drive, relative to its root, `/`-separated                             |
| `content`      | string           | The text of a file to upload                                                           |
| `saveTo`       | string           | Where a download is saved, relative to the working directory ([downloads](#downloads)) |

`service` and `action` are required; every other parameter is optional. The schema MUST declare
`service`, `action`, `account` and `response` as string enumerations of the values above and
[actions](#actions), and `count` as an integer with `minimum: 1` and `maximum: 50`.

### 2.2 Validation {#validation}

Before sign-in and before any request, the tool MUST check, in this order, and the first failing
check is the tool error:

1. `service` is a service, else `Office: service must be one of outlook, calendar, teams, sharepoint`.
2. `action` is an action of `service`, else `Office: <service> has no action <action>; use one of <actions>`,
   where `<actions>` lists the service's actions in the order of [actions](#actions), joined by `, `.
3. `account`, when present, is an account kind, else `Office: account must be one of work, personal`.
4. Each parameter the action requires is present, else `Office: <service>.<action> requires <parameter>`,
   naming the first missing one in the order of the action's row. A string is present when it is
   not empty after trimming (`content`: when it is not empty), an array when one of its elements is
   such a string, a boolean or number when it is given.
5. No used parameter naming a path segment (`id`, `attachmentId`, `folder`, `teamId`, `channelId`, `chatId`,
   `siteId`, `driveId`) is `.` or `..`, else `Office: <parameter> must not be . or ..`; no `/`-separated
   segment of `path` is `.` or `..`, else `Office: path must not contain . or .. segments`; for
   `upload_file`, `path` has a non-empty segment, else `Office: path must name a file`; `saveTo`
   does not start with `/`, `\` or a drive letter and colon (such as `C:`), and no segment of it,
   split at `/` and `\`, is `.` or `..`, else
   `Office: saveTo must be a relative path without . or .. segments`; `saveTo` contains no `:` and
   no Unicode Cc character, else `Office: saveTo must not contain : or control characters`.
6. `count`, when the action uses it, is an integer from 1 to 50, else
   `Office: count must be an integer from 1 to 50`.
7. `start` and `end`, when the action uses them, are date-times [ISO 8601] of the form
   `YYYY-MM-DDThh:mm[:ss[.fff]][Z|±hh:mm]` naming an existing date and time, with an offset of at most `23:59` hours and minutes, else
   `Office: <parameter> must be an ISO 8601 date-time`; when both are present and both carry an
   offset or `Z`, `end` is after `start`, else `Office: end must be after start`.
8. `response`, when the action uses it, is `accept`, `decline` or `tentative`, else
   `Office: response must be one of accept, decline, tentative`.
9. `update_event` uses at least one of `subject`, `start`, `end`, `attendees`, `body` and
   `location`, else `Office: calendar.update_event requires at least one of subject, start, end, attendees, body, location`.

String parameters other than `content` are trimmed before use. A parameter is used by an action
when its row in [actions](#actions) lists it under Requires or Uses; `service`, `action` and
`account` are used by every action. Given parameters an action does not use are not sent; the
result names them ([tool result](#result)).

### 2.3 Account choice {#account-choice}

The account kind of a call is `account`; without it, `office.defaultAccount`
([configuration](#configuration)); without that, `personal` when only the personal kind has a
stored account, else `work`. With the `personal` kind, every `teams` action and `sharepoint.search`
and `sharepoint.list_sites` are the tool error
`Office: <service>.<action> is not available for personal accounts`, checked after
[validation](#validation) and before sign-in.

### 2.4 Write confirmation {#write-confirmation}

A write is `send_message`, `reply_message`, `create_draft`, `create_reply_draft`, `send_draft`,
`create_event`, `update_event`, `delete_event`, `respond_event`, `send_channel_message`, `send_chat_message` or `upload_file`. When
`office.confirmWrites` ([configuration](#configuration)) is `true`, after
[account choice](#account-choice) and before sign-in:

- With a UI, the tool MUST ask through the host's confirm dialog, titled `Office: confirm write`,
  with a message of the line `<service>.<action> (<kind> account)` followed by one line
  `<parameter>: <value>` per used, given parameter in the order of the
  [registration](#registration) table. A value is shown as one line: arrays joined by `, `,
  invisible characters (as in [tool result](#result), so a carriage return too) removed, each line
  feed shown as `⏎`, then cut
  at 200 UTF-16 code units with `…` (one unit less when the cut would split a surrogate pair). The
  dialog MUST be closed when the call's signal is aborted, and an aborted signal during or after
  the dialog is `Office: cancelled`, also when the dialog answered no. A refusal is the tool error
  `Office: <service>.<action> was not confirmed by the user`.
- Without a UI, the tool error is `Office: <service>.<action> needs confirmation, but there is no UI`.

With `office.confirmWrites` `false`, writes run without asking.

### 2.5 Test seam {#test-seam}

The library MUST provide a factory that builds the tool and the command from these options:

| Option    | Type                                     | Default                   |
| --------- | ---------------------------------------- | ------------------------- |
| `fetch`   | a function with the signature of `fetch` | the global `fetch`        |
| `now`     | `() => number`, ms since the Unix epoch  | `Date.now`                |
| `sleep`   | `(ms, signal) => Promise<void>`          | a timer                   |
| `homeDir` | an absolute path                         | the user's home directory |
| `env`     | a map of environment variable names      | the process environment   |

Every request MUST go through `fetch`. The pi-dent directory is resolved as pi-dent-agent
`specs/config-file.md#pi-dent-dir` specifies, reading `PI_DENT_DIR` from `env` and taking `~` to be
`homeDir`, each time a path is resolved from it: a value with a non-whitespace character is used
untrimmed, a relative one made absolute against the process working directory, never the `cwd`
the configuration is read for. `index.ts` MUST
call the factory with no option.

## 3. Actions {#actions}

Each row gives the action, the parameters it requires, the parameters it also uses, and the Graph
request it sends, relative to `https://graph.microsoft.com/v1.0`. `{x}` is the parameter `x`,
percent-encoded as a URL path segment; a `path` is encoded segment by segment. List actions send
`$top` set to `count`.

### 3.1 Outlook {#outlook}

| Action                | Requires                | Uses                       | Request                                                                    |
| --------------------- | ----------------------- | -------------------------- | -------------------------------------------------------------------------- |
| `list_messages`       |                         | `folder`, `query`, `count` | `GET /me/mailFolders/{folder}/messages`; `folder` defaults to `inbox`      |
| `get_message`         | `id`                    |                            | `GET /me/messages/{id}`                                                    |
| `send_message`        | `to`, `subject`, `body` | `cc`                       | `POST /me/sendMail`                                                        |
| `reply_message`       | `id`, `body`            | `replyAll`                 | `POST /me/messages/{id}/reply`, or `/replyAll` when `replyAll`             |
| `create_draft`        | `subject`, `body`       | `to`, `cc`                 | `POST /me/messages`                                                        |
| `create_reply_draft`  | `id`, `body`            | `replyAll`                 | `POST /me/messages/{id}/createReply`, or `/createReplyAll` when `replyAll` |
| `send_draft`          | `id`                    |                            | `POST /me/messages/{id}/send`, without a request body                      |
| `list_attachments`    | `id`                    | `count`                    | `GET /me/messages/{id}/attachments`                                        |
| `download_attachment` | `id`, `attachmentId`    | `saveTo`                   | `GET /me/messages/{id}/attachments/{attachmentId}`, then its `/$value`     |

`list_messages` without `query` MUST order by `receivedDateTime desc`; with `query` it MUST send
`$search` set to `query` in double quotes, with each `"` in it removed, and no `$orderby`. Message
requests MUST send `Prefer: outlook.body-content-type="text"`. `send_message` and `create_draft` MUST send
the body as `contentType` `Text`, and `send_message` MUST save the message to Sent Items.
`reply_message` and `create_reply_draft` MUST send `body` as the `comment`. `create_draft` and
`create_reply_draft` leave an unsent message in the Drafts folder; its `id` and link are in the
[tool result](#result), and `send_draft` takes that `id`.

`list_attachments` and the first request of `download_attachment` MUST send `$select` set to
`id,name,contentType,size,isInline`, so no attachment content is sent inline. An attachment's
`type` is `file`, `item` or `link` for the `@odata.type` `#microsoft.graph.fileAttachment`,
`#microsoft.graph.itemAttachment` and `#microsoft.graph.referenceAttachment`. `download_attachment`
saves only a `file` attachment, as [downloads](#downloads) says; for any other it MUST send no
second request and fail with `Office: outlook.download_attachment saves only file attachments; this one is <type>`,
where `<type>` is the attachment's `type`, or `unknown`.

### 3.2 Calendar {#calendar}

| Action          | Requires                  | Uses                                                                   | Request                                                           |
| --------------- | ------------------------- | ---------------------------------------------------------------------- | ----------------------------------------------------------------- |
| `list_events`   |                           | `start`, `end`, `count`                                                | `GET /me/calendarView`                                            |
| `get_event`     | `id`                      |                                                                        | `GET /me/events/{id}`                                             |
| `create_event`  | `subject`, `start`, `end` | `timeZone`, `attendees`, `body`, `location`, `online`                  | `POST /me/events`                                                 |
| `update_event`  | `id`                      | `subject`, `start`, `end`, `timeZone`, `attendees`, `body`, `location` | `PATCH /me/events/{id}`                                           |
| `delete_event`  | `id`                      |                                                                        | `DELETE /me/events/{id}`                                          |
| `respond_event` | `id`, `response`          | `body`                                                                 | `POST /me/events/{id}/accept`, `/decline` or `/tentativelyAccept` |

`list_events` MUST send `startDateTime` and `endDateTime` as UTC [ISO 8601] date-times; `start`
defaults to the current time and `end` to `start` plus 7 days. It MUST order by
`start/dateTime` and send `Prefer: outlook.timezone="UTC"`; so MUST `get_event`. `update_event` MUST send only the fields given; `attendees` replaces the
attendee list. Attendees are sent as `required`. `respond_event` MUST send `sendResponse: true` and
`body` as the comment. `online` sends `isOnlineMeeting: true` with provider `teamsForBusiness`.
In `create_event` and `update_event`, a `start` or `end` without an offset is sent as given with
`timeZone`; one with an offset or `Z` is sent converted to UTC with time zone `UTC`, and `timeZone`
is then not used for it. In `list_events`, a `start` or `end` without an offset counts as UTC.

### 3.3 Teams {#teams}

| Action                  | Requires                      | Uses    | Request                                              |
| ----------------------- | ----------------------------- | ------- | ---------------------------------------------------- |
| `list_teams`            |                               | `count` | `GET /me/joinedTeams`                                |
| `list_channels`         | `teamId`                      |         | `GET /teams/{teamId}/channels`                       |
| `list_channel_messages` | `teamId`, `channelId`         | `count` | `GET /teams/{teamId}/channels/{channelId}/messages`  |
| `send_channel_message`  | `teamId`, `channelId`, `body` |         | `POST /teams/{teamId}/channels/{channelId}/messages` |
| `list_chats`            |                               | `count` | `GET /me/chats`, expanding `members`                 |
| `list_chat_messages`    | `chatId`                      | `count` | `GET /chats/{chatId}/messages`                       |
| `send_chat_message`     | `chatId`, `body`              |         | `POST /chats/{chatId}/messages`                      |

Messages are sent with `contentType` `text`. `list_teams` and `list_channels` send no `$top`;
`list_teams` keeps the first `count` teams.

### 3.4 SharePoint {#sharepoint}

`{drive}` is `/drives/{driveId}` when `driveId` is given, else `/sites/{siteId}/drive` when `siteId`
is given, else `/me/drive` (the user's OneDrive).

| Action          | Requires          | Uses                                 | Request                                                          |
| --------------- | ----------------- | ------------------------------------ | ---------------------------------------------------------------- |
| `search`        | `query`           | `count`                              | `POST /search/query` for entity type `driveItem`                 |
| `list_sites`    |                   | `query`, `count`                     | `GET /sites?search={query}`; `query` defaults to `*`             |
| `list_files`    |                   | `driveId`, `siteId`, `path`, `count` | `GET {drive}/root/children`, or `{drive}/root:/{path}:/children` |
| `read_file`     | `id`              | `driveId`, `siteId`                  | `GET {drive}/items/{id}`, then its download URL                  |
| `upload_file`   | `path`, `content` | `driveId`, `siteId`                  | `PUT {drive}/root:/{path}:/content`                              |
| `download_file` | `id`              | `driveId`, `siteId`, `saveTo`        | `GET {drive}/items/{id}`, then its download URL                  |

`read_file` MUST fetch the item's `@microsoft.graph.downloadUrl` without the `Authorization`
header. It returns the content as text only when the item's size is at most 1048576 bytes and the
content decodes as UTF-8 [RFC 3629] without a NUL character; otherwise the result holds the item's
metadata and the line `Not shown: <reason>; open <webUrl>` (`Not shown: <reason>.` when the item
has no `webUrl`), where `<reason>` is
`larger than 1048576 bytes` or `not a text file`; the download MUST be abandoned once more than
1048576 bytes arrived. `upload_file` MUST send `content` untrimmed as UTF-8 and
MUST refuse, before sign-in, with the tool error `Office: content exceeds 4194304 bytes`, content
longer than 4194304 bytes in UTF-8. The text of `read_file` keeps its white space: only line endings
are normalised to line feeds and invisible characters removed, then it is cut as a body is
([tool result](#result)).

`download_file` saves the item as [downloads](#downloads) says, fetching its
`@microsoft.graph.downloadUrl` without the `Authorization` header. A folder is the tool error
`Office: sharepoint.download_file saves only files; this item is a folder`, and an item without a
download URL `Office: sharepoint.download_file failed: the item has no download URL`; neither sends a
second request.

### 3.5 Downloads {#downloads}

A download is `outlook.download_attachment` or `sharepoint.download_file`. It saves the bytes of an
attachment or drive item, unchanged, to a new file under the call's working directory (`cwd`),
and MUST NOT write anywhere else.

The file name of a download is the item's `name` with invisible characters (as in
[tool result](#result)), tabs and line feeds removed, each of `/ \ : * ? " < > |` replaced by `_`, white space and `.`
removed from both ends, and cut at 200 UTF-16 code units (one unit less when the cut would split a
surrogate pair); when that leaves it empty, it is `download`. A file name whose part before its
first `.` is a Windows device name (`CON`, `PRN`, `AUX`, `NUL`, `COM0`–`COM9`, `LPT0`–`LPT9`,
ignoring case) gets a leading `_`. The target is:

- without `saveTo`, the file name in the working directory;
- with a `saveTo` ending in `/` or `\`, or naming an existing directory, the file name in that
  directory;
- otherwise `saveTo` itself.

`saveTo` is resolved against the working directory, `\` read as `/`. Missing directories of the target are created. After that, the target's directory, with
symbolic links resolved, MUST lie inside the working directory with symbolic links resolved, else
the tool error is `Office: saveTo must stay inside the working directory`. A download MUST NOT
replace an existing file or follow a symbolic link at the target: when one exists, the tool error is
`Office: <target> already exists; choose another saveTo`, where `<target>` is the target relative
to the working directory, `/`-separated. These checks run after the item's metadata is fetched and
before its content is.

A download MUST stream the content to the file. Its limit is 268435456 bytes: an item whose
metadata `size` exceeds it MUST NOT be fetched, and a download MUST be abandoned once more than that
arrived; both are the tool error `Office: <service>.<action> failed: file exceeds 268435456 bytes`.
The content request is aborted when 30 s pass with no bytes arriving, as a timeout
([requests](#requests)). A failure to create a directory or to create or write the file is the tool
error `Office: cannot save <target>: <code>`, where `<code>` is the system error code, such as
`ENOSPC`, else its message; so is any other failure to inspect the target's path. The download
succeeds only once the file is closed and the call is not cancelled. When a download fails or is
cancelled after its file was created, the file MUST be removed, unless the target no longer is that
file.

The result is a single item ([tool result](#result)): the attachment's or drive item's fields, then
`saved`, the target relative to the working directory, `/`-separated, and `bytes`, the number of
bytes saved. A download is not a write ([write confirmation](#write-confirmation)).

## 4. Requests and failures {#requests}

Every Graph request MUST carry `Authorization: Bearer <access token>` and
`User-Agent: pi-dent-office/<version>`, where `<version>` is the package's version. A request MUST
be aborted after 30 s, and a response body read past 4194304 bytes MUST be abandoned; the content
request of a download follows [downloads](#downloads) instead. A status
outside 200–299 is the tool error `Office: <service>.<action> failed: HTTP <status>`, followed by
`: <code>: <message>` when the body's `error.code` and `error.message` are strings, with the
message cut to 300 UTF-16 code units and `…` appended when cut. On 401 or 403 the error MUST also
end with ` (check the account's permissions and the scopes of office.<kind>)`, where `<kind>` is
the call's account kind; on 429 or 503 with a
`Retry-After` header of whole seconds, with ` (retry after <n> s)`. A timeout is
`Office: <service>.<action> failed: timed out after 30 s`, a cut body
`Office: <service>.<action> failed: response exceeds 4194304 bytes`, any other network failure
`Office: <service>.<action> failed: network error: <message>`, a 2xx body that is not JSON
`Office: <service>.<action> failed: unparsable response: the body is not JSON`. An aborted signal is the tool error
`Office: cancelled`. The tool MUST NOT retry a request.

A tool result, error, notification, update or log line MUST NOT contain an access token or a
refresh token; the tool error of a call MUST show each occurrence of the call's access token, and of
a download URL, as `[redacted]`.

## 5. Sign-in {#sign-in}

### 5.1 Tokens {#tokens}

Before the first request of a call the tool gets an access token for the client ID and tenant of
the call's account kind ([account choice](#account-choice), [configuration](#configuration)):

1. A stored access token that expires more than 60 s after `now` is used.
2. Otherwise, a stored refresh token is redeemed at
   `https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token` with `grant_type`
   `refresh_token` and the scopes of the call's account kind; the new tokens are stored. When the token endpoint
   answers `invalid_grant`, the account is removed from the store and step 3 follows; any other
   failure is the tool error of [sign-in errors](#sign-in-errors).
3. Otherwise a [device sign-in](#device-sign-in) is needed.

### 5.2 Device sign-in {#device-sign-in}

A device sign-in requests a code at
`https://login.microsoftonline.com/{tenant}/oauth2/v2.0/devicecode` with the client ID and the
scopes ([configuration](#configuration)), then polls the token endpoint with `grant_type`
`urn:ietf:params:oauth:grant-type:device_code` every `interval` seconds (default 5), adding 5 s
after each `slow_down`, until it gets tokens, receives an error other than `authorization_pending`
or `slow_down`, or `expires_in` seconds have passed. The sign-in prompt is

```text
Office: sign in to Microsoft 365 (<kind> account): open <verification_uri> and enter the code <user_code> (expires in <m> min).
```

where `<kind>` is the account kind and `<m>` is `expires_in` divided by 60, rounded up. At most one device sign-in MUST run per
client ID and tenant; a call that needs one while one runs joins it. Polling MUST continue when the
call that started it ends, and MUST stop when it ends or at `/office logout`.

When a call needs a device sign-in:

- With a UI, the tool MUST show the prompt through `notify` at level `info` and as a partial result,
  then end at once, without waiting for the sign-in, with the tool error of the prompt followed by
  ` Then call Office again.`, so the turn goes on while the user signs in.
- Without a UI, the tool error is the prompt followed by ` Then call Office again.`; when the
  previous device sign-in of the kind failed without a caller, the error is that failure's text, a
  line feed, then this.

`/office login` ([command](#command)) and the library's login function show the prompt through
`notify` at level `info`, then wait for the sign-in; an aborted signal ends that wait with
`Office: cancelled`, and polling goes on.

A failed request while polling (a timeout, a network error, any 5xx status with or without an
`error` string, an `error` of `temporarily_unavailable`, or a body that is not JSON) does not end
the device sign-in: polling goes on at the current interval until `expires_in`
passes. A device sign-in that ends without tokens is the tool error of every call waiting on it,
per [sign-in errors](#sign-in-errors). A device sign-in stopped by `/office logout` ends with
`Office: sign-in failed: stopped by /office logout`. Its tokens are stored with the account's
`preferred_username` from the ID token's payload, or, when absent, `unknown`.

`expires_in` and `interval` are used when they are finite numbers above 0; otherwise `expires_in`
is 900 and `interval` 5. A call that joins a running device sign-in shows the prompt with `<m>`
computed from the time left, rounded up.

A device sign-in has no caller when its starter has stopped waiting: a tool call that has
returned, or a login whose signal was aborted. When the starter had a UI, the starter's
`notify` shows the outcome: `Office: <kind> account signed in as <username>` at level `info`, or the
error at level `error`. When the starter had no UI and the sign-in failed, the failure goes to the
next call needing a sign-in of that kind: without a UI, as the tool error of the bullet above; with
a UI, through `notify` at level `error`, after which the call starts a new sign-in. A device
sign-in whose prompt no call has shown (every caller stopped before the code request returned)
MUST be stopped as soon as the code request returns, with no outcome reported.

A call whose signal is already aborted MUST NOT start a refresh or a device sign-in; it ends with
`Office: cancelled`. A refresh or code request still running when its caller stops waiting MUST NOT
leave a rejected promise unhandled. `/office logout` MUST also stop a running refresh of the kind;
the refreshed tokens are then not stored, and its waiters get
`Office: sign-in failed: stopped by /office logout`.

### 5.3 Sign-in errors {#sign-in-errors}

Every sign-in failure is a tool error starting `Office: sign-in failed: `, followed by:

| Failure                                                                   | Text                                                                                                                                                           |
| ------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| An answer of the code or token endpoint with an `error` string            | `<error>` with invisible characters removed, then `: <first line of error_description>` when that is a non-empty string, cut at 300 UTF-16 code units with `…` |
| Any other status outside 200–299                                          | `HTTP <status>`                                                                                                                                                |
| A code answer without `device_code`, `user_code` or `verification_uri`    | `the code response is incomplete`                                                                                                                              |
| A token answer without `access_token`                                     | `no access token`                                                                                                                                              |
| `expires_in` passed                                                       | `the code expired`                                                                                                                                             |
| Timeout, network error or a body that is not JSON (code request, refresh) | the reason text of [requests and failures](#requests)                                                                                                          |
| The token store cannot be written                                         | `cannot write the token store: <code>`, where `<code>` is the file system error code                                                                           |

### 5.4 Token store {#token-store}

The token store is the file `<pi-dent directory>/office/tokens.json` (see
[test seam](#test-seam)): a JSON object
`{ "version": 1, "accounts": [...] }`, one account per client ID and tenant, each with the fields
`clientId`, `tenant`, `username`, `accessToken`, `refreshToken` and `expiresAt` (ms since the Unix
epoch). Accounts of both kinds are kept side by side. The extension MUST create the directory with mode `0700` and write the file with mode
`0600`, through a temporary file in the same directory renamed over it; a temporary file left by a
failed write MUST be removed; when that removal also fails, the error of
[sign-in errors](#sign-in-errors) names the write's error code only. A file that is missing counts as holding no account; one that is unparsable, has another
`version` or holds an account without every field above with its type counts as unreadable and
holding no account, including its well-formed accounts; when it exists but cannot be
used, the next write replaces it. The first call or command that reads it with a UI shows
`Office: ignored the unreadable token store <path>` through `notify` at level `warning`, once per
extension instance; calls without a UI do not use up that notice.

## 6. Tool result {#result}

The result text starts with the line `Office: <service>.<action> (<kind> account)`; when the call
gave parameters the action does not use ([validation](#validation)), the next line is
`Ignored: <parameters>`, naming them in the order of the [registration](#registration) table,
joined by `, `. Then the action's output:

- A list: one block per item, separated by a blank line, in the order Graph returned them, each
  field on its own line as `<field>: <value>`, fields with no value left out. When Graph's response
  has an `@odata.nextLink`, or a list kept only the first `count` items, the last line is
  `More items exist; raise count (at most 50) or narrow the query.` An empty list is the line
  `No items.`
- A single item: its fields as in a list, then a blank line and its text body.
- A download: as [downloads](#downloads) says.
- A write: `Done.`, followed by the created item's `id` and `webUrl` or `webLink`, when Graph
  returns them.

Text from Graph (subjects, names, previews, bodies, message content, file content) is untrusted.
In every field and body, invisible characters (Unicode Cc except tab and line feed, Cf, and the
variation selectors) MUST be removed. A field is one line: runs of white space are collapsed to one
space and the ends trimmed; HTML is reduced to its text only in a search `summary`, and every other
field keeps `<`, `>` and `&` as they are. A body (a mail or event body, a chat or channel message
shown as the field `text`) whose Graph `contentType` is `html` is reduced to its text, with a line
break after each `br` (with or without attributes), `p`, `div`, `li`, `tr`, `h1`–`h6` and
`blockquote` element; in any body, runs of white space other than line feeds are collapsed to one
space, spaces next to a line feed removed, runs of three or more line feeds collapsed to two, and
the ends trimmed. File content is only cleaned as [SharePoint](#sharepoint)
says. A body or file content is cut at 20000 UTF-16 code units with the line
`[cut at 20000 characters]` appended.

Each body and file content MUST be enclosed between the lines
`<<<untrusted <nonce>` and `>>>untrusted <nonce>`, where `<nonce>` is 12 lowercase hexadecimal
digits drawn at random per call, so text inside cannot forge the result's own lines. The fields
shown per item kind are the implementation's choice; each item MUST show its `id`. The link of a
written item is shown as the field `link`.

`details` holds `account` (the kind), `service`, `action`, `ignored` (the ignored parameters), `items` (the listed or single item's fields as an array of
objects) and `more` (whether the more-items line was shown).

## 7. Command {#command}

The extension MUST register the command `office`. Its argument is split at white space into a verb
and an optional account kind `<kind>`, which defaults per [account choice](#account-choice):

| Argument          | Effect                                                                                                                                |
| ----------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| `login [<kind>]`  | Gets a token as in [tokens](#tokens), showing the prompt through `notify`; ends with `Office: <kind> account signed in as <username>` |
| `logout [<kind>]` | Stops the kind's running device sign-in and removes its account; `Office: <kind> account signed out`                                  |
| `status` or empty | One notification: a status line per kind, `work` first, then `Office: default account <kind>`                                         |
| anything else     | `Office: usage: /office login [work\|personal] \| logout [work\|personal] \| status` at level `warning`                               |

A status line is `Office: <kind> account signed in as <username> (tenant <tenant>, client <clientId>)`
or `Office: <kind> account not signed in`; lines are joined by line feeds. Each outcome is shown once
through `notify`; failures at level `error` with the tool's error text.

## 8. Configuration {#configuration}

The extension reads the root key `office` of pi-dent's `pi-dent.conf`, global and project layers,
as pi-dent-agent `specs/config-file.md` specifies, the global layer being
`<pi-dent directory>/pi-dent.conf` (see [test seam](#test-seam)), once per extension instance at its
first `session_start` or first call.

| Key                        | Type                 | Default                                                                          |
| -------------------------- | -------------------- | -------------------------------------------------------------------------------- |
| `office.work`              | object               | the defaults of its keys                                                         |
| `office.work.clientId`     | UUID string          | `PI_DENT_OFFICE_WORK_CLIENT_ID`, else `14d82eec-204b-4c2f-b7e8-296a70dab67e`     |
| `office.work.tenant`       | string               | `PI_DENT_OFFICE_WORK_TENANT`, else `organizations`                               |
| `office.work.scopes`       | array of strings     | the default work scopes below                                                    |
| `office.personal`          | object               | the defaults of its keys                                                         |
| `office.personal.clientId` | UUID string          | `PI_DENT_OFFICE_PERSONAL_CLIENT_ID`, else `14d82eec-204b-4c2f-b7e8-296a70dab67e` |
| `office.personal.scopes`   | array of strings     | the default personal scopes below                                                |
| `office.defaultAccount`    | `work` or `personal` | `PI_DENT_OFFICE_ACCOUNT`, else none                                              |
| `office.confirmWrites`     | boolean              | `false`                                                                          |

`office.work` and `office.personal` each describe the app registration one account kind signs in
with: its client ID, and its scopes; the `work` kind also its tenant, while the `personal` kind
always uses the tenant `consumers`. The two kinds can name different app registrations; a kind
without settings uses Microsoft's public client. Default work scopes:
`User.Read`, `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Chat.ReadWrite`,
`ChannelMessage.Send`, `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `Files.ReadWrite.All`,
`Sites.ReadWrite.All`. Default personal scopes: `User.Read`, `Mail.ReadWrite`, `Mail.Send`,
`Calendars.ReadWrite`, `Files.ReadWrite.All`. The scopes sent are a kind's scopes plus
`offline_access`, `openid` and `profile`, each once. A work tenant is `common`, `organizations`, a
UUID, or a domain name; `consumers` is not one, so the two kinds never share a stored account. String values may use the placeholders of pi-dent-agent
`specs/config-file.md`, such as `${env.MY_CLIENT_ID}`; pi-dent reports a placeholder that does not
expand, and the value is then absent (an array element removed), as that spec says. String values
and environment variables are trimmed, and an empty or white-space-only environment variable counts
as unset.

Diagnostics, each shown through `notify` at level `warning` at `session_start` with a UI, where
`<source>` is the file that set the key:

- A value of the wrong type or form: `pi-dent-office: <source>: office.<path> must be <form>`, where
  `<path>` is the key below `office` (such as `work.clientId`) and `<form>` is `a UUID` for a
  client ID, `common, organizations, a UUID or a domain` for a tenant,
  `a non-empty array of scope names` for a scope list, `work or personal` for an account kind,
  `a boolean` for `office.confirmWrites`, and `an object` for `office.work` and `office.personal`.
- `office` not an object: `pi-dent-office: <source>: office must be an object`.
- Unknown keys of `office`, `office.work` or `office.personal`:
  `pi-dent-office: <source>: office<.path> has unknown keys <keys>` (`, `-joined, sorted), except
  the keys of the next item.
- A key of the earlier flat layout, which is no longer read:
  `pi-dent-office: <source>: office.<key> is no longer read; use <replacement>`, with the
  replacement `office.work.clientId and office.personal.clientId` for `clientId`,
  `office.work.tenant` for `tenant`, `office.work.scopes` for `scopes` and
  `office.personal.scopes` for `personalScopes`.
- An environment variable of the wrong form: `pi-dent-office: <variable> must be <form>`, falling
  back the same way; a configuration key wins over its environment variable.
- `PI_DENT_OFFICE_CLIENT_ID` or `PI_DENT_OFFICE_TENANT` set and non-empty:
  `pi-dent-office: <variable> is no longer read; use <replacement>`, with
  `PI_DENT_OFFICE_WORK_CLIENT_ID and PI_DENT_OFFICE_PERSONAL_CLIENT_ID` and
  `PI_DENT_OFFICE_WORK_TENANT` respectively.

Diagnostics of environment variables come first (wrong forms in the order of the table, then the
no-longer-read ones), then those of the layers, global first. Within a layer: wrong values in the
order of the table, then unknown keys of `office`, then no-longer-read keys, then unknown keys of
`office.work` and of `office.personal`. A key set in both layers is attributed to the project
layer only. An invalid configuration value falls back to its environment variable when that is
valid, else to the default. A wrong-form environment variable is reported also when a
configuration key overrides it. Values are validated after the layers are merged, so a value
overridden by the project layer is not checked. `office must be an object` is the only diagnostic
of its layer. Unknown keys set in both layers give one diagnostic per layer, global first. The
no-longer-read keys, and the no-longer-read variables, are reported in the order of their list
above.

> Note (non-normative): the default client ID is Microsoft's public "Microsoft Graph Command Line
> Tools" app, so sign-in needs no app registration; `ChannelMessage.Read.All`, needed by
> `list_channel_messages`, requires admin consent and so is not a default scope.

## 9. Package {#package}

The published package MUST list `@earendil-works/pi-ai`, `@earendil-works/pi-agent-core`,
`@earendil-works/pi-coding-agent`, `@earendil-works/pi-tui` and `typebox` as peers with range `*`
and never as dependencies; every bare runtime import of its entry's modules MUST name a dependency
or a peer; and the entry MUST load with only `dependencies` installed.

## 10. Normative references {#normative-references}

- [Graph]: Microsoft Graph REST API v1.0, the endpoints named in [actions](#actions).
- [RFC 8628]: OAuth 2.0 Device Authorization Grant, Sections 3.1–3.5.
- [ISO 8601]: Date and time, the extended date-time format.
- [RFC 3629]: UTF-8.

## 11. Specification gaps {#gaps}

- Office documents (`.docx`, `.xlsx`, `.pptx`) are not converted to text by `read_file`.
- Paging beyond 50 items is not offered.
- The [write confirmation](#write-confirmation) of `send_draft` shows the draft's `id`, not its
  recipients, subject or text.
- A saved draft cannot be changed or deleted through the tool.
- Item and link attachments cannot be downloaded; neither can a file over 268435456 bytes.
- A download is not resumed; an interrupted one starts again.
- The containment check of [downloads](#downloads) works on path names: a process that replaces
  a directory inside the working directory during a download can redirect it, and one that
  replaces the target while a failed download is removed can lose its replacement.
- `saveTo` segments that are Windows device names are not refused.
- Logout does not revoke the refresh token at Microsoft.
- Two pi processes writing the token store at once can lose one write; there is no file lock.
- A command run without a UI has no channel to report its outcome.
- An `error` string that is empty once invisible characters are removed gives an empty `<error>`.
- The total size of a list result is bounded only by `count` and the per-body cut.
