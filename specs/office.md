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
whether the session has a UI (`hasUI`) and gives `notify`, which shows a message at a level
(`info`, `warning`, `error`) in the UI. `execute` returns `content` (text for the model) and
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

| Parameter   | Type             | Meaning                                                                        |
| ----------- | ---------------- | ------------------------------------------------------------------------------ |
| `service`   | string           | A service                                                                      |
| `account`   | string           | An account kind; default per [account choice](#account-choice)                 |
| `action`    | string           | An action of [actions](#actions)                                               |
| `id`        | string           | The id of a message, event or drive item                                       |
| `query`     | string           | Search text                                                                    |
| `folder`    | string           | A mail folder: a well-known name such as `inbox`, `sentitems`, or a folder id  |
| `count`     | integer          | The most items to list, 1 to 50 inclusive; default 10                          |
| `to`        | array of strings | Recipient email addresses                                                      |
| `cc`        | array of strings | Copy recipient email addresses                                                 |
| `subject`   | string           | A mail or event subject                                                        |
| `body`      | string           | Plain text: a mail body, reply, chat or channel message, event body or comment |
| `replyAll`  | boolean          | Reply to all recipients; default `false`                                       |
| `start`     | string           | An ISO 8601 date-time                                                          |
| `end`       | string           | An ISO 8601 date-time                                                          |
| `timeZone`  | string           | The time zone of `start` and `end` for event writes; default `UTC`             |
| `attendees` | array of strings | Attendee email addresses                                                       |
| `location`  | string           | An event location                                                              |
| `online`    | boolean          | Create the event as a Teams meeting; default `false`                           |
| `response`  | string           | `accept`, `decline` or `tentative`                                             |
| `teamId`    | string           | A team id                                                                      |
| `channelId` | string           | A channel id                                                                   |
| `chatId`    | string           | A chat id                                                                      |
| `siteId`    | string           | A SharePoint site id                                                           |
| `driveId`   | string           | A drive (document library) id                                                  |
| `path`      | string           | A path inside a drive, relative to its root, `/`-separated                     |
| `content`   | string           | The text of a file to upload                                                   |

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
4. Each parameter the action requires is present and, for a string, not empty after trimming,
   else `Office: <service>.<action> requires <parameter>`, naming the first missing one in the
   order of the action's row. An array parameter that is required is present when it has at least
   one element.
5. `count` is an integer from 1 to 50, else `Office: count must be an integer from 1 to 50`.
6. `start` and `end`, when present, parse as date-times [ISO 8601], else
   `Office: <parameter> must be an ISO 8601 date-time`; when both are present and both carry an
   offset or `Z`, `end` is after `start`, else `Office: end must be after start`.
7. `response`, when the action uses it, is `accept`, `decline` or `tentative`, else
   `Office: response must be one of accept, decline, tentative`.

String parameters are trimmed before use. Parameters an action does not use are ignored.

### 2.3 Account choice {#account-choice}

The account kind of a call is `account`; without it, `office.defaultAccount`
([configuration](#configuration)); without that, `personal` when only the personal kind has a
stored account, else `work`. With the `personal` kind, every `teams` action and `sharepoint.search`
and `sharepoint.list_sites` are the tool error
`Office: <service>.<action> is not available for personal accounts`, checked after
[validation](#validation) and before sign-in.

### 2.4 Test seam {#test-seam}

The library MUST provide a factory that builds the tool and the command from these options:

| Option    | Type                                     | Default                   |
| --------- | ---------------------------------------- | ------------------------- |
| `fetch`   | a function with the signature of `fetch` | the global `fetch`        |
| `now`     | `() => number`, ms since the Unix epoch  | `Date.now`                |
| `sleep`   | `(ms, signal) => Promise<void>`          | a timer                   |
| `homeDir` | an absolute path                         | the user's home directory |
| `env`     | a map of environment variable names      | the process environment   |

Every request MUST go through `fetch`; the token store lives under `homeDir`. `index.ts` MUST
call the factory with no option.

## 3. Actions {#actions}

Each row gives the action, the parameters it requires, the parameters it also uses, and the Graph
request it sends, relative to `https://graph.microsoft.com/v1.0`. `{x}` is the parameter `x`,
percent-encoded as a URL path segment; a `path` is encoded segment by segment. List actions send
`$top` set to `count`.

### 3.1 Outlook {#outlook}

| Action          | Requires                | Uses                       | Request                                                               |
| --------------- | ----------------------- | -------------------------- | --------------------------------------------------------------------- |
| `list_messages` |                         | `folder`, `query`, `count` | `GET /me/mailFolders/{folder}/messages`; `folder` defaults to `inbox` |
| `get_message`   | `id`                    |                            | `GET /me/messages/{id}`                                               |
| `send_message`  | `to`, `subject`, `body` | `cc`                       | `POST /me/sendMail`                                                   |
| `reply_message` | `id`, `body`            | `replyAll`                 | `POST /me/messages/{id}/reply`, or `/replyAll` when `replyAll`        |

`list_messages` without `query` MUST order by `receivedDateTime desc`; with `query` it MUST send
`$search` set to `query` in double quotes, with each `"` in it removed, and no `$orderby`. Message
requests MUST send `Prefer: outlook.body-content-type="text"`. `send_message` MUST send the body
as `contentType` `Text` and save the message to Sent Items.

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
`start/dateTime` and send `Prefer: outlook.timezone="UTC"`; so MUST `get_event`. An
`update_event` with none of its used parameters is the tool error
`Office: calendar.update_event requires at least one field to change`, checked after
[validation](#validation). `update_event` MUST send only the fields given; `attendees` replaces the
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

| Action        | Requires          | Uses                                 | Request                                                          |
| ------------- | ----------------- | ------------------------------------ | ---------------------------------------------------------------- |
| `search`      | `query`           | `count`                              | `POST /search/query` for entity type `driveItem`                 |
| `list_sites`  |                   | `query`, `count`                     | `GET /sites?search={query}`; `query` defaults to `*`             |
| `list_files`  |                   | `driveId`, `siteId`, `path`, `count` | `GET {drive}/root/children`, or `{drive}/root:/{path}:/children` |
| `read_file`   | `id`              | `driveId`, `siteId`                  | `GET {drive}/items/{id}`, then its download URL                  |
| `upload_file` | `path`, `content` | `driveId`, `siteId`                  | `PUT {drive}/root:/{path}:/content`                              |

`read_file` MUST fetch the item's `@microsoft.graph.downloadUrl` without the `Authorization`
header. It returns the content as text only when the item's size is at most 1048576 bytes and the
content decodes as UTF-8 [RFC 3629] without a NUL character; otherwise the result holds the item's
metadata and the line `Not shown: <reason>; open <webUrl>`, where `<reason>` is
`larger than 1048576 bytes` or `not a text file`. `upload_file` MUST send `content` untrimmed as UTF-8 and
MUST refuse, before sign-in, with the tool error `Office: content exceeds 4194304 bytes`, content
longer than 4194304 bytes in UTF-8. The text of `read_file` keeps its white space: only line endings
are normalised to line feeds and invisible characters removed, then it is cut as a body is
([tool result](#result)).

## 4. Requests and failures {#requests}

Every Graph request MUST carry `Authorization: Bearer <access token>` and
`User-Agent: pi-dent-office/<version>`, where `<version>` is the package's version. A request MUST
be aborted after 30 s, and a response body read past 4194304 bytes MUST be abandoned. A status
outside 200–299 is the tool error `Office: <service>.<action> failed: HTTP <status>`, followed by
`: <code>: <message>` when the body's `error.code` and `error.message` are strings, with the
message cut to 300 UTF-16 code units and `…` appended when cut. On 401 or 403 the error MUST also
end with ` (check the account's permissions and office.scopes)`; on 429 or 503 with a
`Retry-After` header of whole seconds, with ` (retry after <n> s)`. A timeout is
`Office: <service>.<action> failed: timed out after 30 s`, a cut body
`Office: <service>.<action> failed: response exceeds 4194304 bytes`, any other network failure
`Office: <service>.<action> failed: network error: <message>`. An aborted signal is the tool error
`Office: cancelled`. The tool MUST NOT retry a request.

No tool result, error, notification or update MUST contain an access token or a refresh token.

## 5. Sign-in {#sign-in}

### 5.1 Tokens {#tokens}

Before the first request of a call the tool gets an access token for the client ID and tenant of
the call's account kind ([account choice](#account-choice), [configuration](#configuration)):

1. A stored access token that expires more than 60 s after `now` is used.
2. Otherwise, a stored refresh token is redeemed at
   `https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token` with `grant_type`
   `refresh_token` and the configured scopes; the new tokens are stored. When the token endpoint
   answers `invalid_grant`, the account is removed from the store and step 3 follows; any other
   failure is the tool error `Office: sign-in failed: <error>: <error_description>`.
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
  then wait for the sign-in. An aborted signal ends the wait with `Office: cancelled`; polling goes
  on.
- Without a UI, the tool error is the prompt followed by ` Then call Office again.`

A device sign-in that ends without tokens is the tool error of every call waiting on it:
`Office: sign-in failed: <error>` for a token endpoint error (`authorization_declined`,
`expired_token`, …), `Office: sign-in failed: the code expired` when `expires_in` passed, or
`Office: sign-in failed: HTTP <status>` for a code request that failed. Its tokens are stored with
the account's `preferred_username` from the ID token's payload, or, when absent, `unknown`.

### 5.3 Token store {#token-store}

The token store is the file `<home>/.pi/pi-dent/office/tokens.json`: a JSON object
`{ "version": 1, "accounts": [...] }`, one account per client ID and tenant, each with the fields
`clientId`, `tenant`, `username`, `accessToken`, `refreshToken` and `expiresAt` (ms since the Unix
epoch). Accounts of both kinds are kept side by side. The extension MUST create the directory with mode `0700` and write the file with mode
`0600`, through a temporary file in the same directory renamed over it. A file that is missing counts as holding no account; one that is unparsable, has another
`version` or holds an account without every field above with its type counts as unreadable and
holding no account; when it exists but cannot be
used, the next write replaces it and the tool's first `notify` (with a UI) says
`Office: ignored the unreadable token store <path>`.

## 6. Tool result {#result}

The result text starts with the line `Office: <service>.<action> (<kind> account)`, then the action's output:

- A list: one block per item, separated by a blank line, in the order Graph returned them, each
  field on its own line as `<field>: <value>`, fields with no value left out. When Graph's response
  has an `@odata.nextLink`, or a list kept only the first `count` items, the last line is
  `More items exist; raise count (at most 50) or narrow the query.` An empty list is the line
  `No items.`
- A single item: its fields as in a list, then a blank line and its text body.
- A write: `Done.`, followed by the created item's `id` and `webUrl` or `webLink`, when Graph
  returns them.

Text from Graph (subjects, names, previews, bodies, message content) is untrusted. HTML MUST be
reduced to its text, invisible characters (Unicode Cc except tab and line feed, Cf, and the
variation selectors) MUST be removed, and runs of white space other than line breaks in a body
collapsed. Chat and channel messages show their content as the field `text`, cleaned as a body. A body is cut at 20000 UTF-16 code units with the line `[cut at 20000 characters]`
appended. The fields shown per item kind are the implementation's choice; each item MUST show
its `id`.

`details` holds `account` (the kind), `service`, `action`, `items` (the listed or single item's fields as an array of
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
as pi-dent-agent `specs/config-file.md` specifies, once per extension instance at its
first `session_start` or first call.

| Key                     | Type                 | Default                                                                 |
| ----------------------- | -------------------- | ----------------------------------------------------------------------- |
| `office.clientId`       | UUID string          | `PI_DENT_OFFICE_CLIENT_ID`, else `14d82eec-204b-4c2f-b7e8-296a70dab67e` |
| `office.tenant`         | string               | `PI_DENT_OFFICE_TENANT`, else `organizations`                           |
| `office.scopes`         | array of strings     | the default work scopes below                                           |
| `office.personalScopes` | array of strings     | the default personal scopes below                                       |
| `office.defaultAccount` | `work` or `personal` | `PI_DENT_OFFICE_ACCOUNT`, else none                                     |

Both kinds use `office.clientId`. The `work` kind uses `office.tenant` and `office.scopes`; the
`personal` kind uses the tenant `consumers` and `office.personalScopes`. Default work scopes:
`User.Read`, `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Chat.ReadWrite`,
`ChannelMessage.Send`, `Team.ReadBasic.All`, `Channel.ReadBasic.All`, `Files.ReadWrite.All`,
`Sites.ReadWrite.All`. Default personal scopes: `User.Read`, `Mail.ReadWrite`, `Mail.Send`,
`Calendars.ReadWrite`, `Files.ReadWrite.All`. The scopes sent are a kind's scopes plus
`offline_access`, `openid` and `profile`, each once. A tenant is `common`, `organizations`,
`consumers`, a UUID, or a domain name. A value of the wrong type or form, and an unknown key, is a
diagnostic `pi-dent-office: <source>: <message>`, where `<source>` is the file that set it, shown
through `notify` at level `warning` at `session_start` with a UI, and the setting falls back to its
default. An environment variable of the wrong form is the diagnostic
`pi-dent-office: <variable> must be …` and falls back the same way; a configuration key wins over
its environment variable.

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
- Logout does not revoke the refresh token at Microsoft.
- Microsoft's error codes and messages are passed through as they come.
