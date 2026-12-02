# Microsoft Graph and sign-in facts

Non-normative. The API facts `specs/office.md` relies on, with the Microsoft documentation they
come from. Read before changing an action or the sign-in.

## Sign-in

- Device code flow on the Microsoft identity platform:
  <https://learn.microsoft.com/entra/identity-platform/v2-oauth2-device-code>. `POST
  /{tenant}/oauth2/v2.0/devicecode` returns `device_code`, `user_code`, `verification_uri`,
  `expires_in` and `interval`; polling `/token` answers `authorization_pending`, `slow_down`,
  `authorization_declined`, `bad_verification_code` or `expired_token` until the user signs in.
- Refresh tokens: <https://learn.microsoft.com/entra/identity-platform/refresh-tokens>. An expired
  or revoked refresh token answers `invalid_grant`.
- The default client ID `14d82eec-204b-4c2f-b7e8-296a70dab67e` is Microsoft's first-party public
  client "Microsoft Graph Command Line Tools", the one Microsoft Graph PowerShell uses with
  `Connect-MgGraph -UseDeviceCode`. Tenants that block it, or that require their own app, set
  `office.clientId` to an app registration with "Allow public client flows" enabled and the
  delegated permissions of `office.scopes`.
- Delegated permissions and which need admin consent:
  <https://learn.microsoft.com/graph/permissions-reference>. `ChannelMessage.Read.All` needs admin
  consent, so it is not a default scope; `teams.list_channel_messages` fails with 403 without it.

## Endpoints

| Service    | Documentation                                                                                                                      |
| ---------- | ---------------------------------------------------------------------------------------------------------------------------------- |
| Outlook    | <https://learn.microsoft.com/graph/api/resources/message> (list, get, sendMail, reply, replyAll)                                   |
| Calendar   | <https://learn.microsoft.com/graph/api/resources/event> (calendarView, create, update, delete, accept, decline, tentativelyAccept) |
| Teams      | <https://learn.microsoft.com/graph/api/resources/chatmessage>, `joinedTeams`, `channels`, `chats`                                  |
| SharePoint | <https://learn.microsoft.com/graph/api/resources/driveitem>, `search/query`, `sites?search=`                                       |

- `Prefer: outlook.body-content-type="text"` returns message and event bodies as text;
  `Prefer: outlook.timezone="UTC"` returns event times in UTC.
- `$search` on messages cannot be combined with `$orderby`.
- Channel and chat message lists accept `$top` up to 50.
- Simple upload (`PUT …:/content`) takes files up to 250 MB; the spec caps it at 4 MiB of text.
- A drive item's `@microsoft.graph.downloadUrl` is pre-authenticated and short-lived; it must be
  fetched without the `Authorization` header.
