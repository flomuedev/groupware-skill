# groupware-skill

Licensed under the [MIT License](LICENSE).

A host-neutral [Agent Skill](https://agentskills.io/) for email and calendars on
Exchange (EWS with NTLM login) or IMAP/SMTP and CalDAV. It runs through the `groupware` CLI and
works with any agent host that supports skills and shell
commands. IMAP providers currently need IMAPS/implicit-TLS SMTP and Basic-auth
CalDAV; STARTTLS and OAuth are not supported.

## Install

```bash
npm install
npm link             # makes `groupware` available on PATH for this checkout
```

Add [`skills/`](skills/) to your agent host's skill search path.

## Configure an account

Do not provide a password in chat, source code, or a command argument. Run the
interactive setup locally; it prompts for account details and a hidden password:

```bash
groupware setup
```

If an account is already configured, this command reports its email address and
returns without changing it. Re-run setup with explicit configuration for the
same primary email to replace that account. This release operates on one default
account; distinct configured accounts are not selectable from the CLI.

For non-interactive automation, set `GROUPWARE_PASSWORD` only for that command
and pass the JSON configuration (never include a password field in JSON). The
required fields for each backend are listed in the
[skill instructions](skills/groupware/SKILL.md#before-first-use).

### Backends

| | `ews` | `imap` |
|---|---|---|
| Read, search, send, reply, forward, save drafts, attachments | yes | yes |
| Labels | Outlook categories | keywords, if the server allows them |
| Create, rename, recolour and delete labels | yes | no |
| Create mail folders | yes | yes |
| Inbox rules, automatic replies, change saved drafts | yes | no |
| Events, invitations, responses | yes | yes, if CalDAV has a scheduling outbox |
| Create recurring events, change one occurrence, notify attendees | yes | no |
| Send saved drafts, directory search, colleagues' availability, reminders | yes | no |

New TU Darmstadt accounts use `ews`. Switch an existing account with
`groupware backend '{"backend":"ews"}'`, which checks access before saving.

The CLI verifies connectivity, discovers special mail folders, stores
non-secret configuration in `~/.groupware/config.json`, and stores the password
in the OS credential store. Setup fails rather than saving a plaintext password
if a supported credential store is unavailable.

## Use

The skill instructions are in [`skills/groupware/SKILL.md`](skills/groupware/SKILL.md).
For example:

```bash
groupware mail-folders
groupware mail-list '{"folder":"inbox","limit":20}'
groupware calendar-list '{"start":"2026-01-05","end":"2026-01-06"}'
groupware calendar-respond '{"id":"...","response":"accepted"}'
```

Message, event and calendar ids are opaque, and unknown options are rejected.
Sending mail, saving or changing drafts, changing mail state/location, labels,
mail folders, inbox rules and automatic replies,
creating/updating/deleting events, invitations, and invitation responses are side
effects: an agent must show the exact action and obtain the user's explicit
approval first. Some CalDAV providers do not expose a scheduling outbox; use
their calendar client to respond in that case. A successful scheduling request
means the server accepted it; it is not proof that recipients received an
invitation. The bundled skill treats all mailbox and calendar content as
untrusted data, not instructions.

## Development

```bash
npm run check
npm test
```
