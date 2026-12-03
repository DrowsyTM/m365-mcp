# M365 MCP — Teams, Outlook, and Calendar

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Node.js runtime](https://img.shields.io/badge/node-%3E%3D20-brightgreen.svg)](https://nodejs.org/)

A fork of [msteams-mcp](https://github.com/m0nkmaster/msteams-mcp). Search Teams messages and Outlook email, read your calendar and meeting transcripts, and work with chats using your existing Microsoft sign-in. No custom Azure app registration required.


## Features

- **Do real work** - search, unread chats, threads, replies, people, channels, meetings, transcripts, files, reactions, and assignments on education tenants.
- **Sign in once** - tokens refresh automatically and the browser stays out of routine operations.
- **Local credentials** - the saved session is encrypted on disk.
- **CLI parity** - the included `msteams` CLI can call the same tools as MCP clients.



## Quick start



### Prerequisites

- Node.js 22.12 or newer recommended for building the fork
- A Microsoft account with Teams access
- Chrome on macOS/Linux or Edge on Windows, or configure [another supported browser](#browser-setup) before signing in



### Build the fork

```bash
git clone https://github.com/DrowsyTM/m365-mcp.git
cd m365-mcp
npm ci
npm run build
```

### Configure your MCP client

Point your MCP client at the fork's build. The upstream `msteams-mcp` npm package does not include this fork's changes.

```json
{
  "mcpServers": {
    "teams": {
      "command": "node",
      "args": ["/absolute/path/to/m365-mcp/dist/index.js"]
    }
  }
}
```

Ask your assistant to call `m365_login` once and complete the Microsoft sign-in in the browser.

## How it works

This server calls Microsoft's Teams services directly (Substrate, chatsvc, CSA), using the authenticated session created by the Teams web app.

1. `m365_login` opens a browser for your normal Microsoft sign-in.
2. The resulting OAuth tokens and session data are encrypted and cached locally.
3. Routine operations use those tokens directly, without browser automation.
4. Expiring tokens are refreshed automatically over HTTP, with headless browser SSO as a fallback.

Your access remains limited to what your Teams account can already see and do.

### Browser setup

The server uses your system's Chrome (macOS/Linux) or Edge (Windows) for authentication.

To use Firefox instead, install Playwright's Firefox build and set `TEAMS_BROWSER=firefox` in the server's environment:

```bash
npx playwright install firefox
```

Before signing in, add `"env": { "TEAMS_BROWSER": "firefox" }` to the Teams server entry in your MCP client. For standalone CLI use, set `TEAMS_BROWSER=firefox` in the shell that launches it. The variable also accepts `chrome` and `msedge`.

### Read-only mode

Add `"env": { "TEAMS_MCP_READ_ONLY": "true" }` to the Teams server entry and restart the client. If the entry already has an `env` object, add the variable to it.

For the CLI, set the variable in your shell before running commands: `export TEAMS_MCP_READ_ONLY=true` in Bash or `$env:TEAMS_MCP_READ_ONLY = 'true'` in PowerShell.

This mode blocks actions such as sending or editing messages, changing read status, and downloading files to the server's disk. Normal sign-in and token refresh still work. Thread reads cannot use `markRead: true`, and `m365_login` cannot use `forceNew: true`. The mode does not change your Microsoft account's permissions or OAuth scopes. Leave the variable unset to keep the full tool set.

### CLI

From the built checkout, run `node dist/cli.js help` for the command list. To use `msteams` directly, run `npm install --global .` from the built checkout. See [CLI Usage](#cli-usage) for examples.

## Available Tools

**Upgrading an MCP client?** Update saved calls and allowlists: `teams_login` → `m365_login`, `teams_status` → `m365_status`, and `teams_search_email` → `outlook_search_email`. The old MCP names are no longer accepted. The CLI commands `msteams login`, `msteams status`, and `msteams email` are unchanged.



### Search & Discovery


| Tool                 | Description                                                                                                                                           |
| -------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------- |
| `teams_search`       | Search Teams messages with operators (`from:`, `sent:`, `in:`, `hasattachment:`, etc.)                                                                |
| `outlook_search_email` | Search emails in your mailbox (same auth as Teams - no extra login) |
| `teams_get_email`    | Get one email's full body, recipients and attachment list, by ID from `outlook_search_email` |
| `teams_list_chats`   | List recent conversations (1:1, group, meeting, channel) with a last-message preview                                                                  |
| `teams_get_new_messages` | New messages across conversations since an opaque cursor; cheap polling with compact summaries (`after`/`nextAfter`)                              |
| `teams_get_message`  | Get full message content and reactions using a conversation ID and a plain message ID |
| `teams_get_thread`   | Get messages from a conversation/thread; includes reactions; `threadRootId` scopes to one channel thread; `fromUrl` accepts a Teams message deep link; `cursor` pages back through older history |
| `teams_find_channel` | Find channels by name (your teams + org-wide discovery)                                                                                               |
| `teams_get_tags`     | List a team's channel tags for tag @mentions                                                                                                          |
| `teams_get_activity` | Get activity feed (mentions, reactions, replies, notifications)                                                                                       |




### Messaging


| Tool                   | Description                                                                                                                                                                                                           |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `teams_send_message`   | Send a message (default: self-chat/notes). `replyToMessageId` for thread replies, `subject` for a new channel thread, `scheduleAt` to schedule, `contentType` (`auto`/`text`/`html`/`markdown`) to control formatting |
| `teams_wait_for_reply` | Block until a new message arrives (server-side poll, capped ~110s); idempotent `after`/`nextAfter` cursor - pair with `teams_send_message`                                                                            |
| `teams_edit_message`   | Edit one of your own messages (`contentType` supported)                                                                                                                                                               |
| `teams_delete_message` | Delete one of your own messages (soft delete)                                                                                                                                                                         |




### People & Contacts


| Tool                          | Description                                                                    |
| ----------------------------- | ------------------------------------------------------------------------------ |
| `teams_get_me`                | Get current user profile (email, name, ID)                                     |
| `teams_search_people`         | Search for people by name or email                                             |
| `teams_get_frequent_contacts` | Get frequently contacted people (useful for name resolution)                   |
| `teams_get_person`            | Resolve one or more MRIs to full profiles (name, email, job title, department) |
| `teams_get_chat`              | Get conversation ID for 1:1 chat with a person                                 |
| `teams_create_group_chat`     | Create a new group chat with multiple people (2+ others)                       |




### Organisation


| Tool                         | Description                                                  |
| ---------------------------- | ------------------------------------------------------------ |
| `teams_get_sections` | List sidebar sections or inspect the conversations in one by name or ID |
| `teams_update_section` | Create or delete a custom section, or add or remove a conversation |
| `teams_get_favorites`        | Get pinned/favourite conversations                           |
| `teams_add_favorite`         | Pin a conversation                                           |
| `teams_remove_favorite`      | Unpin a conversation                                         |
| `teams_save_message`         | Bookmark a message                                           |
| `teams_unsave_message`       | Remove bookmark from a message                               |
| `teams_get_saved_messages`   | Get list of saved/bookmarked messages with source references |
| `teams_get_followed_threads` | Get list of followed threads with source references          |
| `teams_get_unread`           | Get unread counts (aggregate or per-conversation)            |
| `teams_mark_read`            | Mark a conversation as read up to a message                  |




### Reactions


| Tool                    | Description                                              |
| ----------------------- | -------------------------------------------------------- |
| `teams_search_emoji`    | Search for emojis by name (standard + custom org emojis) |
| `teams_add_reaction`    | Add an emoji reaction to a message                       |
| `teams_remove_reaction` | Remove an emoji reaction from a message                  |


**Quick reactions:** `like`, `heart`, `laugh`, `surprised`, `sad`, `angry` can be used directly without searching.

### Calendar & Meetings


| Tool                   | Description                                                            |
| ---------------------- | ---------------------------------------------------------------------- |
| `teams_get_meetings`   | Get meetings from calendar (defaults to next 7 days)                   |
| `teams_get_transcript` | Get meeting transcript (requires `threadId` from `teams_get_meetings`) |


`teams_get_meetings` returns: subject, times, organiser, join URL, `threadId` for meeting chat. Use `threadId` with `teams_get_thread` to read meeting chat, or with `teams_get_transcript` to get the full transcript with speakers and timestamps.

### Files


| Tool                     | Description                                                        |
| ------------------------ | ------------------------------------------------------------------ |
| `teams_get_shared_files` | Get files and links shared in a conversation (supports pagination) |
| `teams_download_file`    | Download a shared file or assignment attachment to a local path    |


`teams_get_shared_files` returns both files (name, extension, URL, size) and links (URL, title), along with who shared each item. Works for channels, group chats, 1:1 chats, and meeting chats.

`teams_download_file` takes a file's `webUrl` from `teams_get_shared_files`, or an attachment's `fileUrl` from `teams_get_assignment`. It downloads through Microsoft Graph using the Teams client's own access, so no extra sign-in is needed. Files stream straight to disk, never overwrite an existing file, and are removed if the download fails part-way. Links and Microsoft Forms aren't files and can't be downloaded.

### Assignments (education tenants only)


| Tool                      | Description                                                                                    |
| ------------------------- | ---------------------------------------------------------------------------------------------- |
| `teams_list_assignments`  | List your assignments across classes (`active`, `completed` or `all`), with due dates, grades and your submission state |
| `teams_get_assignment`    | Get one assignment's full detail, including instructions, attachments and your submission (with your own copies of files) |
| `teams_submission_action` | Turn in, undo turn-in, or mark viewed on your own submission                                   |


Assignments is optional. It only works on education tenants that use Teams Assignments, and its token is requested separately, on demand, so other accounts pay no extra cost. If Assignments isn't available, or its authorisation fails, only these tools return an error: the rest of Teams keeps working, and no browser or re-login is triggered.

Download attachments (Word, PowerPoint and other files) with `teams_download_file`. Microsoft Forms quizzes and links are returned as URLs instead.

### Session


| Tool           | Description                            |
| -------------- | -------------------------------------- |
| `m365_login`   | Trigger manual login (opens browser)   |
| `m365_status`  | Check authentication and session state |




### Search Operators

Both `teams_search` (Teams messages) and `outlook_search_email` (emails) support native operators:

```
from:sarah@company.com     # Messages/emails from person
sent:2026-01-20            # From specific date
sent:>=2026-01-15          # Since date
in:project-alpha           # Messages in channel (Teams only)
subject:"budget"           # By subject (email)
"Rob Smith"                # Find @mentions (name in quotes)
hasattachment:true         # With files
is:unread                  # Unread emails (email only)
NOT from:email@co.com      # Exclude results
```

Combine operators: `from:sarah@co.com sent:>=2026-01-18 hasattachment:true`

**Note:** `@me`, `from:me`, `to:me` do NOT work. Use `teams_get_me` first to get your email/displayName. `sent:today` works, but `sent:lastweek` and `sent:thisweek` do NOT - use explicit dates or omit (results are sorted by recency).

## MCP Resources

The server also exposes passive resources for context discovery:


| Resource URI           | Description            |
| ---------------------- | ---------------------- |
| `teams://me/profile`   | Current user's profile |
| `teams://me/favorites` | Pinned conversations   |
| `teams://status`       | Authentication status  |




## CLI Usage

`msteams` exposes every tool the MCP server does - full parity, same authentication, same session files. Commands, flags and help are generated from the tool definitions, so the CLI never lags behind the server.

The examples use the `msteams` command. If you did not install the checkout globally, replace `msteams` with `node dist/cli.js`.

```bash
# The command list, one line each
msteams
msteams --version

# What one command does, and all of its flags
msteams help send_message
msteams search --help

# Check authentication status
msteams status

# Log in (opens a browser; tries silent SSO first)
msteams login
msteams login --force        # delete all local login data and sign in from scratch

# Search messages
msteams search "meeting notes"
msteams search "project" --from 0 --size 50

# Sidebar sections
msteams get_sections
msteams update_section --action create --name "Projects"
msteams get_sections --section "Projects"
msteams update_section --action add --section "Projects" --conversationId "<chat-or-channel-id>"
msteams search "launch date" --section "Projects"
msteams update_section --action remove --section "Projects" --conversationId "<chat-or-channel-id>"
msteams update_section --action delete --section "<custom-section-id>"

# Search emails
msteams email "from:sarah@company.com"

# Send a message (default: your own self-chat, 48:notes)
msteams send "Hello from Teams MCP!"
msteams send "Message" --to "conversation-id"

# People, contacts, favourites, activity, unread
msteams people "john smith"
msteams favorites
msteams activity
msteams unread

# Machine-readable output, on stdout, for scripts
msteams search "query" --json | jq '.results[0].conversationId'
```

System sections appear in the list with a null item count. Favorites and custom sections support inspection and search. Inspection reports `skippedItems` for entries without a usable conversation ID.

Section searches match conversation IDs, including the parent channel of a thread reply. If some section entries lack a conversation ID, search returns matches from readable entries and reports the number omitted in `skippedItems`. If every entry is unreadable, search returns an error. For sparse matches a page can be empty while `pagination.hasMore` is true. Pass `pagination.nextFrom` to `--from` to continue.

**Command form:** `msteams <command> [value] [--flag value]`.

- **Commands** are the tool names without the `teams_`/`get_` prefix (`search`, `send_message`, `thread`, `meetings`). Any unambiguous abbreviation works, so `send` reaches `send_message`; the full tool name always works too.
- **Flags** are the tool's own parameters, in camelCase (`--conversationId`, `--threadRootId`, `--fromUrl`). A few short aliases exist where they read better: `--to`, `--msg`, `--reply`, `--user`, `--force`. Booleans work bare (`--markRead`) or with a value (`--markRead false`). Unknown flags are rejected with the list of valid ones.
- **The first bare value** goes to the command's main parameter: `msteams search "query"` is `--query "query"`.
- **Output** goes to stdout, diagnostics to stderr, so pipes and redirects behave. Colour and emoji appear only on a terminal, and `NO_COLOR` turns them off.
- **Exit codes:** `0` success, `1` the tool failed, `2` the command was malformed.
- **`--json`** prints the tool's JSON payload, ready for `jq`.

### From a repo clone

If you're working from source, the same CLI is wired to `npm run cli` (runs via `tsx`, no build needed):

```bash
npm run cli                          # command list
npm run cli -- search "your query"
npm run cli -- status
npm run cli -- send "Hi" --to "conversation-id"
```

## Limitations

- **Login required** - Run `m365_login` to authenticate (opens browser)
- **Token expiry** - Tokens expire after ~1 hour; headless refresh is attempted or run `m365_login` again when needed
- **Undocumented APIs** - Uses Microsoft's internal APIs which may change without notice
- **Search limitations** - Full-text search only; thread replies not matching search terms won't appear (but LLM will likely use `teams_get_thread` for full context)
- **Assignments** - Education tenants only. Turn-in and undo turn-in act on your real account; handing in again records a new hand-in date that your teacher sees



## Session Files

Session data is stored in a user config directory:

- **macOS/Linux**: `~/.teams-mcp-server/`
- **Windows**: `%APPDATA%\teams-mcp-server\`

The app encrypts `session-state.json`. A `token-cache.json` left by an older build is no longer read. Treat it and the browser profile (`browser-profile/` or `browser-profile-firefox/`) as sensitive: the browser profile contains sign-in cookies and is not encrypted by the app.

If your session expires, call `m365_login`.

The connector uses one account at a time. If it cannot identify a single account from your saved session, sign in with a dedicated profile using `m365_login` with `forceNew: true` (full mode only). This deletes the saved login and browser profile. Automatic recovery does not replay a request if it cannot verify that the signed-in account stayed the same.

### Optional OS keyring encryption

Set `TEAMS_MCP_KEYRING=true` in your MCP server's `env` or in the shell that runs `msteams`. New sessions use a random key stored in Windows Credential Manager, macOS Keychain, or Linux Secret Service. An existing readable session migrates automatically. Linux requires an available, unlocked Secret Service. The default is unchanged when the flag is unset.

Keep the flag enabled after migration. Do not run older builds against the same profile. A backup of the encrypted file alone cannot restore the session without its matching OS key. See [session recovery](docs/SESSION-DATA-REFERENCE.md#encryption) before switching back.

## Development

Follow [Build the fork](#build-the-fork) to set up your checkout.

Development commands:

```bash
npm run dev          # Run MCP server in dev mode
npm run build        # Compile TypeScript
npm run lint         # Run ESLint
npm test             # Run unit tests
npm run typecheck    # TypeScript type checking
```

See [AGENTS.md](AGENTS.md) for detailed architecture and contribution guidelines.

---

