# outlook-cli

Send and read email through **Outlook Web** by driving a real browser with
[`playwright-cli`](https://www.npmjs.com/package/@playwright/cli) — no
Microsoft Graph app registration, no OAuth client, no credentials stored
beyond your own browser session.

Two modes:

| Mode                    | How it authenticates                                                                  | Use when                                |
| ----------------------- | ------------------------------------------------------------------------------------- | --------------------------------------- |
| **Headless** (default)  | Launches an invisible browser with a **previously saved auth state** (`node auth.js`) | Normal operation, cron jobs, automation |
| **Headed** (`--headed`) | Attaches to your **real, running Chrome** via the Playwright browser extension        | Debugging, or when you want to watch    |

## Files

```
send.js    Send an email (verified delivery)
inbox.js   Read the last N inbox conversations
search.js  Search messages via the Outlook search box
read.js    Retrieve the full text of a message by id
auth.js    Capture auth state from your real Chrome (enables headless mode)
lib.js     Shared playwright-cli plumbing
.env       PLAYWRIGHT_MCP_EXTENSION_TOKEN (secret — gitignored)
.auth-state.json  Saved session cookies/localStorage (secret — gitignored)
```

Zero npm dependencies — every script shells out to the globally installed
`playwright-cli`.

## Prerequisites

1. **Node.js ≥ 18** and **playwright-cli** installed globally
   (`npm i -g @playwright/cli`).
2. **Chrome** with the **Playwright MCP browser extension** installed, logged
   in to Outlook at <https://outlook.cloud.microsoft/mail/>.
3. A `.env` file with the extension token:

   ```
   PLAYWRIGHT_MCP_EXTENSION_TOKEN=<your-token>
   ```

## Usage

### Send an email

```bash
# Headless by default (after `node auth.js`)
node send.js --to 'someone@example.com' --subject 'Hi' --body 'Hello there'

# Positional args also work
node send.js someone@example.com 'Hi' 'Hello there'

# Long / multi-line bodies from a file
node send.js --to recipient@example.com --subject 'Report' --body-file report.txt

# Strongest verification: also confirm the message lands in Sent Items
node send.js --to recipient@example.com --subject S --body B --sent-check

# Headed: drive your real Chrome instead
node send.js --to recipient@example.com --subject S --body B --headed --sent-check
```

Exit code `0` means the email was **actually sent** — the script verifies the
compose window closed (and optionally that the message appears in Sent
Items). It fails loudly otherwise; it never prints success on a failed send.

### Read the inbox

```bash
node inbox.js            # last 10 conversations
node inbox.js 20         # last N (auto-scrolls the virtualized list)
node inbox.js 5 --json   # machine-readable output (includes the stable "id")
node inbox.js 5 --ids    # plain output + the id of each conversation
node inbox.js 5 --headed # drive your real Chrome instead of headless
```

Per conversation you get: full date, sender name **and** address, subject,
preview (first lines), attachments (📎), unread flag (🔵).

```json
{
  "from": "Example Sender",
  "email": "sender@example.com",
  "subject": "Demo agenda",
  "date": "Mon 1/1/2024 9:00 AM",
  "preview": "Here is the agenda for the demo.",
  "attachments": ["demo-agenda.docx"],
  "unread": false
}
```

Note: rows are **conversations** when Outlook's conversation grouping is on
(exactly what the web UI shows).

### Search messages

Uses the same search box as the Outlook web UI (all folders, ranked
"Top results"):

```bash
node search.js agenda            # top 10 results
node search.js "demo agenda" --n 20        # more results (auto-scrolls)
node search.js agenda --json     # machine-readable
node search.js agenda --ids      # include conversation ids (for read.js)
```

Same fields as `inbox.js`, plus a **folder tag** per result (`[Inbox]`,
`[Sent Items]`…) so you know where each hit lives — pass that folder to
`read.js --folder` when fetching the full text. Any query syntax the web UI
accepts works (it _is_ the web UI's search).

### Read a full message

The `[1]`, `[2]`… ordinals in the plain listing are ephemeral — to fetch a
whole message you need its stable conversation **id** (the row's
`data-convid`), from `inbox.js --json` or `inbox.js --ids`:

```bash
node inbox.js 5 --ids                 # grab an id
node read.js '<conversation-id>'         # print subject/from/date + full body
node read.js '<conversation-id>' --json  # machine-readable
node read.js '<conversation-id>' --folder 'Sent Items'   # message lives in another folder
node read.js '<conversation-id>' --headed                # drive your real Chrome
```

`read.js` opens the folder, scrolls the virtualized list until the row
appears, clicks it, and extracts the expanded message(s) from the reading
pane (`div[role=document][aria-label="Message body"]`). Long conversations
with several expanded messages print each one.

> ⚠️ Clicking the row **marks the conversation as read** — the same side
> effect as opening it in Outlook yourself.

### Headless mode (the default)

```bash
node auth.js   # one-time (and again whenever the session expires)
```

`auth.js` attaches to your real Chrome, verifies the Outlook session, and
saves cookies + localStorage to `.auth-state.json`. All other commands then
run headless by default, loading that file. Microsoft session cookies last
days-to-weeks; when runs start failing with _"not logged in"_, re-run
`node auth.js`.

## How it works (and why it's built this way)

These constraints were discovered the hard way — they're encoded in `lib.js`:

- **`--s=chrome` is mandatory after `attach --extension=chrome`.** The attach
  creates a _named_ session; commands without the flag silently launch a
  fresh cookie-less temp browser where Outlook shows a login page.
- **`goto`, never `open`** in the attached session — `open` also launches a
  fresh temp browser. In headless mode it's the opposite: `open` (headless by
  default) + `state-load`.
- **Outlook's page console is noisy** ("Console: 21 errors") — step failures
  are detected by real error signatures only, never by the word "error".
- **In-app navigation beats URLs inside Outlook**: `goto` to another folder
  triggers a `beforeunload` modal that blocks everything. The scripts click
  folder tree items instead and auto-dismiss modals.
- **The message list is virtualized** (~6 rows in the DOM out of thousands):
  `inbox.js` extracts rows with an in-page `eval` (sender = leaf span whose
  `title` is an email address; date = leaf with a full timestamp `title`;
  preview = longest remaining leaf span; obfuscated CSS classes are never
  used), then scrolls the `overflow-y: auto` ancestor and dedupes by
  `data-convid`.
- **CLI output wraps long lines mid-word** — all snapshot/result matching is
  whitespace-insensitive and `eval` results are rejoined before JSON parsing.

## Troubleshooting

| Symptom                               | Fix                                                                       |
| ------------------------------------- | ------------------------------------------------------------------------- |
| `not logged in to Outlook` (headed)   | Sign in inside the Chrome window the extension controls, retry            |
| `not logged in to Outlook` (headless) | Re-run `node auth.js` — saved session expired                             |
| `attach to Chrome` fails              | Chrome not running, or extension/token missing — check `.env`             |
| Sent check fails right after sending  | Transient — Sent Items can lag; the script already retries + reloads once |

## Security

`.env` (extension token) and `.auth-state.json` (live session cookies) are
credentials. Both are gitignored — never commit or share them.
