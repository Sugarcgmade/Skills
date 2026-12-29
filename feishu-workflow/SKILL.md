---
name: feishu-workflow
description: >
  Unified Feishu / Lark workflow router built on the official @larksuite/cli
  (github.com/larksuite/cli). Covers calendar & meeting rooms, tasks & tasklists,
  IM & group chats, cloud docs (Docx / Wiki / Mindnote / Markdown), Drive files,
  Base (Bitable), Sheets, Slides, Whiteboards, Mail, Video Meetings & Minutes,
  Contacts, Approvals, Attendance, OKR, Spark (Miaoda) apps, and real-time events.
  Trigger when the user asks to inspect or operate Feishu/Lark resources, mentions
  lark-cli, or provides feishu.cn / larkoffice.com links.
---

# Feishu / Lark Unified Workflow (`lark-cli`)

Lightweight single-entry router for the official Feishu/Lark CLI ([`larksuite/cli`](https://github.com/larksuite/cli)). Instead of installing 25+ separate `lark-*` skills into the agent prompt, this skill loads the exact up-to-date official skill documentation embedded inside the local `lark-cli` binary on demand.

## Prerequisites & Setup

Ensure `lark-cli` is available on `PATH`. If not installed yet:

```bash
# Install or update the official CLI
npx @larksuite/cli@latest install
# Or install globally via npm
npm install -g @larksuite/cli

# First-time setup (interactive browser authorization)
lark-cli config init
lark-cli auth login --recommend
lark-cli auth status
```

## Standard Execution Loop

1. **Read the embedded module doc before running commands** (stays strictly in sync with the installed `lark-cli` version — never guess flags):
   ```bash
   lark-cli skills read lark-<module>
   # Read nested reference files when instructed:
   lark-cli skills read lark-<module> references/<file>.md
   # List all embedded modules:
   lark-cli skills list
   ```
   Combine with `lark-cli <domain> --help` when verifying subcommand options.
2. **Select the right identity and check auth state**:
   - Use `--as user` for the user's personal resources (calendar, tasks, docs, drive, mail, chats) and follow the user's local time zone unless specified otherwise. Use `--as bot` only when app/bot-scoped operations are intended.
   - If authentication is missing, expired, or returns `missing_scopes`, inspect `lark-cli auth status`, read `lark-cli skills read lark-shared`, and request only the required domain scopes (e.g., `lark-cli auth login --domain ...` or `--recommend`).
   - Whenever a command outputs `verification_url`, `verification_uri_complete`, or `console_url`, forward the URL **verbatim** (no re-encoding or query edits) together with a QR code generated via `lark-cli auth qrcode`. Never ask for app secrets or verification codes in chat.
3. **Follow the JSON output contract and verify results**:
   - Under the default `--format json`, check **`ok == true`** (or exit code `0`) for success — **do not check `code == 0`**.
   - After creating or updating items, verify the returned object and report key details and links.

## Safety & High-Risk Guardrails (from `lark-shared`)

- **Never expose credentials**: never print `appSecret`, `accessToken`, or raw tokens in terminal output or chat replies.
- **Confirm before external/destructive writes**: clarify ambiguous times/recipients and require explicit user intent before sending messages, inviting attendees, deleting resources, or changing permissions. Prefer `--dry-run` when supported.
- **Exit code `10` is a confirmation gate (`risk: "high-risk-write"`), not a failure**: stop immediately, show the user `action`, `risk`, and key parameters, and only retry by appending the confirmation flag indicated in `hint` after explicit user approval. Never bypass silently.
- **Relative paths only**: `--file`, `--output`, `--output-dir`, and `@file` only accept relative paths under the current working directory (absolute paths fail with `unsafe file path`). Pass large JSON payloads via `stdin` when possible.

## Embedded Official Modules (`lark-cli skills read <name>`)

| Domain / Task | Embedded Skill | CLI Help |
| :--- | :--- | :--- |
| Auth, identity (`user`/`bot`), scopes, output contract, exit-10 gate | `lark-shared` | `lark-cli auth --help` |
| Calendar events, free/busy lookup, meeting rooms | `lark-calendar` | `lark-cli calendar --help` |
| Tasks, tasklists, subtasks, reminders | `lark-task` | `lark-cli task --help` |
| IM messages, group chats, search, media/attachments | `lark-im` | `lark-cli im --help` |
| Cloud Docs (Docx / Wiki content, Mindnotes) | `lark-doc` | `lark-cli docs --help` |
| Native Markdown files in Drive (read/write/patch) | `lark-markdown` | `lark-cli markdown --help` |
| Drive file upload/download, permissions, comments | `lark-drive` | `lark-cli drive --help` |
| Wiki spaces, nodes, and documents | `lark-wiki` | `lark-cli wiki --help` |
| Base / Bitable tables, fields, views, dashboards, BaseApp | `lark-base` | `lark-cli base --help` |
| Spreadsheets (read/write/append/export) | `lark-sheets` | `lark-cli sheets --help` |
| Presentations / Slides | `lark-slides` | `lark-cli slides --help` |
| Whiteboards & diagram DSL rendering | `lark-whiteboard` | `lark-cli whiteboard --help` |
| Mail (search, read, send, drafts, rules) | `lark-mail` | `lark-cli mail --help` |
| Video meetings, transcripts, and Minutes | `lark-meeting` | `lark-cli vc --help` / `minutes --help` |
| Notes | `lark-note` | `lark-cli skills read lark-note` |
| Directory contacts, `open_id` resolution, bot search | `lark-contact` | `lark-cli contact --help` |
| Approvals (tasks, instances, submissions) | `lark-approval` | `lark-cli approval --help` |
| Attendance records | `lark-attendance` | `lark-cli attendance --help` |
| OKR tracking and updates | `lark-okr` | `lark-cli okr --help` |
| Spark (Miaoda) full-stack apps & hosting | `lark-apps` | `lark-cli apps --help` |
| Real-time WebSocket event subscriptions | `lark-event` | `lark-cli event --help` |
| OpenAPI discovery / custom Feishu skill builder | `lark-openapi-explorer` / `lark-skill-maker` | `lark-cli skills read <name>` |
| Workflow templates (meeting summary / standup report) | `lark-workflow-meeting-summary` / `lark-workflow-standup-report` | `lark-cli skills read <name>` |

## Upgrading

Upgrade `@larksuite/cli` whenever new domains or flags ship upstream; embedded `lark-cli skills list/read` docs automatically stay aligned with the installed CLI version.
