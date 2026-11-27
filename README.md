# IT support dashboard on Google Apps Script

A single-user web app for day-to-day IT support work in a small or mid-sized
company. Tickets, Gmail, Slack, Jira Service Management, hardware inventory,
equipment loans, renewals, employee onboarding/offboarding, how-to guides and
statistics are all in one place.

It runs on **Google Apps Script** as a web app, so there is no server, database
or hosting to maintain. The data stays in the Google Sheets, Drive, Gmail and
Calendar of the account that deploys it.

**[Live demo with fake data](https://leosuarrzz.github.io/it-support-dashboard/demo/)**
(it runs fully in the browser against a mocked API and connects to nothing).

![Home](docs/01-inicio.png)

> I built this for the IT support team of a financial services firm, where I
> use it every day. This repository is a sanitized copy: company names,
> spreadsheet and folder IDs, Slack channels, internal systems and people have
> been replaced with generic values, and every name in the demo is made up.
>
> The interface, the code comments and most identifiers are in Spanish
> (Rioplatense), because that is the language of the team that uses it.

## Why

Support requests arrived through every channel at once: mail, Slack, Jira
and people walking up to the desk. Each one ended up as a row in a shared
spreadsheet. Checking what was pending, answering, logging the ticket and
updating the inventory meant jumping between six tabs. This app puts all of
that in one screen. A mail or Slack message can become a ticket with one
click, and the ticket is classified and attributed to the right person and
department automatically.

## Features

| Section | What it does |
|---|---|
| **Home** | Oldest pending tickets, tickets this month, unread mail, and a notification feed for Gmail, Slack and internal announcements. |
| **Tickets** | Reads and writes the ticket spreadsheet. Each request is classified by category with keyword rules, and the requester's department is resolved from a people directory. |
| **Messages** | A full Gmail client (read, reply, forward, attachments, drafts, labels, templates) and a Slack client (channels, DMs, threads, images, voice notes, reactions, mentions). Any mail or message can be turned into a ticket. |
| **Jira ticket** | A guided form that creates Jira Service Management requests, with request types translated and shown with icons. |
| **Statistics** | Charts by month, category, company, department and person, compared with the previous year. Clicking a bar opens those tickets. |
| **Inventory and loans** | Material stock with incoming and outgoing movements, assigned equipment, and loans with due dates. |
| **Renewals and licenses** | Domains, certificates, warranties and subscriptions, with warnings before they expire. |
| **Onboarding and offboarding** | Checklists generated from the HR intake form. |
| **How-to guides** | Searches the IT guide and the Drive folder of guides, and suggests the most relevant fix from the text of a ticket. |
| **Calendar and announcements** | Personal and company calendars, and announcements for the whole company. |

| | |
|---|---|
| ![Gmail](docs/03-gmail.png) | ![Slack](docs/04-slack.png) |
| ![Statistics](docs/05-estadisticas.png) | ![Inventory](docs/06-inventario.png) |

## Architecture

```mermaid
flowchart LR
    B(["Browser<br/>Index.html"]) -->|google.script.run| S["Code.gs<br/>Apps Script web app"]
    S --> SH[(Google Sheets<br/>tickets · inventory ·<br/>people · history)]
    S --> GM[Gmail]
    S --> DR[Drive and Docs<br/>how-to guides]
    S --> CA[Calendar]
    S -->|UrlFetchApp + user token| SL[Slack Web API]
    S -->|UrlFetchApp + API token| JI[Jira Service Management]
    P[(Script and User<br/>Properties)] -. tokens and settings .- S
```

- **Backend:** `apps-script/Code.gs`, plain Apps Script functions that the
  browser calls through `google.script.run`. It uses SpreadsheetApp, GmailApp
  (plus the advanced Gmail service for raw messages), DriveApp, DocumentApp,
  CalendarApp, CacheService and LockService. Slack and Jira are reached with
  `UrlFetchApp`.
- **Frontend:** `apps-script/Index.html`, a single file of HTML, CSS and
  vanilla JavaScript with no framework and no build step. It has an
  Apple-style glass design, light and dark themes, animations that respect
  `prefers-reduced-motion`, keyboard shortcuts and a global search (Ctrl K).
- **Live updates:** every 10 seconds, while the tab is visible, the app asks
  the server whether anything changed. Gmail answers with a single history id
  and Slack with the latest message of each conversation. The full data is
  only fetched when something changed. The view is then redrawn without
  losing the text being typed, the cursor or the scroll position.
- **Writes are safe:** spreadsheet writes run under `LockService`, and every
  change is logged to a history sheet.

## Security

The data handled by this app is sensitive, so:

- The web app is deployed with **"Execute as: me"** and **"Who has access:
  only myself"**. On top of that, every server call checks the user's email
  against the `ALLOWED_EMAILS` property.
- **Slack and Jira tokens are never in the code.** They are pasted in the
  Settings screen, stored in Script Properties and never sent back to the
  browser.
- Every string sent to the browser goes through `enmascarar_()`, which masks
  passwords typed in free text (for example `clave: ...`) and Slack tokens.
- Spreadsheet columns with names like "password" or "key" are never read.
- Mail HTML is rendered inside a sandboxed `iframe` with scripts disabled and
  a strict Content Security Policy.
- The Slack app only asks for the user scopes it actually uses (see below),
  and no admin scopes.

## Setup

1. Create a project at [script.google.com](https://script.google.com) and
   copy `Code.gs`, `Index.html` and `appsscript.json` into it. To see
   `appsscript.json`, turn on "Show appsscript.json manifest file" in the
   project settings.
2. In `Code.gs`, fill in `CONFIG` with the IDs of your spreadsheets and
   folders (the `PEGAR_ID_...` placeholders), your company names and the
   default Slack channels. The ID is the long part of each Drive file's URL.
3. In **Project settings → Script properties**, add `ALLOWED_EMAILS` with your
   email address.
4. **Deploy → New deployment → Web app**, with "Execute as: me" and access
   "only myself". Approve the permissions Google asks for.
5. Open the web app URL and, under **Ajustes** (Settings), connect Slack and
   Jira if you use them.

### Slack (optional)

Create an internal app at [api.slack.com/apps](https://api.slack.com/apps)
and add these **User Token Scopes** under *OAuth & Permissions*:

`channels:history` `channels:read` `channels:write` `groups:history`
`groups:read` `groups:write` `im:history` `im:read` `im:write`
`mpim:history` `mpim:read` `mpim:write` `chat:write` `files:read`
`files:write` `reactions:write` `search:read` `users:read`

Install it in your workspace and paste the *User OAuth Token* (`xoxp-…`) in
Ajustes.

### Jira Service Management (optional)

Create an API token at
[id.atlassian.com → Security → API tokens](https://id.atlassian.com/manage-profile/security/api-tokens)
and paste it in Ajustes together with your email and your site URL
(`https://yourcompany.atlassian.net`).

## Demo

`demo/index.html` is the same interface with the server replaced by a mocked
API and generated data. You can create tickets, reply to mail and send Slack
messages, and nothing leaves the browser. It is also the page published on
GitHub Pages.

## Project structure

```
.
├── apps-script/
│   ├── Code.gs           # Backend: Sheets, Gmail, Drive, Calendar, Slack and Jira
│   ├── Index.html        # The whole frontend: HTML, CSS and JavaScript
│   └── appsscript.json   # Manifest: OAuth scopes and web app settings
├── demo/
│   └── index.html        # Offline demo with a mocked API and fake data
├── docs/                 # Screenshots
└── index.html            # Redirects the GitHub Pages root to the demo
```

## Stack

- Google Apps Script (V8), Google Workspace services
- Vanilla JavaScript, HTML and CSS
- Slack Web API, Jira Service Management REST API, Gmail API
