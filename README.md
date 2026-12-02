# bpc-agentic-ai

Add-ons for Bhutan Power Corporation's **Power Outage Information Management System (POIMS)**, a Google Apps Script
web app. Each add-on is a few files you add to the existing POIMS Apps Script project.

| Folder | Feature | What it does |
|---|---|---|
| `app/dashboard` | Dashboard v2 | Outage analytics page: KPIs, trips by month and division, main causes, worst feeders, repeat faults, SAIFI/SAIDI/MAIFI by division, longest outages and data-quality checks. Read-only. Data is kept in the browser for 10 minutes and refreshed in the background. |
| `app/chat` | Ask POIMS | Chat assistant powered by Claude (Anthropic API). Answers questions about trips, feeders and reliability with 16 read-only tools, draws charts, builds Excel files and PDF/Word reports, forecasts monthly figures, and checks whether trips are categorised correctly. |
| `app/reminder` | Monthly reminder emails | On the 1st of each month, emails each division the previous month's outage records that are not completed or confirmed, and sends the DCSD GM a summary by division. |

No outage data, user data or real sheet IDs are in this repository. The config files hold placeholders (see below).

## Layout

```
app/
  dashboard/  dashV2Config.gs  dashV2Backend.gs  dashV2.html
  chat/       chatConfig.gs    chatTools.gs      chatBackend.gs  chatV2.html
  reminder/   remindersConfig.gs  remindersBackend.gs
```

The `*Config.gs` file in each folder is the only one you edit. Everything else is copied as it is.

## Requirements

The add-ons use these parts of the existing POIMS project:

- `getPage(name)` in `Code.gs` (renders a page by name), and `loadPage(name)` in `index.html`, which inserts the page
  with `renderHTMLWithScripts()` and then calls `init_<name>()`.
- `SS_ID` and `SESSIONS_SHEET` (the login spreadsheet and its `Sessions` tab). Dashboard v2 and Ask POIMS only answer
  signed-in users.
- The POIMS sheets: Overall Tripping Database, MonthWiseCustomer, the Causes list, Feeder and Tripping point Data,
  the Notification Database, and each division's Tripping Database.

Add these to `oauthScopes` in `appsscript.json`:

| Scope | Needed by |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets` | All (POIMS already has it) |
| `https://www.googleapis.com/auth/script.external_request` | Ask POIMS (calls the Claude API) |
| `https://www.googleapis.com/auth/script.send_mail` | Reminder emails |
| `https://www.googleapis.com/auth/script.scriptapp` | Reminder emails (the monthly trigger) |

## Configuration

Replace the placeholders before deploying.

| File | Placeholders |
|---|---|
| `app/dashboard/dashV2Config.gs` | `PROD_OVERALL_SHEET_ID`, `PROD_CUSTOMERS_SHEET_ID` (and the `DEV_` ones for a test copy) |
| `app/chat/chatConfig.gs` | `PROD_OVERALL_SHEET_ID`, `PROD_CUSTOMERS_SHEET_ID`, `PROD_CAUSES_SHEET_ID`, `PROD_FEEDERS_SHEET_ID`, `PROD_NOTICES_SHEET_ID` |
| `app/reminder/remindersConfig.gs` | One `PROD_<DIVISION>_TRIP_SHEET_ID` per division, each ESD office address (`esd-<division>@example.org`), each POI user (`poi-<office>@example.org`), the GM (`dcsd-gm@example.org`) and the test recipients |

Each config has a `*_ENV` setting (`'prod'` or `'dev'`) that picks which set of IDs is used. The account that deploys
the web app needs view access to every sheet listed, and to the division sheets listed in the `DivDatabaseID` tab of
the Overall sheet (Ask POIMS reads them from there).

**Ask POIMS** also needs a Claude API key. Add it in Project Settings > Script properties as `ANTHROPIC_API_KEY`, never
in code. Optional properties: `CLAUDE_MODEL` (default `claude-haiku-5-5`) and `CLAUDE_FALLBACK_MODELS` (default
`claude-sonnet-5-5`). Run `chat_listModels` from the editor to check the key.

**Reminder emails** start in test mode (`REM_TEST_MODE = true`): every email goes to `REM_TEST_RECIPIENTS` only,
with a banner naming the real recipients. Set it to `false` to send to the offices and the GM.

## Install

1. In the Apps Script editor, add each file under the same name (`.gs` as a Script file, `.html` as an HTML file) and
   paste its contents.
2. Fill in the config file as described above.
3. Add the menu links in `index.html`, after the existing Dashboard link:

   ```html
   <a id="link-dashV2" class="w3-button menu-link" onclick="loadPage('dashV2')">
     <i class="fa-solid fa-chart-line"></i>
     <span class="label">Dashboard v2</span>
   </a>
   <a id="link-chatV2" class="w3-button menu-link" onclick="loadPage('chatV2')">
     <i class="fa-solid fa-comments"></i>
     <span class="label">Ask POIMS</span>
   </a>
   ```
4. Deploy a new version of the web app.
5. Reminder emails: run `rem_preview` once from the editor. It asks for the email and trigger permissions and logs what
   each division would receive, without sending. Then run `rem_sendNow` to send (to the test recipients while in test
   mode), and `rem_installTrigger` once, as the script owner, to send on day 1 of each month at 09:00 (Asia/Thimphu).
   `rem_removeTrigger` stops them. Each send is logged in a `ReminderLog` tab of the login spreadsheet.

## How Ask POIMS works

The page sends the conversation to `chat_send`. Claude decides which tools to call; the tools compute every figure on
the Apps Script server and return small summaries, and Claude answers from those only. Each tool opens only the sheet
it needs, and each sheet is cached for 10 minutes. Charts, Excel files and PDF/Word reports are built in the user's
browser, so nothing is written to Drive and no sheet is ever changed.

What is sent to Anthropic: the questions, the instructions, and the tool results (counts, indices, feeder and division
names, dates and causes). It also includes the Detail Remarks of trips when the user asks for a category check, and
the area and reason of published outage notices. User accounts, passwords and contact details are never sent.

**Before production use:** questions and tool results are processed by Anthropic, outside Bhutan. BPC's use requires
approval from OCTO and the Ethical AI Governance Committee.

## Definitions

Dashboard v2 and Ask POIMS use the same definitions:

- Sustained: any outage that is not momentary. Fault trips: Sustained fault trip plus Momentary outage.
- Duration: restore time minus trip time. Durations below zero or over 30 days are left out of hours.
- SAIFI = customer interruptions / customers served. SAIDI = customer-hours / customers served (hours).
  MAIFI = momentary customer interruptions / customers served. Customers served come from the monthly customer table
  for the month at the end of the period (per feeder for feeder-level figures).
