# Apps Script backend — `Code.gs`

Complete backend for the dashboard. It replaces the existing script entirely:
every endpoint `index.html` calls is implemented here, plus the per-user report
access added in this branch.

I could not deploy this for you — `script.google.com` is blocked from this
environment and the script lives in Google Apps Script, not in this repo. The
steps below take about five minutes.

## Install

1. Open the workbook → **Extensions → Apps Script**.
2. **Back up the current script first**: select all in `Code.gs`, copy it into a
   scratch file. You will want it if a column mapping needs comparing.
3. Replace the contents of `Code.gs` with this file. Save.
4. Check the top of the file:
   - **`CONFIG.SPREADSHEET_ID`** — the id from the workbook URL
     (`docs.google.com/spreadsheets/d/<THIS PART>/edit`). Required whenever the
     script is **standalone**; only a script opened from the sheet's own
     *Extensions → Apps Script* can leave it blank. Getting this wrong gives
     `TypeError: Cannot read properties of null (reading 'getSheets')`.
   - `CONFIG.API_KEY` must equal `SHEET_API_KEY` in `index.html`
     (currently `X9aPq7LmT4zWv2Rb`).
   - `GAMES` — one entry per game. `spreadsheetId: ''` falls back to
     `CONFIG.SPREADSHEET_ID`; set it per game only if a game lives in its own file.
5. Run **`diagnose`** from the editor (pick it in the function dropdown → Run).
   Grant the permissions it asks for, then open **Execution log**. It prints
   every tab in the workbook and, for each dataset, which tab it resolved to and
   any columns it could not find. Fix the `SOURCES` mapping until this is clean —
   it saves you debugging through the dashboard.
6. Run **`setupSectionsColumn`** once. It adds the `Sections` column to
   `DashUsers` and backfills every existing row with `*`, so nobody loses access.
7. **Deploy → Manage deployments → edit the existing deployment → Version: New
   version → Deploy.** Keep *Execute as: Me* and *Who has access: Anyone*.

Editing the existing deployment keeps the `/exec` URL, so `index.html` needs no
change. Creating a *new* deployment gives a new URL and you would have to update
`SHEET_API_URL`.

## Verify

Open the dashboard and sign in. Then, as a check of the restriction:

1. User Management → click a non-admin user's **Reports** chip.
2. Tick one report, Save.
3. Sign in as that user — they should see exactly that one report, and it should
   open directly instead of a blank Overview.

Open the browser Network tab on their session: the data response should carry
only that report's arrays, with the rest empty. That is the server-side filter
doing its job.

## How it is wired

| Dataset | Reads from (first tab that exists wins) |
|---|---|
| `daily` | `Executive_KPIs`, else `Daily Metrics` |
| `retention` | `Executive_KPIs` (D1/D7/D14), else `Retention` (D1–D7) |
| `ftue` | `Tutorial FTUE`, else `FTUE Funnel` |
| `shopLevels` / `dayCounts` | `ShopLevel DayCount`, split on `Metric_Type` |
| `crash` / `anr` | `Stability_And` + `IOS_Stability`, merged into `daily` by date |
| `rating` | `Ratings` |
| `feedback` | `Team Feedback` |
| `sections` | `Config` |
| `economy`, `events`, `liveops`, `thresholds` | tabs of the same name, optional |

To point a dataset somewhere else, edit its entry in `SOURCES` — add a tab name
and the column aliases. Nothing else in the file needs touching.

Three workbook quirks are handled in code, so you do not have to clean the sheet:

- **Fractions.** `D1_Retention` is `0.2784` and `Crash Rate` is `0.0016`. Fields
  typed `pct` are scaled to `27.84` and `0.16`. Values above 1 are left alone, so
  a tab that already stores whole percentages still reads correctly.
- **Header drift.** Matching is trimmed, case-insensitive and
  punctuation-insensitive, so `" Date"` (leading space), `Step Id` vs `Step_ID`
  and `ANR%` all resolve.
- **Platform naming.** `Android: Supermarket`, `My Supermarket Simulator 3D®
  (iOS)`, `PS_Android_…`, bundle ids and plain `android` all collapse to
  `android` / `ios`.

## Platforms

Pass `&platform=android` or `&platform=ios` to get one platform. The default is
`all`, which blends them: counts are summed, and rates are weighted by audience
size — cohort metrics (retention, D0 playtime, FTUE) by cohort size, everything
else by DAU. A flat average would let iOS, at roughly a sixth of Android's
audience, swing the blended number well past its real share.

`index.html` does not send `platform` yet, so it gets the blended view. When the
Android/iOS toggle is added, it only needs to append that one parameter.

## Maintenance functions

Run these from the editor, not the web app:

| Function | Does |
|---|---|
| `diagnose()` | Reports which tabs and columns resolved. Run after any sheet change. |
| `setupSectionsColumn()` | Adds + backfills the `Sections` column. Safe to re-run. |
| `hashPassword('plain')` | Prints the SHA-256 hex the sheet expects, for seeding a user by hand. |
| `clearDataCache()` | Drops cached payloads; next load reads the sheet. |
| `clearAllSessions()` | Signs everyone out. Use on a suspected token leak. |

## Security

`CONFIG.REQUIRE_TOKEN_FOR_DATA` is `true`, so data calls need a valid login
token. This matters: `SHEET_API_URL` and `SHEET_API_KEY` are plain text in
`index.html`, so anyone who can load the page has the key. The token is the only
real credential.

`CONFIG.ENFORCE_SECTION_ACCESS` is `true`, so the per-user grant is applied to
the payload itself, not just the sidebar. Without it a restricted user could read
any report by calling the API directly.

Two limits worth knowing:

- Several reports share the `daily` dataset, so granting any one of Growth,
  Playtime, Mechanics or Stability returns the whole `daily` row set. Splitting
  that further needs column-level filtering — say the word if it matters.
- Passwords are SHA-256 with no salt, hashed in the browser. That is unchanged
  from the current setup and is weak against a stolen sheet, since identical
  passwords produce identical hashes and common ones fall to a rainbow table. A
  per-user salt would be a contained change to `login`, `addUser` and
  `hashPassword` whenever you want it.

If you set `REQUIRE_TOKEN_FOR_DATA` to `false` to debug, remember to set it back.
