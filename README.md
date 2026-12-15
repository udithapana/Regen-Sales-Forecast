# Regen Sales Forecast — Inquiries & Forecast Tracker

Web app for Regen Renewables (Pvt) Ltd. Each sales executive keeps their own inquiries and deals up to date: stage, probability, expected close and next action. The **Sales Lead** sees every deal and the whole team's dashboard. They can change or re-assign any deal and manage the team.

It is built the same way as Regen360° (Regen-Hotline): GitHub Pages + Google Sheet / Apps Script, name + PIN sign-in, and Firebase phone notifications. Each deal already has a **Hotline Ref** column and a **Hotline** lead source, so the two apps can be linked later.

Developed by K U S Panagoda.

## Files
| File | Where it goes |
|---|---|
| `index.html`, `manifest.json`, `sw.js`, `regen-logo.png`, `icon-*.png`, `apple-touch-icon.png`, `badge-96.png` | GitHub repo **Regen-Sales-Forecast** → `https://udithapana.github.io/Regen-Sales-Forecast/` |
| `Code.gs` | Apps Script of the Google Sheet (not used by GitHub Pages; kept here as a backup copy) |
| `Regen-Sales-Forecast-Data.xlsx` | **Do not upload to GitHub.** It has staff PINs and customer data. Upload it to Google Drive only. |

## What is in the data file
- **Opportunities**: the 126 deals from Anjana's and Kavish's trackers in one list. Columns A–W are the same as the old "Forecast Tracker"; contact, lead source, hotline ref, remarks and other columns follow.
  - New running IDs **OPP-0001 … OPP-0126**, because both sheets started at OPP-0001. The old ID is kept in **Imported From** (e.g. `Kavish sheet OPP-0015`).
  - Text dates were changed to real dates: "December" → 31 Dec 2026, "January"–"April" → end of that month in 2027, "Q2 2027" → 30 Jun 2027, and "30/01/2027" → 30 Jan 2027. The original text is kept in **Imported From**. "Pending", "Already", "-" and "?" were left blank.
  - Probability is stored as a percentage (75 = 75 %). Amounts of 0 or "?" were left blank, so those deals show **UPDATE REQUIRED** until an amount is entered.
- **Summary**: live formulas showing pipeline / weighted / won by sales executive and the next 12 forecast months.
- **Staff**: Dharshana (Sales Lead, PIN 6905), Anjana Madushanka, Kaweesh Weerasinghe and Harsha Perera (Sales Executives). Manjula Priyadarshani is listed but switched off.
- **Lists**: products, categories, stages with their default probability, statuses, lead sources, lost reasons. Edit them here and the app follows.
- **Settings**: "Not updated after (days)" = 7, morning summary hour = 8, and the weekly update day = Monday.

## Setup (about 20 minutes)

### 1. Google Sheet
1. Upload `Regen-Sales-Forecast-Data.xlsx` to Google Drive (the same account as the Hotline server is fine) → open it → **File → Save as Google Sheets**. Work in the new Google Sheet from now on.
2. **Extensions → Apps Script**. Delete the sample code, paste all of `Code.gs`, and click **Save**.
3. Select **setup** in the function list and click **Run**. Allow the permissions it asks for (Sheets, email, external requests, triggers).
   The log lists everyone's PIN. Dharshana keeps 6905; the others get new PINs.
4. **Deploy → New deployment → Web app**. Set Execute as **Me** and Who has access **Anyone**, then click **Deploy**. Copy the `/exec` URL.

### 2. GitHub Pages
1. Create a repo **Regen-Sales-Forecast** under `udithapana`. Upload the app files listed above.
2. In `index.html`, find `API_URL_DEFAULT` and paste the `/exec` URL between the quotes. Commit the change.
3. Go to **Settings → Pages**, set Source to **Deploy from a branch**, select **main / root**, and click **Save**.

### 3. Phone notifications (Firebase — about 10 minutes, once)
Use the **same Firebase project as Design Jobs / Regen360°**, but give this app **its own Web app** inside that project. All the apps run on udithapana.github.io, and a shared Web app config would make each app delete the others' phone tokens.

1. Open **https://console.firebase.google.com** → the Design Jobs project → **+ Add app** → **Web** `</>`.
   Nickname: `Regen Sales Forecast`. Leave Firebase Hosting unticked → **Register app** → copy the `firebaseConfig = { … }` part.
2. In this Apps Script, open **Project Settings → Script properties** and add:

| Property | Value |
|---|---|
| `FCM_CONFIG` | the **Regen Sales Forecast** `firebaseConfig` from step 1 |
| `FCM_VAPID` | copy the same value from the Hotline / Design Jobs script properties |
| `FCM_SERVICE_ACCOUNT` | copy the same value from the Hotline / Design Jobs script properties |

3. Run **pushStatus**. The log should say `Phone notifications set up: YES` and `Google sign-in for notifications: OK`.
4. **Deploy → Manage deployments → ✏ Edit → Version: New version → Deploy**.

> The service account JSON is a password for sending notifications. Never put it in GitHub.

Each person: open the installed **Regen Sales** app → **🔔** → **Turn on notifications** → **Allow** → **Send me a test**.

### 4. People
- Add email addresses in the **Staff** tab so the summaries and assignment emails reach people.
- The Sales Lead can add people, reset PINs and switch people off from the app's **Team** tab. You can also edit the Staff tab directly: leave PIN blank and run `setup` again to fill it.
- Roles: **Sales Lead** (sees and controls everything), **Sales Executive** (own deals), **Management** (sees everything, can comment, can't change deals).
- A person's name must match the **Sales Executive** column of their deals. If you rename someone in Staff, rename them in Opportunities too.

## Who sees what
| | Sales Lead (Dharshana) | Sales Executive | Management |
|---|---|---|---|
| Dashboard | Whole team + each person's own dashboard | Own deals | Whole team + each person |
| Deals | All, can change any, re-assign, delete | Own deals; can add new ones | All, comment only |
| Team tab | Add / edit / reset PIN | — | — |
| Duplicate warning | Yes | Yes. They see only the name, owner and status of other people's deals with a similar customer name | — |

## Rules built in
- **Pipeline** = Open + Committed deals. **Weighted forecast** = Forecast amount × Probability. On Hold, Won and Lost deals are not in the pipeline.
- **FORECAST READY / UPDATE REQUIRED**: same rule as the old Dashboard tab. A deal needs the sales executive, forecast amount, stage, probability and expected close.
- **Flags**: ACTION OVERDUE (next action date passed) · CLOSE DATE PASSED · NO NEXT ACTION · NOT UPDATED (Open / Committed deal not touched for 7 days).
- Choosing a **stage** fills in its default probability (from the Lists tab) and suggests the status: Lost → Lost, On Hold → On Hold, PO Received or later → Won.
- **Weekly update**: each deal has a quick update box. Use **✓ Reviewed, no change** when nothing has changed, so the deal is not flagged NOT UPDATED.
- **History**: every change, comment and re-assignment is kept in the **Log** tab and shown on the deal. A deleted deal is copied into the Log first, and its number is never used again.
- The hourly trigger keeps Weighted Forecast, Forecast Month, Data Quality and Follow-up Flag correct, including after edits made directly in the sheet.

## Who is notified
| What happens | Phone notification | Email |
|---|---|---|
| Sales Lead adds a deal for someone or moves a deal to them | That person | That person |
| Sales Lead or Management changes or comments on a deal | The deal's sales executive | — |
| A sales executive adds a new inquiry | Sales Lead | — |
| Deal becomes Won / Lost / Committed | Sales Lead | Sales Lead (Won only) |
| 8 am (not Sunday) | Each person: actions due today, overdue, deals to update · Sales Lead: team summary | Sales Lead: team summary |
| Weekly update day (Monday) 8 am | — | Each sales executive: list of deals to update · Management: weekly summary |

## Storage rules (shared udithapana.github.io origin)
- localStorage keys start with `rsf_`, and only those keys are ever removed.
- The service worker scope is `./`. Its caches start with `regen-sales-forecast-`, and only those caches are ever deleted.
- In the manifest, `"id": "/Regen-Sales-Forecast/"` and `"scope": "./"`. The maskable icons are separate files with the logo inside the safe zone.

## Linking to Regen360° later
Deals already have **Hotline Ref** and the **Hotline** lead source. The next step is a "Send to Sales" button on hotline sales jobs. It would create the deal here and write the OPP number back into the hotline job's **Sales Pipeline Ref**.

© Regen Renewables (Pvt) Ltd. All rights reserved. Confidential — for internal use of Regen Renewables (Pvt) Ltd. only.
