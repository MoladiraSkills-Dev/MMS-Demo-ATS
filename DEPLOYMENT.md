# MMS Headcount, Attrition & House List — Deployment Guide

## Architecture

- **Frontend:** `index.html` + `styles.css` + `app.js` → GitHub Pages (static).
- **Backend:** `Code.gs` → Google Apps Script Web App bound to a Google Sheet.
- **Database:** Google Sheets workbook with 7 tabs (`Active_Roster`, `Exits_Log`, `Attrition_2027`, `Settings_Clients`, `Settings_Recruiters`, `Admin_Users`, `Audit_Log`).

---

## 1. Create the Google Sheet

1. Go to https://sheets.google.com and create a new blank spreadsheet (e.g. "MMS HR Database").
2. Keep it open — you'll attach the script to it in the next step.

## 2. Deploy the Apps Script backend

1. In the Sheet: **Extensions → Apps Script**.
2. Delete the default `Code.gs` contents and paste the full contents of `Code.gs` from this repo.
3. Save (Ctrl+S).
4. In the editor toolbar, run the function **`setupDatabase()`** once. Grant the requested permissions.
   - This creates all 7 tabs, header rows, the 12 monthly rows for 2027, seeds default settings, and creates a default admin login: username `admin`, password `admin123`.
5. **Set admin credentials:** either use the **Admin Users** card in the app's Settings view (recommended), or run in the Apps Script editor:
   ```javascript
   setupAdminPassword('YourStrongPassword')      // resets 'admin'
   setupAdminPassword('TheirPassword', 'jane')   // creates/resets user 'jane'
   ```
   Passwords are stored salted + SHA-256 hashed in the `Admin_Users` sheet tab — never plaintext.
6. **Deploy → New deployment → Web app:**
   - Description: `MMS API`
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click **Deploy** and copy the **Web app URL** (ends in `/exec`).

## 3. Configure Script Properties

In Apps Script: **Project Settings (gear icon) → Script Properties → Add script property**:

| Property | Value |
|---|---|
| `ALERT_RECIPIENTS` | Comma-separated admin emails for the daily expiry digest, e.g. `hr@mms.co.za,ops@mms.co.za`. |

> Admin credentials are **not** stored in script properties — they live in the `Admin_Users` sheet tab (salted SHA-256 hashes). No `ADMIN_PASSWORD_HASH`/`ADMIN_SALT` properties are needed.

## 4. Install the daily expiry trigger

In the Apps Script editor, run **`installDailyTrigger()`** once. This creates a time-driven trigger for `sendContractExpiryDigest()` at ~07:30 SAST daily. To remove it, delete the trigger under **Triggers** (clock icon).

## 5. Wire up the frontend

1. Open `app.js` and replace:
   ```javascript
   const API_URL = 'PASTE_APPS_SCRIPT_WEB_APP_URL_HERE';
   ```
   with your deployed Web App URL.

## 6. Publish to GitHub Pages

1. Push this repo to GitHub (or create a new repo and upload the 4 files + `DEPLOYMENT.md`).
2. In the repo: **Settings → Pages → Source: Deploy from a branch → `main` / `(root)` → Save**.
3. Wait ~1 minute, then visit `https://<username>.github.io/<repo>/`.
4. Sign in with the admin password (`admin123` unless changed in step 2.5).

## 7. Day-to-day usage

- **Roster:** Add/edit employees; hourly rates auto-convert at ×176 hrs/month (22 days × 8 hrs). Use **Log Exit** on a row to terminate — it writes `Exits_Log` and flips `Status` to `Exited` atomically under a script lock.
- **Attrition Tracker:** Edit `New Starts` and `Comments` per month, set Opening Headcount inline, then **Save Changes**. All derived metrics are recomputed server-side.
- **Expiring Contracts:** Filter pills by urgency tier; Extend or Log Exit directly from the table.
- **House List:** Table A = headcount/payroll/expiry by client; Table B = attrition breakdown. Click a client to drill into active staff.
- **Settings:** Manage Clients, Recruiters, and Admin Users (add / activate / reset password / delete), and export any dataset to CSV.
- **Security:** Sessions are 8-hour tokens in `CacheService`; every API call validates the token. ID/Passport numbers are masked by default — click **Show IDs** to reveal. All writes are logged to `Audit_Log`.

## Notes

- Dates are stored `YYYY-MM-DD`, displayed `DD MMM YYYY`, all calculations use `Africa/Johannesburg`.
- CORS is avoided by sending the JSON payload as a `?payload=` URL query parameter on GET requests. This is required because Apps Script `/exec` answers with a 302 redirect and browsers drop POST bodies when following it. Both `doGet` and `doPost` in `Code.gs` route to the same dispatcher, so either transport works.
- All write operations use `LockService.getScriptLock()` and batch `getValues()`/`setValues()` calls.
