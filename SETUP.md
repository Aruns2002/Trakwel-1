# Trakwel Live Reports Dashboard — Setup Guide

A read-only Manifest V3 Chrome extension that loads reports from `https://devapp.trakwel.com/reports/*` using your existing browser session, refreshes every **60 seconds** in the background via `chrome.alarms`, exports styled local `.xlsx` / PDF files, and syncs live to **Excel Online (OneDrive / SharePoint)** using Microsoft Graph and OAuth 2.0 PKCE (**no client secret, no backend server**).

---

## Step 1: Load the Unpacked Extension in Chrome

1. Open Google Chrome and navigate to `chrome://extensions`.
2. Toggle **Developer mode** ON (top-right corner).
3. Click **Load unpacked**.
4. Select this folder:
   ```text
   c:\Users\Admin\Downloads\New folder\trakwel
   ```
5. Click the **Extensions** (puzzle piece) icon in Chrome's toolbar and pin **Trakwel Live Reports Dashboard**.
6. Click the pinned extension icon to open the full-page dashboard tab.

---

## Step 2: Copy Your Extension's Redirect URI

1. Inside the dashboard's **EXCEL ONLINE SYNC** card, click **App settings**.
2. Copy the **Redirect URI** shown there. It has the format:
   ```text
   https://<your-extension-id>.chromiumapp.org/oauth2
   ```

> **Note:** An unpacked extension's ID is tied to its folder path. If you move the folder to a new location, copy the updated Redirect URI and update your Microsoft app registration.

---

## Step 3: Register a Microsoft Entra App (OAuth PKCE — No Client Secret)

1. Go to the [Microsoft Entra admin center](https://entra.microsoft.com/) (or [Azure Portal](https://portal.azure.com/) → **Microsoft Entra ID**).
2. Navigate to **Identity → Applications → App registrations → New registration**.
3. Fill in:
   - **Name**: `Trakwel Live Reports Sync`
   - **Supported account types**:
     - Work/school Microsoft 365 **and** personal OneDrive: *Accounts in any organizational directory (Any Microsoft Entra ID tenant - Multitenant) and personal Microsoft accounts* → use Tenant ID **`common`**.
     - Work/school Microsoft 365 only: *Accounts in any organizational directory* → use **`organizations`** (or your single-tenant GUID if restricted to your company).
     - Personal OneDrive only: *Personal Microsoft accounts only* → use **`consumers`**.
   - **Redirect URI**: Choose platform **Mobile and desktop applications** and paste your extension's Redirect URI:
     ```text
     https://<your-extension-id>.chromiumapp.org/oauth2
     ```
4. Click **Register**.
5. On the app **Overview** page, copy the **Application (client) ID** (GUID).
   - Do **NOT** create a client secret — this extension uses OAuth 2.0 Authorization Code Flow with **PKCE (S256)**.
6. Go to **Manage → API permissions → Add a permission → Microsoft Graph → Delegated permissions** and add:
   - `openid`
   - `profile`
   - `offline_access`
   - `User.Read`
   - `Files.ReadWrite.All`
7. Click **Add permissions**. If your organization requires admin consent, click **Grant admin consent**.

---

## Step 4: Connect a Report & Excel Online Workbook

1. In a normal Chrome tab, log in to `https://devapp.trakwel.com` yourself.
2. In the **Trakwel Live Reports Dashboard** tab:
   - Paste your report link (must start with `https://devapp.trakwel.com/reports/`), e.g.:
     ```text
     https://devapp.trakwel.com/reports/powise
     ```
   - Click **LOAD**. Your recent links are saved automatically for quick switching.
   - *(Tip: If a report renders dynamically in JavaScript via an SPA, keep that report link open in a Trakwel tab so the extension can read its JSON request or rendered DOM table — strictly read-only.)*
3. To enable Excel Online sync:
   - Create or open a blank/target `.xlsx` workbook in OneDrive or SharePoint and copy its URL or sharing link.
   - In the **EXCEL ONLINE SYNC** card, click **App settings** and enter:
     - **CLIENT ID**: your Application (client) ID GUID from Step 3.
     - **TENANT**: `common`, `organizations`, `consumers`, or your tenant GUID.
   - Paste your Excel link in **SHEET** and click **CONNECT**.
   - Complete the Microsoft sign-in popup.
   - The extension creates **one worksheet tab per report**, adds new rows, and updates changed rows using the unique ID column (`_row_uid`) with **no duplicates**.
   - To choose a specific key column for a report, pick it from the **UNIQUE ID** dropdown in the filter card.

---

## Background Refresh & Logged-Out Behavior

- Once a report is loaded, a Chrome alarm (`chrome.alarms`) refreshes it every **60 seconds**, even when the dashboard tab is closed.
- If your Trakwel session expires, the dashboard shows **Please log in to Trakwel** with a button to open the login page, keeps your last fetched data visible, and resumes automatically once you sign back in.
- Click **EXPORT EXCEL** to download a local styled `.xlsx` file (multi-sheet, formula-injection protected), or **EXPORT PDF** to print/save as PDF.

---

## Security Summary

- **Permissions**: Limited strictly to `storage`, `alarms`, `tabs`, `scripting`, `identity` and hosts `https://devapp.trakwel.com/*`, `https://login.microsoftonline.com/*`, and `https://graph.microsoft.com/*`.
- **No passwords or cookies**: Never asks for, reads, or stores Trakwel passwords or cookies.
- **Read-only on Trakwel**: Only executes `GET` requests or read-only DOM extraction.
- **Allowlisted URLs**: Accepts only `https://devapp.trakwel.com/reports/...`.
- **XSS & Formula-Injection safe**: Renders report data via `textContent` / safe DOM APIs and neutralizes Excel formulas (`=`, `+`, `-`, `@`, tab, CR, LF).
- **Disconnect**: Clicking **Disconnect** clears all stored reports, recent links, Excel settings, alarms, and Microsoft OAuth tokens.

---

## Running Automated Tests

Requires Node.js 20+ (no `npm install` needed):

```powershell
node --test tests/run-tests.mjs
```
