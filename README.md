# Trakwel Live Report Monitoring & Excel Sync Dashboard

A full-stack, production-ready Live Report Monitoring Dashboard built with **React + Vite + Tailwind CSS + Recharts + Axios + Socket.IO Client** on the frontend and **Node.js + Express + Socket.IO + ExcelJS + MongoDB** on the backend.

> **Important authentication note:** `https://devapp.trakwel.com/reports/powise` redirects to a login page. This application **never bypasses authentication, CAPTCHA, or security controls**. Configure an authorized API token, API key, Basic Auth, session cookie header, or official JSON/CSV/XLSX export URL in **Auth & Settings** — or upload exported Trakwel reports directly on the **Excel Sync** page.

---

## Architecture

```text
trakwel-dashboard/
├── docker-compose.yml        # MongoDB 7 + Backend + Frontend (Nginx)
├── backend/
│   ├── .env.example          # Environment configuration template
│   ├── src/
│   │   ├── index.js          # Express + Socket.IO + Helmet + Rate Limit
│   │   ├── config/           # Environment loader & MongoDB connection (with honest local store fallback)
│   │   ├── models/           # Mongoose models: SourceConfig, Report, ReportHistory, SyncLog
│   │   ├── services/         # AES-256-GCM crypto, SSRF URL validator, reportFetcher, reportParser,
│   │   │                     # changeDetector, excelService (ExcelJS), syncScheduler, analyticsService, socketService
│   │   └── routes/           # /api/config, /api/sync, /api/reports, /api/excel
│   └── tests/run-tests.mjs   # Automated backend test suite
└── frontend/
    └── src/
        ├── api/client.js     # Axios REST client + Socket.IO real-time listener
        └── components/       # Sidebar, Topbar, AuthModal, KpiCards, ChartsPanel, FilterBar,
                              # ReportTable, MatrixSections, DetailDrawer, ExcelSyncView, LogsView, SettingsView
```

---

## Quick Start (Local Development)

### 1. Start MongoDB (optional — server clearly reports Local Store mode if offline)
```powershell
docker run -d --name trakwel-mongo -p 27017:27017 mongo:7
```

### 2. Configure & Start Backend (`http://localhost:4000`)
```powershell
cd trakwel-dashboard\backend
Copy-Item .env.example .env
# Generate a strong secret for CREDENTIALS_SECRET:
node -e "console.log(require('crypto').randomBytes(32).toString('hex'))"
npm.cmd install
npm.cmd start
```

### 3. Start Frontend (`http://localhost:5173`)
```powershell
cd trakwel-dashboard\frontend
npm.cmd install
npm.cmd run dev
```

Open **http://localhost:5173** in your browser.

---

## One-Command Docker Deployment

```powershell
cd trakwel-dashboard
$env:CREDENTIALS_SECRET = (node -e "console.log(require('crypto').randomBytes(32).toString('hex'))")
docker compose up --build -d
```

- **Frontend:** `http://localhost:5173`
- **Backend API:** `http://localhost:4000/api/health`
- **MongoDB:** `mongodb://localhost:27017/trakwel_reports`

---

## Running Backend Tests

```powershell
cd trakwel-dashboard\backend
npm.cmd test
```

---

## Security Highlights

- **AES-256-GCM encrypted credentials** stored only on the backend (`encryptedAuth`); never exposed to the browser.
- **No auth/CAPTCHA bypass**: returns clear `auth_required` status when the source returns `401`/`403` or redirects to a login page.
- **SSRF protection**: rejects non-HTTPS, private IPs, `localhost`, embedded credentials, and mutating paths.
- **Excel formula-injection protection**: neutralizes `=`, `+`, `-`, `@`, tab, CR, and LF while preserving leading-zero identifiers like PO `0902931654`.
- **Single source of truth**: backend DB (`MongoDB` / atomic local store), live `trakwel_live_reports.xlsx` (ExcelJS), and Socket.IO dashboard updates all derive from the same synchronized dataset.
- **No dummy data**: KPIs, charts, and tables reflect only actual retrieved source records (`Failed Reports` card renders only when failed status values exist in the source).
