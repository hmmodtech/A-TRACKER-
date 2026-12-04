# A-Tracker — SOS Gaza Security Fixed Assets & GIS Platform

**A-Tracker** is an offline-capable Progressive Web Application (PWA) built for **SOS Children's Villages Palestine — Gaza** to manage security fixed assets (Fire Extinguishers, Smoke Detectors, Early Warning Alarms, CCTV/NVR, and future First Aid / IFAK kits), run progressive monthly QR-driven inspections, pin asset GPS coordinates & evacuation routes, and export audit-ready SharePoint Excel & PDF reports.

---

## Repository Structure

```text
A-Tracker/
├── index.html          # Cyber HUD PWA Shell
├── styles.css          # Dark Cyber HUD Visual System & Print CSS
├── config.js           # Apps Script Web App API Endpoint Configuration
├── app.js              # Core Application Engine (Auth, Dashboard, Inspection, Reports, Admin)
├── map.js              # Interactive Leaflet GIS Map, GPS Pin Picker, Evacuation Drawer & Exporters
├── manifest.json       # PWA Manifest
├── sw.js               # Service Worker (Offline App Shell + Map Tile Cache)
├── backend/
│   └── Code.gs         # Google Apps Script Backend (Deploy at script.google.com)
├── PROGRESS.md         # Tracked Project Progress & Architecture Log
└── README.md           # Deployment & Operations Manual
```

---

## Step 1: Deploy the Backend (Google Apps Script)

1. Go to [script.google.com](https://script.google.com) and click **New project**.
2. Rename the project to **`A-Tracker Backend`**.
3. Open `backend/Code.gs` from this repository, copy all contents, paste into `Code.gs` in Apps Script, and save (`Ctrl+S`).
4. In the top toolbar, select **`initSystem`** and click **Run** (review and grant Drive/Sheets permissions).
   - This automatically creates the organized **`SOS_GZ_A-Tracker`** folder tree in Google Drive and seeds all **39 physical assets**, **36 village locations**, and **4 dynamic checklists**.
5. *(Recommended)* Select **`setupWeeklyBackupTrigger`** and click **Run** to enable automated weekly Drive backups.
6. Click **Deploy → New deployment → Web app**:
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
   - Click **Deploy** and copy the **Web App URL** (ends with `/exec`).

---

## Step 2: Deploy the Frontend (GitHub Pages)

1. Create a new GitHub repository named **`A-Tracker`**.
2. Edit `config.js` and replace `PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE` with your Web App URL from Step 1 (or upload as-is and paste the URL directly on the Login screen under *Backend API Endpoint Configuration*).
3. Upload all files in this folder to the root of your GitHub repository (`Add file → Upload files → Commit changes`).
4. Go to **Repository Settings → Pages**:
   - **Source:** `Deploy from a branch`
   - **Branch:** `main` / `/ (root)` → **Save**.
5. Wait ~60 seconds, then open your live URL: `https://<your-username>.github.io/A-Tracker/`.

---

## Step 3: First Login & Security Hardening

- **Default Username:** `admin`
- **Default Password:** `SOS@Admin2026!`
1. Immediately click **Key** (top bar) after signing in to change the default password.
2. Go to **Admin No-Code Studio → Live Project Settings** and save your **GitHub Pages URL** in `FRONTEND_BASE_URL` so printed QR stickers deep-link directly into each asset.

---

## SharePoint Monthly Audit Workflow (Guaranteed Zero-ICT Sync)

1. Sync your SharePoint Audit folder to Windows via SharePoint **Sync** (or **Add shortcut to OneDrive**).
2. After completing monthly inspections in A-Tracker, open **Reports & SharePoint**:
   - Set your OPSEC GPS toggles (`ON/OFF`).
   - Click **Download SharePoint Master (.xlsx)** (saves fixed filename `SOS_GZ_A-Tracker_Master_Audit.xlsx` + archives in Google Drive).
   - Click **Generate & Download PDF** (lightweight monthly report without embedded photos).
   - Move/save both files into your synced SharePoint folder (the existing SharePoint link updates instantly while preserving Version History).
3. Click **Copy Formatted Email** and paste directly into Microsoft Outlook (`Ctrl+V`).

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
