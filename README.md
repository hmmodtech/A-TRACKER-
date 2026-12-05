# A-Tracker v2.0.0 — SOS Gaza 3D Security Fixed Assets Platform

Modern, lightweight Progressive Web Application (PWA) for **SOS Children's Villages Palestine — Gaza** combining:
- **Executive Command Dashboard** with category-colored Bar & Doughnut charts and Reporting Month selector.
- **Real 3D Village GIS Map (`MapLibre GL JS`)** with custom SVG equipment icons (`Fire Extinguisher`, `Alarm`, `Smoke Detector`, `CCTV`) and Evacuation Route drawing.
- **Unified Category & Master Audit Reports** (PDF, native Word `.docx`, 5-sheet SharePoint `.xlsx`, and Outlook HTML) documenting all **Evaluation Questions / Criteria** and **Active Defects & Remarks**.
- **No-Code Admin Studio** & **Offline-First Monthly Inspection Queue**.

## Upgrading to v2.0.0 (Preserves All Existing Data & Your `/exec` URL)

1. **Google Apps Script (`backend/Code.gs`):**
   - Replace `Code.gs` with `backend/Code.gs` from this release and Save (`Ctrl+S`).
   - Select **`upgradeToV20`** from the toolbar and click **Run** (grants Google Docs permission for Word `.docx` reports and creates `07_Word_Reports_DOCX` in Drive).
   - Click **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy**.
2. **GitHub Pages:**
   - Upload all frontend files from `A-Tracker-GitHub-Release-v2.0.zip` to your repository root (keep your existing `API_URL` in `config.js`) and commit to `main`.
   - Reload twice on phone/browser so Service Worker updates to `v2.0.0`.

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
