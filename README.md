# A-Tracker v2.1.0 — SOS Gaza Security Fixed Assets Platform

## Upgrading from v2.0.0 to v2.1.0

1. **Google Apps Script Backend (4 Lightweight `.gs` Files):**
   - Replace the 4 script files (`01_Core_Auth`, `02_Assets_Inspect`, `03_Exports_PDF_Word`, `04_Builders_Helpers`) from `A-Tracker-v2.1-Backend-4Parts.zip` and Save all.
   - Select **`upgradeToV21`** from the toolbar and click **Run** (creates `08_Unit_Reference_Photos` folder & adds `Unit_Photo_URL` column W without touching existing data).
   - Click **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy**.
2. **GitHub Pages Frontend (Public-Safe — No Backend Folder):**
   - Upload all frontend files from `A-Tracker-GitHub-Release-v2.1.zip` to your repository root (keep your existing `config.js` with your `/exec` URL) and commit to `main`.
   - Reload twice on browser/phone so Service Worker updates to `v2.1.0`.

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
