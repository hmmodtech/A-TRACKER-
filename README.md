# A-Tracker v1.1.0 — SOS Gaza Security Fixed Assets & GIS Platform

Offline-first Progressive Web Application (PWA) for **SOS Children's Villages Palestine — Gaza** with Dual Theme (Dark Cyber HUD & Light Mode), Category-grouped Dashboard, Interactive GIS Map with Mobile Scroll Guard, No-Code Form Builder, QR Sticker Studio, and clean 5-sheet SharePoint Excel export.

## Upgrading from v1.0.0 to v1.1.0

1. **GitHub Repository:** Upload all frontend files from `A-Tracker-GitHub-Release-v1.1.zip` (keep your `API_URL` in `config.js` or use the saved browser URL) and commit to `main`.
2. **Google Apps Script Backend:**
   - Replace `Code.gs` with the updated `backend/Code.gs` and Save (`Ctrl+S`).
   - Select **`upgradeToV11`** from the toolbar and click **Run** (safely updates existing SD labels to `Standalone Smoke Detector` without touching any inspections).
   - Click **Deploy → Manage deployments → Edit (pencil icon) → Version: New version → Deploy** (your `/exec` URL stays identical!).
3. **Hard Refresh Browser:** Press `Ctrl+Shift+R` (or clear cache on phone) so Service Worker updates to `v1.1.0`.

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
