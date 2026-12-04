# A-Tracker — Project Progress & Changelog

**Project:** A-Tracker (SOS Children's Villages Palestine — Gaza Security Fixed Assets Platform)
**Lead & Security Officer:** Ahmad Abu Jami — Safety & Security Officer
**Current Version:** 1.1.0
**Last Updated:** 2026-12-04

---

## Release History

### v1.1.0 (UX, Mobile Responsiveness, Light Mode & Clean 5-Sheet Excel Upgrade)
- **Fixed Mobile Layout & Horizontal Overflow:** Complete responsive overhaul supporting Mobile (<640px), Tablet (640–1024px), Laptop, and Desktop with zero horizontal clipping and clean side-aligned `A-TRACKER` branding.
- **Fixed GIS Map Overlay & Scroll Trap:** Isolated Leaflet map z-index (`z-index: 1; isolation: isolate`) below topbar (`1000`) and sidebar (`1050`), added responsive map height (`350px` mobile / `540px` desktop), and built a 1-tap **Lock/Unlock Map Scroll Guard** so scrolling the page on phones never gets trapped.
- **Added Executive Light Mode + Dark Cyber HUD Toggle:** Persistent theme switcher (`data-theme="dark|light"`) across login, dashboard, charts, tables, modals, and Light CartoDB map layer.
- **Redesigned Dashboard to Category Cards → Unit Drill-Down:** Main Dashboard now groups assets into clean Category Cards (`Fire Extinguishers`, `Alarms`, `Smoke Detectors`, `CCTV`) showing Compliance %, Pass/Fail/Pending counts, Sub-Type breakdown, `Open Units`, and `+ Add New Asset` right on the card.
- **Added Edit / Archive Asset Modal:** Admins can edit any unit's Sub-Type, Location, Floor, Specs, Expiry, or Archive status directly from its card.
- **Streamlined SharePoint Excel Export to 5 Clean Sheets:** `handleExportAuditExcel_` now produces `Dashboard`, `Fire_Extinguishers`, `Alarms`, `Smoke_Detectors`, and `CCTV` (with pure Excel formulas + Section A Register/Matrix + Section B Inspection Log).
- **Updated Smoke Detector Label:** Replaced `Standalone Battery` with `Standalone Smoke Detector` (matching Arabic `كاشف دخان ذاتي`), plus safe `upgradeToV11()` migration function.
- **Improved Toast Notifications:** Moved to clean top-mounted dismissible banners with `×` button.

### v1.0.0 (Initial Full-Stack Release)
- Complete Google Apps Script backend (`Code.gs`), 39 seeded physical assets, 36 village Space IDs, encrypted auth (`Salted SHA-256` + `HMAC-SHA256`), No-Code Form Builder, QR Studio, GIS Map, and SharePoint/PDF/Outlook exports.

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
