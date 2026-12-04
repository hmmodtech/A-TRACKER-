# A-Tracker — Project Progress & Architecture Memory Log

**Project:** A-Tracker (SOS Children's Villages Palestine — Gaza Security Fixed Assets Platform)
**Lead & Security Officer:** Ahmad Abu Jami — Safety & Security Officer
**Architecture:** GitHub Pages (Offline-First PWA) + Google Apps Script + Google Drive/Sheets + SharePoint Audit Sync
**Version:** 1.0.0
**Last Updated:** 2026-12-04

---

## Milestone Status Table

| Phase | Scope | Status | Completion |
| :--- | :--- | :--- | :---: |
| **Phase 1** | System Architecture, Naming (`A-Tracker`), Salted SHA-256 + HMAC Auth, No-Code Builder Design, SharePoint & OPSEC Strategy | Completed | 100% |
| **Phase 2** | Ingestion & Reconciliation of 39 Physical Security Assets (`AL:10`, `SD:10`, `FE:19`) + 36 Village Space IDs (`Accommodation.docx`) + Village GIS Center (`31.375864, 34.29109`) | Completed | 100% |
| **Phase 3** | Audited Google Apps Script Backend (`backend/Code.gs`) — Drive Auto-Setup, Dynamic Question Columns, Excel/PDF Export, OPSEC GPS Toggle | Completed | 100% |
| **Phase 4** | Audited GitHub Pages PWA (`index.html`, `styles.css`, `config.js`, `map.js`, `app.js`, `manifest.json`, `sw.js`) | Completed | 100% |
| **Phase 5** | Full-Stack Static QA Audit (Zero Dead Code, Zero Broken IDs, 100% API Contract Parity) + GitHub Release Packaging | Completed | 100% |

---

## Key Architectural Decisions Log

1. **Tagging Convention:** Fixed unique format `SOS-GZ-[CAT]-[NNN]` backed by `LockService` atomic sequence counters (`SYS_Sequences`) so deleted assets never cause ID collisions.
2. **Privacy & Humanitarian Data Protection:** All family caravans and tents use standardized Space IDs (`Caravan #1`–`Caravan #7`, `Tent #8`, `Building A`) without exposing beneficiary/caregiver full names in shared SharePoint workbooks.
3. **OPSEC GPS Controls:** Independent toggles control whether GPS coordinates appear in SharePoint Excel exports, lightweight Monthly PDFs, Asset Passports, and Management Emails. When GPS is hidden in Excel, Dashboard cell `G5` is neutralized prior to column removal to prevent `#REF!` errors.
4. **Checklist Schema:**
   - `FE`: Powder/CO2 Manual & Auto (Fire Blanket removed per operational requirements), Pressure Status (`Green/Red/Orange/White`), Seal/Pin, Access, Damage, Expiry & Next Maintenance.
   - `SD`: Tag check, Test status, Battery/LED/Dust, Physical damage, New suggested places.
   - `AL`: External/Early Warning sirens, Power/Battery, Audible/Visual test, Access, Damage/Wiring, New coverage areas.
   - `CC`: Live feed (NVR/Hik-Connect), Angle/Lens, Night Vision (IR), Storage Type, Storage Capacity, Storage Health (Critical), Time Sync, Power/Solar/UPS, New suggested camera places.
5. **No-Code Extensibility:** Future asset categories (e.g., `FA` First Aid Kits, `IF` IFAK) and custom questions can be added directly from **Admin No-Code Studio**; backend automatically creates dedicated sheets and appends columns (`L+`) without disturbing `A:K` formulas.
6. **GIS & Evacuation Map Readiness:** Built-in Leaflet Satellite/Dark map (`31.375864, 34.29109`) supports GPS + manual pin placement, floor filtering, Evacuation Route / Village Boundary / Exit drawing, and standard GIS export (`GeoJSON`, `KML`, `CSV`).

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
