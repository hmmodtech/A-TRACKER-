# A-Tracker — Project Progress & Release History

**Project:** A-Tracker (SOS Children's Villages Palestine — Gaza Security Fixed Assets Platform)
**Lead & Security Officer:** Ahmad Abu Jami — Safety & Security Officer
**Current Version:** 2.0.0
**Last Updated:** 2026-12-04

---

## v2.0.0 — Modern 3D Executive Overhaul (All 3 Phases Complete)
- **Executive Dashboard Hierarchy:**
  1. **Statistics & Color-Coded Charts** (Bar + Doughnut colored distinctly per asset type: `FE #ff4d6d`, `AL #ffb800`, `SD #00e5ff`, `CC #39ff14`) with live Reporting Month selector.
  2. **Embedded 3D Village Security Map (`MapLibre GL JS`)** with real 3D tilt/rotation, custom SVG equipment icons per category (no drop pins), live status pulses, and mobile scroll guard.
  3. **3D Category Cards** with custom equipment icons and monthly compliance progress — clicking any card opens a **Unified Category Compliance Report** (register table + active defects + evaluation checklist criteria table), NOT scattered unit cards.
  4. **Collapsed-by-Default Complete Master Report** (lazy-rendered on demand with `All / Defects Only / Expiring` filters for zero clutter & smooth performance).
- **Structured Executive PDF & Native Word (`.docx`) Reports:** Clear visual dividers between categories, active defects/remarks table, and the **full Evaluation Criteria & Inspection Questions table** (plus question-by-question recorded answers on individual Asset Passports).
- **Refined Lighter Dark Theme + Light Mode + 60fps Mobile Tuning:** Upgraded slate-navy dark canvas (`#111827` / `#162032`), subtle 3D elevation on desktop, and disabled heavy blur/orbs on mobile/touch devices for silky 60fps scrolling.
- **Compact Zone-Grouped Locations Picker:** Clean zone tabs (`Assigned Units Only`, `Residential`, `Administration`, `Utilities`, etc.) with compact location chips and unit counters.

## v1.1.0
- Mobile responsive fix, Light Mode toggle, clean 5-sheet SharePoint Excel export, `Standalone Smoke Detector` standardization, and Edit Asset modal.

## v1.0.0
- Initial full-stack release (`GitHub Pages PWA` + `Google Apps Script` + `Google Drive`), encrypted `Salted SHA-256` & `HMAC-SHA256` auth, 39 seeded physical assets, 36 village locations, No-Code Builder, and QR Studio.

---
*Developed by SOS Safety & Security Officer — Ahmad Abu Jami | 2026*
