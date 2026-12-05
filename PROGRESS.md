# A-Tracker — Project Progress & Release History

**Project:** A-Tracker (SOS Children's Villages Palestine — Gaza Security Fixed Assets Platform)
**Lead & Security Officer:** Ahmad Abu Jami — Safety & Security Officer
**Current Version:** 2.1.0
**Last Updated:** 2026-12-05

---

## v2.1.0 — Sidebar UX, Unit Reference Photos w/ Auto-Tagging, QR Reports & Comprehensive Q&A Master Audit
- **Sidebar & Navigation Overhaul:**
  - Crisp inline SVG icons placed right beside each text label.
  - Added desktop/mobile **Hide Sidebar** toggle and persistent **Auto-hide Sidebar** preference.
  - Renamed views cleanly: `Dashboard` (removed "Command"), `Assets Map`, and `Settings` (strictly visible to `ADMIN` role only).
- **Organized `Select Location` Panel:** Single-row scrollable Zone pills with counts + uniform 2-column grouped location cards.
- **Unit Reference Photos with Automatic Asset Tag Stamp:**
  - Upload/edit a reference photo per unit (during initial setup, asset creation, edit modal, inspection, or passport).
  - Automatically burns a high-contrast Asset Tag banner onto the photo before secure private Drive storage (`08_Unit_Reference_Photos`).
  - Automatically displays the tagged unit photo and full details whenever selecting a unit during Monthly Inspection or scanning its QR code.
- **Excel Tag & QR Code Columns:** Exported 5-sheet SharePoint `.xlsx` includes dedicated `Asset_Tag`, live scannable `QR_Code`, and clickable `QR_Link` columns on every category sheet.
- **Clean PDF & Word (`.docx`) Reports & Comprehensive Final Master Report:**
  - Removed generic static `Evaluation Criteria & Checklist Questions Applied to...` sections and removed technical `Code` and `Type` columns.
  - Embedded real scannable QR codes for every asset directly inside PDF & Word `.docx` reports.
  - Comprehensive Master Report covers ALL assets, full unit details, recorded inspection questions & answers, and color-highlights every defect/issue in red/amber with explicit problem descriptions.

## v2.0.0
- Modern lighter dark theme + Light Mode, MapLibre 3D GIS with custom SVG asset icons, native Word `.docx` & PDF export, and 4-part split Apps Script backend.
