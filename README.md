# Hire Tracker (venue hire register panel)

An Excel add-in: a side panel for the Newlife venue hire register (the `tblHire` table on the "Venue Hire Invoicing" sheet, plus one table per later year).
The **Venue hire** toggle switches to a paperwork checklist (agreement signed, sent to Synod, Certificate of Currency and its expiry date, access info given), one card per hirer per calendar year, stored in five extra register columns the panel adds on first use.
It shows what needs chasing or invoicing, lets you tick Sent / Paid on one row or many at once, and adds new booking rows from pasted text.

- **One sheet per year.** Every table whose name starts with `tblHire` is a register year: `tblHire` (2026), `tblHire2027`, `tblHire2028`… With more than one, a year switch appears at the top; clicking a year's sheet tab in Excel switches the panel too. Pasted bookings go to the table for their date's year, whichever year is on screen.
  To start a new year: right-click the latest year's tab → Move or Copy → tick Create a copy; on the copy, Table Design → Table Name → `tblHire` + the year; rename the tab; delete the old rows (Excel keeps one empty row, which the panel fills first). No code change.
- **Code only.** This repository holds no hire data. The panel reads and writes the workbook it is opened in, with the permissions of whoever is signed in to Excel.
- **Hosted** with GitHub Pages at https://hanfugg.github.io/venuehire-panel/
- **Install:** in Excel for the web, Home → Add-ins → More Add-ins → Upload My Add-in → choose `manifest.xml`.
- **Full documentation:** propertybrain (private), the venue hire volume.

Files: `taskpane.html` (a tiny launcher that opens the newest `app.html`, so updates are never stuck in a cache), `app.html` (the whole panel), `manifest.xml` (what Excel uploads), `assets/` (icons).
