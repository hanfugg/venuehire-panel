# Hire Tracker (venue hire register panel)

An Excel add-in: a side panel for the Newlife venue hire register (the `tblHire` table on the "Venue Hire Invoicing" sheet).
The **Venue hire** toggle switches to a paperwork checklist (agreement signed, sent to Synod, Certificate of Currency and its expiry date), one card per hirer per calendar year, stored in four extra register columns the panel adds on first use.
It shows what needs chasing or invoicing, lets you tick Sent / Paid on one row or many at once, and adds new booking rows from pasted text.

- **Code only.** This repository holds no hire data. The panel reads and writes the workbook it is opened in, with the permissions of whoever is signed in to Excel.
- **Hosted** with GitHub Pages at https://hanfugg.github.io/venuehire-panel/
- **Install:** in Excel for the web, Home → Add-ins → More Add-ins → Upload My Add-in → choose `manifest.xml`.
- **Full documentation:** propertybrain (private), the venue hire volume.

Files: `taskpane.html` (a tiny launcher that opens the newest `app.html`, so updates are never stuck in a cache), `app.html` (the whole panel), `manifest.xml` (what Excel uploads), `assets/` (icons).
