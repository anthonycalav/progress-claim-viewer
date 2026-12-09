# Progress Claim Viewer

A one-page web app that reads the monthly **Progress Claim** spreadsheet and shows it as a picture for the client:

- Towers A, B and C drawn level by level over the basement (UG, LG, B1–B3)
- Levels shaded for **Temporary services**, **Deckwork**, **Lighting** and **Busduct submains**
- Claim breakdown by section with claimed-to-date and item values
- Site establishment items and the project management 5% schedule
- Units, apartment checklist and switchboard counts
- Same Oxford look as Invoice Approvals, and installable as an app from Chrome

The spreadsheet is read in the browser. Nothing is uploaded, and no claim figures are stored in this repo.

## How it reads the spreadsheet

It reads the same tabs and cells the workbook already uses, including the **coloured cells**:

| Tab | What it uses |
| --- | --- |
| Temps | Blue cells = level/zone complete. Other colour (e.g. B3-C) = part claimed. Counts and $ from the yellow cells and formulas. |
| Deckwork | Green cells = level claimed. Totals from row 29 (claimed) and row 30 (total). |
| Lighting - Lower Floors | Counts per stage (rough in / supplied / fitted off) x the PayApps value. |
| Lighting - Towers | Units supplied per level. |
| Submains - Units | Units run x $1,300, busduct levels x $400. |
| Design - PM, Site Establishment, Summary | As per the sheet. |

Keep the tab names and layout the same each month and the app will pick up the new figures. Save the file in Excel before loading so the formula results are up to date.

## Put it on GitHub Pages

1. Create a new repository on github.com (e.g. `progress-claim-viewer`).
2. Upload everything in this folder (including the `brand` folder and `manifest.webmanifest`) (Add file → Upload files), or push with git:
   ```
   git init && git add . && git commit -m "Progress claim viewer"
   git branch -M main
   git remote add origin https://github.com/<your-account>/progress-claim-viewer.git
   git push -u origin main
   ```
3. Settings → Pages → Source: **Deploy from a branch**, Branch: **main**, folder **/ (root)** → Save.
4. Open the link GitHub gives you, then **Load spreadsheet** (or drag the .xlsx onto the page).

`index.html` is self-contained (`parser.js` is a copy of the reader inside it, kept for reference and editing).
