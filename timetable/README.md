# Faculty of Computing timetable finder

A static site (no server, no database). All searches run in the browser.

## Put it online (craatmaju.github.io)
1. Create a repo named `timetable` under the craatmaju account.
2. Upload everything in this folder (at minimum `index.html`).
3. Repo Settings, Pages, deploy from branch `main`, folder `/ (root)`.
4. It appears at https://craatmaju.github.io/timetable/ . Link to it from the main site.

## Update for a new semester
    pip install openpyxl
    python build_timetable.py NEW_TIMETABLE.xlsx
Same workbook layout as Fall 2026 (a 'Faculty Index' sheet plus one sheet per person).
This rewrites `index.html` and the CSVs in `data/`. Commit and push.

## Saved groups for everyone
Edit `data/groups.json`, using names exactly as in the Faculty Index sheet:
    { "C-RAAT": ["Name One", "Name Two"], "Course coordinators": ["Name Three"] }
Rebuild. Groups appear in the "Saved groups" menu. Individual users can also save
their own groups; those stay in their own browser.

## Sharing a search
The address bar updates as you change days, times, tabs and faculty.
Copy it to share the exact same search.

## Privacy
Anyone with the link can see the timetable. Portal IDs are not included in the site.
Faculty with no classes listed are left out, so they do not show up as always free.
