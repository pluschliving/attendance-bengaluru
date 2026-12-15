# Project: Plusch\Attendance Bengaluru

## IDs
- Script ID: 1Gkc4ESaBVHoVGsFuQjUpabylOgJDGfmIE1fBmkL7t1R04FOGcmTMTLMP
- Script editor: https://script.google.com/d/1Gkc4ESaBVHoVGsFuQjUpabylOgJDGfmIE1fBmkL7t1R04FOGcmTMTLMP/edit
- Google Sheet ID: 1nCXf4UwCeh9FnPhzb5IW8CuiflCQF7siRH62kZBfCdk
- Sheet URL: https://docs.google.com/spreadsheets/d/1nCXf4UwCeh9FnPhzb5IW8CuiflCQF7siRH62kZBfCdk/edit
- Web app deployment ID: [not set - fill in once the web app is deployed]
- Google account: plusch (saved clasp login)

## Sheet structure
- [Tabs and key columns - fill in, or ask Claude to document them after reading the code]

## Workflow rules
- Always use `clasp --user plusch` for every clasp command in this project.
- Run `clasp --user plusch pull` before editing (the online copy may have changed).
- Commit to git before every push.
- After edits, run `clasp --user plusch push`. Never delete or rename files unless asked.
- Deploy only when asked, reusing the existing deployment so the URL stays the same:
  `clasp --user plusch deploy -i <deploymentId> -d "short note"`

## Stack notes
- Google Apps Script with HtmlService; Google Sheets as the database.
