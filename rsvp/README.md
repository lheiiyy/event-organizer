# Event RSVP (Google Apps Script)

Guest RSVP page and PIN-protected organizer dashboard, saved to a Google Sheet.

## First setup
1. In a new Google Sheet, open Extensions > Apps Script. Add `Code.gs` and HTML files `Index` and `Dashboard`.
2. Run `setup`, then `runTests`.
3. Project Settings > Script properties: add `ORGANIZER_PIN` (6+ digits). Never commit it.
4. Deploy > Web app: execute as Me, access Anyone. Dashboard: add `?page=dashboard` to the link.

## New event
1. Make a copy of the Sheet (the script comes with it).
2. In the copy, delete the old rows in `Responses` (keep the headers).
3. Edit the `Settings` tab. Dates use `YYYY-MM-DD HH:MM`, Philippine time. Blank `max_companions` means no limit; blank `extra_text` hides that section.
4. Set a new PIN and deploy again. Each copy has its own link.
