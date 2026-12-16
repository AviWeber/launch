# Schedule auto-sync

The app's schedule (`const EV = [...]` in `index.html`) is rebuilt from the
"Schedule" tab of the master sheet "Israel Trip Schedule - February 2027"
(Google Drive file id `1qvrWlMB0tT3cjtASO1Uc9UeX1VRfUbVKtrvXgy9Rk74`).

Steps:
1. Export the sheet as CSV (first tab) to a temp file outside the repo.
2. `python3 tools/sync_schedule.py /tmp/sheet.csv index.html`
   - exit 3 = nothing changed, stop.
   - exit 0 = schedule changed.
3. Check `git diff index.html`: only the EV block may change, it should still
   hold 40+ items, and no text from the sheet's Notes (D) or staff notes (E)
   columns may appear in it.
4. Commit "Auto-sync schedule from sheet" and push to main.

What the sheet controls: Activity (A), Time (B), Location (C), and the group.
Group comes from a "Boys:" / "Girls -" prefix on the activity, or from column E
being exactly "Boys" or "Girls"; anything else is for everyone.
Rows are skipped when column E says "Staff only" / "Hide", or the activity
looks like a planning note (has a "?" or starts with Need / Maybe / Check / TBD), or is a staff/advisor meeting or huddle.
Everything below "REGIONAL ARRIVALS" is ignored.

Never commit the CSV (the repo is public). Never send alerts as part of a sync.
