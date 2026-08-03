# assignment-4a
# Webinar Lead Dashboard

An interactive dashboard for reviewing webinar registrants and deciding who to follow up with first. Built from `consolidated_leads.xlsx` (25 registrants) — the data is embedded directly in the page, so it works fully offline with no install or server.

## Opening it

`index.html` is a single self-contained file. Since GitHub only shows its raw source in the file viewer, open it one of these ways:

- **Locally:** download `index.html` and double-click it to open in your browser.
- **GitHub Pages:** in the repo, go to Settings → Pages → set Source to branch `main`, folder `/ (root)` → GitHub publishes a live link within a minute or two.

## Using it

- **Sort:** click any column header to sort by it; click again to reverse the order.
- **Filter by Priority:** click the High / Medium / Low chips to show only those leads (click multiple to combine, click again to remove).
- **Filter by Attendance:** click Yes / No to show only attendees or no-shows.
- **Search:** type a name or company in the search box to narrow the list instantly.
- **Reset filters:** clears search and all active filters back to the full list.

Each row is tinted by priority — green (High), yellow (Medium), red (Low) — so the leads worth calling first stand out even before you sort or filter. The summary cards at the top always show totals for the full list, regardless of what's currently filtered.
