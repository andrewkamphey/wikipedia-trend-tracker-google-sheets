# Wikipedia Trend Tracker for Google Sheets

Compare how many people read up to 5 Wikipedia pages, with real view counts, in Google Sheets. A free Google Trends alternative with actual numbers. No API key.

A free tool from [bettersheets.co](https://bettersheets.co/trendtracker?ref=github). Get a ready-made copy of the sheet at [bettersheets.co/trendtracker](https://bettersheets.co/trendtracker?ref=github).

![Trend Tracker comparing Tennis, Pickleball, Padel, Badminton and Squash over 12 months](images/trend-tracker-racket-sports.png)

## What it does

You paste 1 to 5 Wikipedia URLs or titles into the Controls tab and click **Fetch views + chart**. The script:

- Pulls daily view counts from the Wikimedia Pageviews API, back to July 1, 2015
- Writes them to a Views tab, daily or summed by month
- Draws a line chart, one colour per page
- Writes a winner line, like "Pickleball won by 492,892 views (1.7× Padel)", and a table of totals, share and gap to the leader

Options on the Controls tab:

- **Range**: last 7 days, last 30 days, this month, this year so far, last 12 months, a single year, all time, or your own dates
- **Daily or monthly**
- **Traffic**: people only, or people and bots
- **Wikipedia language**: `en`, `de`, `fr` and so on. A pasted URL uses its own language.
- **Include old names**: adds the views of every title that redirects to the page, like its name before it was renamed

The **📈 Trend Tracker** menu also has:

- **💾 Save current controls**: copies today's chart, totals and data to a dated tab, so the next fetch doesn't overwrite it
- **🔄 Auto-update when inputs change**: refetches whenever you change the Controls tab
- **↩️ Reset Controls tab**: puts back the example pages (ChatGPT vs Claude)

## Install

**Copy the sheet.** The ready-made sheet has the Controls tab, the Fetch and Save buttons, and an example already loaded. Get it free at [bettersheets.co/trendtracker](https://bettersheets.co/trendtracker?ref=github).

**Or paste the script.**

1. Open a new Google Sheet ([sheets.new](https://sheets.new)).
2. Go to **Extensions > Apps Script**.
3. Replace the contents of `Code.gs` with [`TrendTracker.gs`](TrendTracker.gs) from this repo and save.
4. Reload the sheet. The **📈 Trend Tracker** menu appears.
5. Click **▶️ Fetch views + chart** and approve the permissions. The first run builds the Controls tab with the ChatGPT vs Claude example.

Google shows an "unverified app" screen because the script is your own copy. Click **Advanced**, then **Go to (project name)**.

## Permissions

Google asks for these the first time you run it:

- **Connect to an external service**: calls to `wikipedia.org` (to find the exact page title) and `wikimedia.org` (the view counts). Both are free public APIs with no key.
- **See, edit, create and delete your spreadsheets**: to write the Controls and Views tabs and the chart into this sheet
- **Allow this application to run when you are not present**: only if you turn on Auto-update, which adds one on-edit trigger to this sheet

Nothing else is read or sent.

## Data and limits

- View counts come from the [Wikimedia Pageviews API](https://wikimedia.org/api/rest_v1/). Daily data starts July 1, 2015.
- The newest full day is yesterday (UTC).
- It counts people who read an article, not people who searched. Compare topics against each other: the ratio and the shape of the line, not the raw height.
- If Wikipedia says it was asked too fast, wait a minute and fetch again.

## More free tools

- [Big Year](https://bettersheets.co/bigyear?ref=github): a free one page 2027 calendar for Google Sheets

## License

MIT
