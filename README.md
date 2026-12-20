# December Contracting Forecast

Reads the TL contract tracker Google Sheet every 30 minutes (08:00–21:30 Cairo),
rebuilds the forecast page, and publishes it with GitHub Pages. When a team
leader types an expected contract date in the sheet, the page shows it at the
next refresh.

The page shows: units committed by month end, contracted so far, overdue, no
date yet, a day-by-day chart and plan to 31 Dec with the team leaders behind
each day, the next 3 days' deals, overdue deals, and a sales manager → team
leader table. Pick a sales manager from the dropdown; the link then opens on
that manager (e.g. `…/#Islam%20Hussein`), so you can send each manager their own link.

## One-time setup

1. **Upload these files** to the repo. Never upload the tracker Excel file or the Google key file to a public repo.
2. **Make a Google service account** (a robot account that can only read the sheet):
   - Go to <https://console.cloud.google.com/> → create a project (any name).
   - APIs & Services → Library → enable **Google Sheets API**.
   - APIs & Services → Credentials → Create credentials → **Service account** → Done.
   - Open the service account → Keys → Add key → **JSON**. A `.json` file downloads.
   - Copy the service account's email (ends in `iam.gserviceaccount.com`).
3. **Share the Google Sheet** with that email as **Viewer**.
4. **Add the secrets.** Repo → Settings → Secrets and variables → Actions → New repository secret:
   - `SHEET_ID`: the long code in the sheet's link, between `/d/` and `/edit`
   - `GOOGLE_SERVICE_ACCOUNT`: open the downloaded `.json` file and paste **all** of it.
     Then delete the file from your computer's Downloads.
5. **Turn on Pages.** Settings → Pages → Build and deployment → Source: **GitHub Actions**.
6. **First run.** Actions tab → "Contracting forecast" → **Run workflow**.
   When it finishes, the page link is shown on the run's page.

## How the sheet must look

The script finds columns by their headings, so the order doesn't matter. It needs
a **Resrv. No.** column. It also reads: Sales, Team Leader, Sales Manager, Project,
Type, Value, Client Name, Owner / Team, R. Date, **Expected Contract Date**, **Status**, **Actual Contract Date**, TL Comments.

- **One tab per team leader** (like the tracker workbook): the tab name is the team
  leader, and a line "Sales Manager: Name |" near the top gives the manager.
- **Or one flat tab** with "Team Leader" and "Sales Manager" columns.
- Status: Pending / Contracted / Postponed (Jan) / Cancelled. Empty means Pending.
- Dates should be real dates in the sheet (Format → Number → Date). Text like
  `24-Dec-2026` or `24/12/2026` also works.
- Client names are shown when you click a day, team leader or headline box. To hide them, add a repository **variable** `SHOW_CLIENT_NAMES` = `0`.
- Units labelled Oman-Speakol or KSA-Speakol (in the team, owner, manager or tab name) are left out. Speakol (Egypt) is its own team and sales manager.

## Day to day

- **Refresh now:** Actions → Contracting forecast → Run workflow.
- **Next month:** Settings → Secrets and variables → Actions → **Variables** tab →
  add `WINDOW_START` = `2027-01-01` and `WINDOW_END` = `2027-01-31`.
- **Change how often it refreshes:** edit the `cron` line in `.github/workflows/dashboard.yml`.
- **Until the Google key is added** the page shows a short "waiting" notice.
- **Test on your laptop with the Excel file:**
  `pip install -r requirements.txt` then
  `python build_site.py --xlsx TL_Contract_Tracker_Dec_2026.xlsx` and open `site/index.html`.

## Privacy

This repo is **public** (needed for free GitHub Pages), so it holds only code: the data is read
from the Google Sheet at build time and appears only on the published page. Never commit the
tracker Excel file or the Google key file here. The published page is reachable by anyone who has its
link (it shows client, team leader and sales names and EGP values), so share
the link only with the people who should see it. `robots.txt` and a `noindex` tag keep
it out of search engines.
