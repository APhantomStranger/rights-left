# Steps for Site Update

Weekly workflow for Rights Left (rightsleft.org). Updated Nov 15, 2026.

## All week, automatically

**Collect articles (rolling)** runs every 4 hours and saves relevant stories from ~25 news feeds (NPR, BBC, NYT, WaPo, NBC, CBS, ABC, PBS, Guardian, Politico, LA Times, Bloomberg, Axios, The Hill, ProPublica, The Intercept, Al Jazeera) to the `gather-pool` branch. Most feeds only hold the last day or two of stories, so this keeps a week's worth. Nothing to do here.

## Sunday, 9:00 AM Eastern

cron-job.org triggers **Gather weekly entries**. It combines the week's pool with a live pull, adds late stories from the end of last week that missed last Sunday's sheet, skips anything already offered or already on the site, writes `candidates/<date>.xlsx`, and opens a GitHub Issue.

If it doesn't show up: **Actions → Gather weekly entries → Run workflow**. Re-running is safe: it keeps your edits (including your note) and only adds new stories.

## 1. Download

Open the issue, click through to the `.xlsx`, and click the ⬇ download icon.

## 2. Review in Excel

The strongest matches are at the top (use the filter arrow on Date to sort by date instead). Pick `y` in **Include?** on every row you want; it highlights green. Category, Event and Impact are optional.

- **More matches tab** — the weaker matches that didn't fit in the top 250. It works exactly like Candidates: same Include?, Category, Event and Impact columns and dropdowns. Anything marked `y` there is ingested too.
- **Missed a story?** Add it in the first empty row under the gathered ones (either tab): `y`, headline, link, date. Outlet, Week Of and Date(s) fill themselves in at ingest. A story dated in an earlier week lands in that earlier week on the site. (There's a how-to tab in the sheet.)
- **MAGA Crime Tracker tab** — this week's headlines that name someone on the watchlist (Republican members of Congress, Trump-appointed judges, the cabinet, right-wing media, Trump allies) next to a legal word. Mark `y` only on a real legal development against that person:
  - *Update a case already on the site:* copy its ID (e.g. `I-014`) from "This person's matters" into **Matter ID**, and pick the new **Status** (Convicted, Dismissed, Pardoned…).
  - *New case:* leave Matter ID blank. Type, Offense, Status and Summary are optional — enrich fills blanks from the article. Paste a court record link into **Court Record** when you have one.
  - Rows from the general search have no name — type the person's name before marking `y`.
  - Use **Charged** for charges and **Convicted** only for convictions; the site words entries the same way.
- **My Note tab (optional)** — type a title and your personal note, one paragraph per row, in the yellow cells. It goes at the top of this week's newsletter under "From the Editor", signed "— Christopher From RightsLeft" (editable), and the title is added to the email subject. Leave it blank to send without a note.

Save.

## 3. Re-upload

Repo's `candidates` folder → **Add file → Upload files** → same filename → commit to `main`.

**If Claude does the upload for you** (you send it the reviewed sheet and ask it to make it live), it does it in this order:
1. Deletes the unreviewed sheet Gather put in `candidates/` (same filename) and commits that. If you already deleted it, this step is skipped.
2. Uploads your reviewed sheet as `candidates/<date>.xlsx` and commits to `main`.
3. Runs **Ingest approved entries** with that exact file path, waits for it to finish, and checks the log (rows appended, MAGA Crime Tracker changes, your note saved, newsletter sent or throttled).
4. Confirms the update is live on rightsleft.org.

*Alternative for the note:* upload a Markdown file to `data/notes/` named for the week's Monday (e.g. `2026-10-12.md`). An optional first line `# Title`, paragraphs separated by blank lines, and a last line starting with `—` as the sign-off. A note typed in the sheet replaces this file for the same week.

## 4. Run Ingest

**Actions → Ingest approved entries → Run workflow**, file box blank.

It runs Enrich → Ingest (also saves your note to `data/notes/` and applies the MAGA Crime Tracker tab to `data/MAGA_Crime_Tracker.xlsx`) → Rebuild site → Commit → Send newsletter (with a "This week on MAGA Crime Tracker" section when any case was added or updated).

- The newsletter sends automatically, but is skipped if one already went out in the last 48 hours.
- Forgot a category? Fix the sheet, re-upload, and run Ingest again. Rows already on the site get their Category/Event/Impact updated in place (same File No.); new rows are added.
- Preview an email without sending:
  `python scripts/newsletter.py --xlsx data/Trump_Second_Term_Weekly_Tracker.xlsx --preview preview.html`

## 5. Check the site

Load rightsleft.org (no `#week=…` on the end; hard refresh if it looks stale).

## Search pages, sitemap and RSS (automatic)

Every Ingest or Rebuild also writes plain-HTML pages that Google and link previews can read. Nothing extra to do each week.

- `week/<YYYY-MM-DD>/` — one page per week (e.g. rightsleft.org/week/2026-12-14/), with a button into the interactive record.
- `crimes/<name>-<id>/` — one page per MAGA Crime Tracker case (e.g. rightsleft.org/crimes/cory-mills-i-173/).
- `sitemap.xml` (every page, for Google), `feed.xml` (RSS of the last 20 weeks), `robots.txt`.
- These are rebuilt from the workbooks every time — never edit them by hand. The hand-made `crimes/index.html` share page is left alone.
- One-time setup: add rightsleft.org to Google Search Console and submit `https://rightsleft.org/sitemap.xml`.

## MAGA Crime Tracker — reference

- Page: rightsleft.org/#crimes (the "MAGA Crime Tracker" link next to The Record).
- Data: `data/MAGA_Crime_Tracker.xlsx`. **Matters** sheet = one row per legal matter (current Status + dated History lines like `2026-10-12 — Indicted on two counts`); you can edit it directly and run **Rebuild site**. **Watchlist** sheet = names the weekly search looks for; being on it says nothing about anyone and the site never lists watchlist names as entries.
- **Refresh watchlist** workflow (Actions tab, also runs on the 1st of each month) re-pulls current Republican members of Congress and Trump-appointed judges. Add media figures or others by typing them on the Watchlist sheet.
- Optional: add a free CourtListener API token as the `COURTLISTENER_TOKEN` repository secret to also search new federal court dockets for watchlist names.
- Only personal matters belong here (criminal cases, suits naming the person, impeachment articles, contempt, ethics/IG/Hatch Act findings, bar discipline, officially confirmed investigations). Policy lawsuits against an official in their official capacity do not.

## Categories (20)

Civil Rights & Minorities, Courts & SCOTUS, Dangerous Rhetoric, Democracy & Rule of Law, Economy & Tariffs, Education, Elections, Environment & Science, Executive Power, Federal Workforce, Foreign Policy & Aid, Free Speech, Healthcare, Immigration, Infrastructure and History, Law Enforcement, LGBTQ+ Rights, National Security, Press Freedom, Public Health.
