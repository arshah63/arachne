# Arachne (desktop)

A private job-search tracker. Your career is a web, not a straight line: Arachne keeps every job, contact, resume
and follow-up connected in one place. Your data is saved automatically as a file on this computer.
No account, no cloud, no Claude.

## Setup (once)
1. Install **Node.js (LTS)** from https://nodejs.org (check with `node -v`).
2. Open a terminal **inside this folder** and run:
   ```
   npm install
   npm start        # opens the app so you can try it
   ```
3. Build the installer (optional):
   ```
   npm run dist
   ```
   The installer appears in the `dist` folder (`.exe` on Windows, `.dmg` on Mac, `.AppImage` on Linux).
   Build on the same type of computer you will use it on.

**First-launch warning:** the app isn't code-signed, so your computer will warn about an unknown developer.
Windows: *More info → Run anyway*. Mac: right-click the app → *Open*.

## Coming from JobHunt (the earlier name)
Nothing to do. On first launch Arachne copies your jobs from the old `JobHunt` data folder into its own.
The old folder is left untouched as a safety net, so you can delete it later once you are happy.
Your columns keep their names; the old default colors are refreshed to the new palette.

## Resumes
- **Resumes** page → drop a PDF or Word file (or click to browse). Arachne keeps its own copy, so nothing depends on a Google Drive link.
- **Default resume:** new jobs start with it. Change it per job in **Add job** or in a job's Overview tab: click the Resume box and type part of the resume's name, file name or notes to find it. The same box has "+ Add a resume file…".
- **Attach to jobs…** ticks many jobs at once. **New version…** swaps in an updated file; every job using that resume opens the new one, and older files stay under *Previous versions*.
- **Open** (on the Resumes page, the job's panel, or the 📄 on a card) opens the file in your normal app. **Show in folder** reveals it.
- Old Google Drive links keep working. Use *Add a link instead*, or **Attach file…** on a link-only resume.
- Files up to 25 MB; PDF, Word, RTF, TXT, ODT, Pages. Arachne never deletes resume files by itself.

### How reading a posting from its link works
1. **Job systems' own data first.** Links on Workday (`*.myworkdayjobs.com`), Greenhouse (including company pages with `?gh_jid=`), Lever, Ashby and SmartRecruiters are read from the public JSON those systems publish for each posting, so title, company, location, type, pay and description are exact. iCIMS links are opened in their frame-free form.
2. **Otherwise the page itself,** opened in a hidden window so JavaScript-built pages render. Arachne waits until the posting has loaded, reads postings that sit inside a frame, and leaves out menus, footers and cookie banners.
3. **Labelled facts win over guesses:** "Type: Full time", "Location / USA - Utah – Salt Lake City", "Posted 18 days ago", "Job reference", "Category". Prose is only used for fields with no label, and words like "internship" inside a requirement no longer set the job type.
4. A sample posting used for testing is in `test/fixtures/`; `npm test` checks that every script parses, tracker reading, the sample posting and the job-system readers (a few seconds, no network).

## Nudge (follow-ups and job nudges)
The **Nudge** page is your daily to-do list for the whole search. The red badge in the sidebar counts what's late or due today.
- **Today** mixes people and jobs in one list: people to nudge or check in with, and saved jobs you haven't applied to yet. Filter with *Everything / People / Jobs*.
  - Saved jobs come up a few days after you save them (Settings → *Apply nudge*, default 3), sooner if the deadline is close. **Applied ✓** moves the job to Applied. **Later** snoozes it for 3 days.
  - **🧹 Clean up old jobs** lists saved jobs you never applied to that are older than 30 days (change the number in the dialog), so you can delete them in one go. Ctrl/Cmd+Z brings them back.
- **People**, **What's working** and **History** work on your Excel outreach tracker. What's working opens with the main finding and a Messaged → Replied → Referred funnel, then three sections (Who replies, Where referrals come from, Effort and timing), a leaderboard of your most valuable people, and an *Unlock more* list of data that would add charts. **▶ Present** shows one chart per slide; *Save as PDF* prints them.
- **Your Excel file stays the master copy.** On first open Arachne looks for tracker workbooks (any `.xlsx` with "tracker" or "outreach" in its name) in OneDrive, Desktop, Documents and Downloads, or you pick one. It reads the people from a `Contacts` tab, else a tab named like `Outreach…`, else any tab with a `Name` column. Simple trackers work too: `Date Request Sent` (or `Date`) counts as date sent, `Response` or a `Date First Reply` as replied, `Reply Speed (days)` as days to reply, `Warmth Score` (1–5) as warmth, `Referral` (Yes or a number) as referrals, and text dates like "5th July 2026" are understood. It writes only the cells you log, keeps formulas everywhere else, and keeps **one** backup of the workbook in Arachne's data folder (not in OneDrive), refreshed before Arachne edits the file, at most every 10 minutes. History → *Restore* swaps the backup and the tracker, so restoring again puts it back. Edits you make in Excel show up within a few seconds.
- **Dates and formulas in the file:** a date Arachne writes takes the date format its column already uses, and someone who has both dates but no reply speed gets the formula from the row above. If dates show as plain numbers (46380), or Excel's *Show Formulas* view was left on, Nudge offers a **Fix it** button. It changes how cells show, never the dates, and can be undone.
- **📅 Schedule a nudge** for a day you choose, e.g. someone said they'd talk to a colleague on Monday. Use the button at the top of Today, *Schedule* on anyone's card, or the date in a person's window. Say what it's about and, if you like, write the message now so it's ready to copy.
  - On the day it moves to the top of Today, counts in the red badge, and Arachne shows a notification (when you open it, or from 9 AM if it's already open). If Arachne was closed that day, the reminder waits until you next open it. Arachne never sends the message itself; click **Sent ✓** once you have.
  - A scheduled nudge replaces the usual follow-up rhythm for that person until it's done, and works for anyone, including people waiting to accept or marked In touch. One per person; *Leave alone* removes it. Like the other follow-up records, it's kept by Arachne, not written to Excel.
- **Only people you can message get reminders**, unless you schedule one yourself. LinkedIn won't let you message someone who hasn't accepted, so people still waiting never show up in Today. An `Accepted Req Not Replied` (or any header with "accepted") column marks people who accepted but haven't replied: they get nudges on the follow-up schedule and show as *Accepted* everywhere.
- **In touch:** mark people you talk to regularly with *✓ In touch* (or a Yes in an `In Touch` / `Active Contact` / `Long-term Contact` column). They show as In touch everywhere, count as replied in the charts, and are never nudged. *Not in touch* puts them back on the follow-up list.
- **Network → Webs** draws each company as a web: people you reached and jobs you're tracking hang on it, coloured by stage (anyone who referred you is gold, even if they're also in touch or paused), and bigger webs mean more people and jobs. Click one to see who's there.
- **Use Excel and Nudge side by side.** Follow-up records (check-ins, nudges sent, *Leave alone*) are kept by Arachne, matched to people by name, so Excel saving its open copy can't wipe them. If your sheet also has dates for these, the later date wins.
- **They replied** and **+1 referral** go into Excel. While Excel has the file open they're held (and already shown in Nudge) and written as soon as you close it. If you changed that cell in Excel in the meantime, your Excel value wins. Editing a person's other details from Arachne still needs the file closed in Excel.
- **Who referred you for a job** is kept in the tracker's `Referred for` column, on the row of the person who referred you, e.g. `Process Engineer @ Intel; Yield Engineer @ TSMC` (Arachne adds the column the first time you use it). Record it from any side: the box at the top of a job's Overview, *Referred me for…* on a Nudge card, *＋ Referral* on a Network card, *Jobs they referred you for* in a person's window, or by typing in Excel. The board card then says who referred you.
  - In Excel, put one job per line or separate them with semicolons. You can leave out the company if it's the person's own, or type just part of the title or the job ID, as long as only one job on your board fits. Anything unclear stays as typed and isn't linked.
  - The `Referral` count goes up only when it's lower than the number of jobs listed, so someone at 20 stays at 20. Renaming a job on the board keeps its referrals.
- **Ctrl/Cmd+Z** on the Nudge page undoes Nudge changes first, including changes to the Excel file. History → *Backup* rolls the whole file back.
- Jobs and people are matched by company ("Apple" matches "Apple Inc."). A job's Overview shows who you've messaged there, and Nudge cards show how many jobs you're tracking at that company.
- The outreach parts need the desktop app; in a browser the page shows job nudges only.

## Where your data lives
Settings → **Open folder** takes you there. Default locations:
- Windows: `%APPDATA%\Arachne\`
- Mac: `~/Library/Application Support/Arachne/`
- Linux: `~/.config/Arachne/`

`arachne-data.json` is your data. `resumes/` holds your resume files (back this folder up along with the data file; the automatic `backups/` copies cover only the data file). `backups/` holds safety copies (one per launch, one every ~10 minutes of editing,
and one before any big deletion; newest 40 kept). `npm start` and the installed app share the same folder.

## Restore from a backup
Close Arachne, copy a file from `backups/` over `arachne-data.json`, reopen. If the data file is ever damaged,
the app restores the newest good backup by itself.

## Using it
- **Ctrl/Cmd+Z** undo, **Ctrl+Y** redo (also the ↶ ↷ buttons). **N** new job, **/** search.
- **Add a job from its link:** ＋ Add job → paste the posting's link → **🌐 Read posting** (or just press Enter). Arachne opens the page in a hidden window, reads it, and fills in the fields, using the site's own job data (title, company, location, pay, type, date posted) when the page has it. Pasting a bare link into the description box does the same.
  - LinkedIn job links are read from LinkedIn's public job page, so no sign-in is needed.
  - Eightfold career sites (`…/careers?pid=…`) are read through the site's own job feed.
  - Any other site that insists on sign-in opens in a window: sign in, close it, and Arachne reads the posting. You stay signed in for next time (Arachne keeps its own cookies, separate from your browser).
- **Bookmarklet:** Settings → drag "Save to Arachne" to your browser's bookmarks bar. On a job page click it,
  then in Arachne click **＋ Add job** → *Paste from bookmarklet*. (A bookmarklet saved under the old name still works.)
- Scanning is offline and rule-based (no AI). It fills title, company, location, salary, work type, skills, experience,
  education/GPA, responsibilities, qualifications, benefits, bonus/equity, visa/clearance, dates and job ID.
  Fields it can't find are outlined in orange. Check everything before saving.
- **Add job** → paste the posting's link and Arachne reads it. Some sites (Tesla, for example) may turn apps away: Arachne then keeps the link and
  gives you a button to open the posting in your browser. Copy the page, paste it in the box, and the fields fill in.
- Add a posting link to a job and open it from the 🔗 on the card or the **Open posting** button.
- **Columns:** *+ Column* adds one and ✎ edits it: name, color, position and what it **counts as** (Applied, Got a reply, Interviewing…), which the Dashboard rates use. Drag a column by its header to reorder. Follow-up warnings still look for a column named "Applied".
- **Dashboard rates** count every stage a job ever reached, read from its Activity log, so an interview still counts after the job is closed. Stages a job sat in for under 2 minutes are ignored, because clicking › passes through them.
- Dashboard → **Referred or cold** compares jobs someone referred you for with the rest (needs the Excel tracker). **Time in each stage** shows how long jobs usually stay before moving on, and which has waited longest.
- Dashboard → **Your web** shows how many jobs sit in each stage.
- Jobs from earlier versions load automatically; new fields just start empty.

## Updating the app
Replace `index.html` (or other files), run `npm run dist`, reinstall. Your data folder is untouched.

## Version notes
- v2.2: Nudge page: daily list of people to follow up with and saved jobs to apply to, clean-up of old unapplied jobs, reading and writing your Excel outreach tracker; outreach shown on each job; charts and presenting.
- v2.1: resume files stored inside the app (drag and drop), default resume, new versions, attach to many jobs, resume picker in Add job.
- v2.0: renamed to Arachne; new red/blue/white web theme, sidebar icons, flatter cards, "Your web" chart,
  new default stages (Saved, Applied, Screening, Interviewing, Offer, Closed) for fresh installs, automatic move of
  old JobHunt data.
- v1.2: job posting link.
- v1.1: richer scanner (responsibilities, qualifications, education/GPA, bonus/equity, visa/clearance, dates, job ID).
