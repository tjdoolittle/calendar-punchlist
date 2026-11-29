# Calendar Punchlist

Turn a shared Google Calendar into a daily checklist for every technician.
Free, open source, and it runs entirely inside your own Google account:
no server, no subscription, no AI, and your client info never leaves Google.

**[Try the live demo](https://tjdoolittle.github.io/punchlist/demo/)** (sample data, works on your phone)

<p align="center"><img src="docs/screenshot.png" alt="Punchlist on a phone: a job with its gate code, tasks from the event notes, and standard prewire steps" ></p>

Built for AV, low-voltage and home automation crews, but it works for any team
that already schedules jobs on a Google Calendar: electricians, HVAC, cleaners,
landscapers, IT.

## How it works

You keep scheduling the way you do now. The app reads the calendar and turns
each event into a job card:

| On the calendar | In the app |
| --- | --- |
| Title `Hartwell Residence - AR` | Job goes on Alex's tab (tag at the end or start: `[AR] Hartwell`, `AR: Hartwell`, `Hartwell (AR)`) |
| No tag, but Alex is a guest on the event | Job goes on Alex's tab |
| Each line of the description | A checkbox |
| `Gate code: 4471`, `Phone: 555-0100` | Shown as job info, not a task |
| `prewire` in the title or notes | Your standard prewire checklist is added |
| Location | Tap to open in Maps |
| `Alex Off`, `Jordan Out` | A crew note at the top, not a job |

Every check-off is written to a **Log** tab in the sheet with the time and the
person's Google account, so the office can see what got done.

Everything is set up from the sheet. Adding a tech or a checklist is a new row,
not a code change.

## Set it up (about 10 minutes)

### Option A: copy the template

1. Open the [template sheet](https://docs.google.com/spreadsheets/d/119DZ1dY1v_5QpD0J1tNDg1fYo8OGmFG38Dh2mZ8dtzE/copy) and click **Make a copy**.
2. In your copy, wait for the **Punchlist** menu to appear (refresh if needed),
   then choose **Punchlist > Set up sheet** and approve the permissions.
3. Continue at step 4 below.

### Option B: paste the code yourself

1. Create a new Google Sheet in the account that can see your job calendar.
2. **Extensions > Apps Script.** Replace `Code.gs` with [`src/Code.gs`](src/Code.gs).
   Click **+ > HTML**, name it `Index`, and paste [`src/Index.html`](src/Index.html). Save.
3. Back in the sheet, refresh the page, then choose **Punchlist > Set up sheet**
   and approve the permissions.

### Try it first with sample jobs

A fresh sheet starts in demo mode: Calendar ID on the Settings tab is `demo`,
and the app shows the jobs on the **Sample Jobs** tab instead of a calendar.
You can deploy (step 8) and click through it on your phone before connecting
anything. Edit the sample rows to try your own title styles and notes
(blank date = every day, blank start = all-day).

When you're ready, choose **Punchlist > Remove demo (use my calendar)**. It
deletes the Sample Jobs tab and any check-offs logged on sample jobs, then
selects the Calendar ID cell for you. **Punchlist > Restore demo jobs** brings
it back.

### Then, for both options

4. **Settings tab:** enter your company name and the job calendar's ID
   (Google Calendar > Settings > your calendar > Integrate calendar), in place
   of `demo`. Leave it blank to use your main calendar.
5. **Techs tab:** one row per person: name, the tag you put in event titles,
   any other tags they go by, and their Google email. Set Role to `viewer`
   for office staff and managers who should see everything but have no tab.
6. **Checklists tab:** one row per task. Every task with the keyword `prewire`
   is added to any job that mentions "prewire".
7. **Punchlist > Test my calendar** shows how many jobs it found for each tech.
8. **Extensions > Apps Script > Deploy > New deployment > Web app.**
   - Execute as: **Me** (so techs don't need access to the calendar)
   - Who has access: **Anyone within your organization** on Google Workspace,
     or **Anyone with a Google account** on a personal Gmail
9. Send the web app link to your techs. On a phone, open it and choose
   **Add to Home Screen** so it opens like an app.

When a tech signs in with the email on the Techs tab, their own tab opens first.

## Settings reference

| Setting | What it does |
| --- | --- |
| Company name | Shown at the top of the app |
| Calendar ID | The calendar to read. An ID or the calendar's name. Blank = your main calendar. `demo` = the Sample Jobs tab |
| Time zone | Blank = the sheet's time zone |
| Tag position | `end`, `start`, or `either` |
| Match guests | `yes` assigns untagged jobs to any tech invited as a guest |
| Status words | Titles with these words and no notes become crew notes |
| Info labels | Description lines starting with these labels show as info |
| Show unassigned | `yes` shows jobs with no tech on the All tab |

## Updating the code

After changing the script, use **Deploy > Manage deployments > Edit (pencil) >
Version: New version > Deploy**. That keeps the same link, so nobody has to
re-add it to their home screen.

## Privacy

The app runs under the Google account that deployed it and reads one calendar.
Check-offs are stored in that account's sheet. Nothing is sent anywhere else,
and there are no analytics.

## Files

| File | Purpose |
| --- | --- |
| `src/Code.gs` | Reads the calendar and the sheet, serves the app, writes the log |
| `src/Index.html` | The phone app. Outside Google it runs in demo mode with sample jobs |
| `src/appsscript.json` | Apps Script manifest, for use with [clasp](https://github.com/google/clasp) |
| `docs/` | Screenshots for this README |

## License

MIT. Use it, change it, sell your install services with it.
Made by [Thomas Doolittle](https://tjdoolittle.github.io).
