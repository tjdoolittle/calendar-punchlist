/**
 * Calendar Punchlist
 * ------------------
 * Turns a shared Google Calendar into a daily checklist for each technician.
 * Runs entirely inside Google: a Google Sheet holds the settings and the log,
 * and this script serves a phone-friendly web app. No server, no AI, no cost.
 *
 * How a calendar event becomes a job:
 *   - The tech is found from a tag in the event title ("Smith Residence - TD",
 *     "[MR] Lake House Prewire") or, failing that, from the event's guests.
 *   - Each line of the event description becomes a checkbox.
 *     Lines like "Gate code: 1234" or "Phone: 555-0100" show as job info instead.
 *   - Rows on the Checklists tab add standard tasks when their keyword appears
 *     in the title or description ("Prewire", "Sonos", "Service call", ...).
 *   - Titles like "CJ Off" or "Mateo Out" become crew notes, not jobs.
 *   - Every check-off is written to the Log tab with who did it and when.
 *
 * Demo: while Settings > Calendar ID is "demo", jobs come from the Sample Jobs tab
 * instead of a calendar, so a fresh copy works right away. Punchlist > Remove demo
 * deletes that tab and its log entries.
 *
 * Setup: see README.md, or open the sheet and use Punchlist > Set up sheet.
 * License: MIT
 */

const SHEETS = { SETTINGS: 'Settings', TECHS: 'Techs', CHECKLISTS: 'Checklists', LOG: 'Log', SAMPLES: 'Sample Jobs' };
const DEMO_ID = 'demo';

const DEFAULT_SETTINGS = [
  ['Company name', 'My Company', 'Shown at the top of the app.'],
  ['Calendar ID', 'demo', 'demo = show the Sample Jobs tab (Punchlist > Remove demo when you are ready). Otherwise: Google Calendar > Settings > (your calendar) > Integrate calendar > Calendar ID. Blank = your main calendar.'],
  ['Time zone', '', 'Leave blank to use the sheet time zone (File > Settings).'],
  ['Tag position', 'either', 'Where the tech tag sits in event titles: end, start, or either.'],
  ['Match guests', 'yes', 'yes = if the title has no tag, assign the job to any tech invited as a guest.'],
  ['Status words', 'off, out, pto, vacation, sick, holiday, works, working, office, shop day', 'Titles with these words (and no notes) show as crew notes, not jobs.'],
  ['Info labels', 'address, phone, cell, contact, gate, gate code, door code, alarm, wifi, lockbox, parking, po, job #', 'Description lines starting "Label:" show as job info, not tasks.'],
  ['Show unassigned', 'yes', 'yes = jobs with no tech still appear on the All tab.']
];

const DEFAULT_TECHS = [
  ['Name', 'Tag', 'Other tags', 'Email', 'Role'],
  ['Alex Rivera', 'AR', 'ALEX', '', 'tech'],
  ['Jordan Lee', 'JL', 'JORDAN', '', 'tech'],
  ['Office', '', '', '', 'viewer']
];

const DEFAULT_CHECKLISTS = [
  ['Keyword', 'Task'],
  ['prewire', 'Walk the plan with the GC or homeowner'],
  ['prewire', 'Label both ends of every cable'],
  ['prewire', 'Photograph every wall before drywall'],
  ['trim', 'Test every jack and speaker before leaving'],
  ['service', 'Note the issue and the fix in the event'],
  ['service', 'Confirm the client is happy before leaving'],
  ['install', 'Update firmware on new gear'],
  ['install', 'Walk the client through the system'],
  ['install', 'Clean up and take final photos']
];

/* ------------------------------------------------------------------ */
/* Sheet menu and setup                                                */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Punchlist')
    .addItem('Set up sheet', 'setupSheet')
    .addItem('Test my calendar', 'testCalendar')
    .addSeparator()
    .addItem('Remove demo (use my calendar)', 'removeDemo')
    .addItem('Restore demo jobs', 'restoreDemo')
    .addSeparator()
    .addItem('How to publish the app', 'showPublishHelp')
    .addToUi();
}

/** Creates the Settings, Techs, Checklists and Log tabs if they are missing. Safe to run again. */
function setupSheet() {
  const ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, SHEETS.SETTINGS, [['Setting', 'Value', 'Help']].concat(DEFAULT_SETTINGS), [180, 320, 520]);
  ensureSheet_(ss, SHEETS.TECHS, DEFAULT_TECHS, [160, 80, 140, 240, 90]);
  ensureSheet_(ss, SHEETS.CHECKLISTS, DEFAULT_CHECKLISTS, [140, 420]);
  const log = ensureSheet_(ss, SHEETS.LOG, [['Timestamp', 'Job date', 'Event ID', 'Job', 'Task', 'Done', 'By']], [160, 100, 200, 220, 320, 60, 220]);
  log.getRange('B:B').setNumberFormat('@'); // keep job dates as plain text
  const settings = ss.getSheetByName(SHEETS.SETTINGS).getDataRange().getValues();
  const calRow = settings.find(r => String(r[0]).trim().toLowerCase() === 'calendar id');
  if (calRow && String(calRow[1]).trim().toLowerCase() === DEMO_ID) ensureSamples_(ss);
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  ss.setActiveSheet(ss.getSheetByName(SHEETS.SETTINGS));
  toast_('Tabs are ready. Fill in Settings and Techs, then use Punchlist > Test my calendar.');
}

function ensureSheet_(ss, name, rows, widths) {
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold').setBackground('#eef3f1');
  sh.setFrozenRows(1);
  (widths || []).forEach((w, i) => sh.setColumnWidth(i + 1, w));
  return sh;
}

/** Reads the next 7 days and reports what the app would show. Use it to check your setup. */
/* ------------------------------------------------------------------ */
/* Demo: sample jobs from a sheet tab                                  */
/* ------------------------------------------------------------------ */

const SAMPLE_JOBS = [
  ['Date', 'Start', 'End', 'Title', 'Location', 'Notes (one task per line)', 'Guests'],
  ['', '8:00 AM', '11:00 AM', 'Hartwell Residence Prewire - AR', '412 Magnolia Way',
    'Theater: 7.2.4 speaker wire + 2 HDMI to rack\nCat6 to every TV location (6)\nSmurf tube to the patio TV\nGate code: 4471', ''],
  ['', '12:30 PM', '3:00 PM', 'Delgado Service - AR', '1930 Ridge Rd',
    'Kitchen keypad not responding\nReplace batteries in 3 remotes\nAlarm: Client will disarm', ''],
  ['', '9:00 AM', '1:00 PM', '[JL] Okafor Media Room Install', '88 Brookline Ct',
    'Mount 85" TV and soundbar\nProgram remote: TV, cable, Apple TV\nContact: Ada, 555-0142', ''],
  ['', '2:00 PM', '4:00 PM', 'Brennan Residence (JL)', '64 Oak Hollow',
    'Wi-Fi drops in the primary bedroom\nCheck the AP in the attic\nWifi: Brennan-Home', ''],
  ['', '', '', 'Office Off', '', '', '']
];

/** Creates the Sample Jobs tab if it is missing. */
function ensureSamples_(ss) {
  if (ss.getSheetByName(SHEETS.SAMPLES)) return;
  const sh = ensureSheet_(ss, SHEETS.SAMPLES, SAMPLE_JOBS, [100, 90, 90, 260, 200, 380, 200]);
  sh.getRange('A:C').setNumberFormat('@');
  sh.getRange(2, 6, sh.getLastRow(), 1).setWrap(true);
  sh.getRange(1, 8).setValue('Blank date = shows every day. Blank start = all-day. These are demo jobs: Punchlist > Remove demo deletes this tab.')
    .setFontColor('#8a8a84').setFontStyle('italic');
}

/** Deletes the Sample Jobs tab and its log rows, and clears "demo" from Settings. */
function removeDemo() {
  const ui = SpreadsheetApp.getUi();
  const ok = ui.alert('Remove demo?',
    'This deletes the Sample Jobs tab and any check-offs logged on sample jobs. ' +
    'Your Techs and Checklists tabs are not touched (edit or delete the example rows yourself).\n\n' +
    'Then enter your calendar on the Settings tab.', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;

  const ss = SpreadsheetApp.getActive();
  const samples = ss.getSheetByName(SHEETS.SAMPLES);
  if (samples) ss.deleteSheet(samples);

  const log = ss.getSheetByName(SHEETS.LOG);
  if (log && log.getLastRow() > 1) {
    const ids = log.getRange(2, 3, log.getLastRow() - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]).indexOf(DEMO_ID + '-') === 0) log.deleteRow(i + 2);
  }

  const settings = ss.getSheetByName(SHEETS.SETTINGS);
  const rows = settings.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === 'calendar id') {
      if (String(rows[i][1]).trim().toLowerCase() === DEMO_ID) settings.getRange(i + 1, 2).setValue('');
      ss.setActiveSheet(settings);
      settings.getRange(i + 1, 2).activate();
    }
  }
  CacheService.getScriptCache().removeAll(['state_' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd')]);
  toast_('Demo removed. Paste your Calendar ID into the selected cell (blank = your main calendar), then run Test my calendar.');
}

/** Puts the Sample Jobs tab back and sets Calendar ID to demo. */
function restoreDemo() {
  const ss = SpreadsheetApp.getActive();
  ensureSamples_(ss);
  const settings = ss.getSheetByName(SHEETS.SETTINGS);
  const rows = settings.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === 'calendar id') settings.getRange(i + 1, 2).setValue(DEMO_ID);
  }
  toast_('Demo is back on. Calendar ID is set to "demo".');
}

/** Acts like a CalendarApp calendar, but reads the Sample Jobs tab. */
function sampleCalendar_(cfg) {
  return {
    getName: () => 'Sample Jobs tab (demo)',
    getEvents: (start, end) => {
      const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.SAMPLES);
      if (!sh || sh.getLastRow() < 2) return [];
      const tz = cfg.tz, out = [];
      const dayStart = new Date(start);
      while (dayStart < end) {
        const dayStr = Utilities.formatDate(dayStart, tz, 'yyyy-MM-dd');
        sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach((r, i) => {
          if (!String(r[3]).trim()) return;
          const d = r[0] instanceof Date ? Utilities.formatDate(r[0], SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(r[0]).trim();
          if (d && d !== dayStr) return;
          const base = Utilities.parseDate(dayStr + ' 00:00:00', tz, 'yyyy-MM-dd HH:mm:ss');
          const s = timeOfDay_(r[1]), e = timeOfDay_(r[2]);
          const allDay = s === null;
          const st = new Date(base.getTime() + (allDay ? 0 : s));
          const en = new Date(base.getTime() + (allDay ? 864e5 : (e === null ? s + 36e5 : e)));
          out.push({
            getId: () => DEMO_ID + '-' + (i + 2) + '-' + dayStr,
            getTitle: () => String(r[3]),
            getDescription: () => String(r[5] || ''),
            getLocation: () => String(r[4] || ''),
            isAllDayEvent: () => allDay,
            getStartTime: () => st,
            getEndTime: () => en,
            getGuestList: () => String(r[6] || '').split(',').map(x => x.trim()).filter(Boolean).map(x => ({ getEmail: () => x }))
          });
        });
        dayStart.setTime(dayStart.getTime() + 864e5);
      }
      return out;
    }
  };
}

/** "8:00 AM", "14:30" or a sheet time value -> milliseconds after midnight, or null if blank. */
function timeOfDay_(v) {
  if (v instanceof Date) return (v.getHours() * 60 + v.getMinutes()) * 6e4;
  const m = String(v).trim().match(/^(\d{1,2})(?::(\d{2}))?\s*([ap])?\.?m?\.?$/i);
  if (!m) return null;
  let h = +m[1] % 24;
  if (m[3]) h = (h % 12) + (/p/i.test(m[3]) ? 12 : 0);
  return (h * 60 + (+m[2] || 0)) * 6e4;
}

function testCalendar() {
  const cfg = loadConfig_();
  const cal = getCalendar_(cfg);
  const start = new Date(); start.setHours(0, 0, 0, 0);
  const end = new Date(start.getTime() + 7 * 864e5);
  const events = cal.getEvents(start, end);
  const counts = {};
  let unassigned = 0, crew = 0;
  events.forEach(ev => {
    const item = toItem_(ev, cfg);
    if (item.kind === 'crew') crew++;
    else if (!item.tech) unassigned++;
    else counts[item.tech] = (counts[item.tech] || 0) + 1;
  });
  const lines = cfg.techs.filter(t => t.tag).map(t => `${t.name} (${t.tag}): ${counts[t.tag] || 0} jobs`);
  SpreadsheetApp.getUi().alert(
    'Calendar test: ' + cal.getName(),
    `Found ${events.length} events in the next 7 days.\n\n${lines.join('\n')}\nNo tech found: ${unassigned}\nCrew notes: ${crew}\n\n` +
    'If a tech shows 0, check that their tag appears in event titles or that their email is on the event.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function showPublishHelp() {
  SpreadsheetApp.getUi().alert('Publish the app',
    '1. Extensions > Apps Script.\n' +
    '2. Deploy > New deployment > type: Web app.\n' +
    '3. Execute as: Me. Who has access: anyone in your organization (Workspace) or Anyone with Google account.\n' +
    '4. Click Deploy, copy the web app URL and send it to your techs.\n' +
    '5. On a phone, open the link and use Add to Home Screen.\n\n' +
    'After editing the code later, use Deploy > Manage deployments > Edit > New version so the link keeps working.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function toast_(msg) { SpreadsheetApp.getActive().toast(msg, 'Punchlist', 8); }

/* ------------------------------------------------------------------ */
/* Web app                                                             */
/* ------------------------------------------------------------------ */

function doGet() {
  const cfg = loadConfig_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle(cfg.company + ' Punchlist')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Called by the page. dateStr is "yyyy-MM-dd" in the app's time zone.
 * Returns everything the page needs for that day.
 */
function getPunchlist(dateStr) {
  const cfg = loadConfig_();
  const cal = getCalendar_(cfg);
  const day = parseDate_(dateStr, cfg.tz);
  const events = cal.getEvents(day, new Date(day.getTime() + 864e5));
  const state = loadState_(Utilities.formatDate(day, cfg.tz, 'yyyy-MM-dd'));

  const jobs = [], crew = [];
  events.forEach(ev => {
    const item = toItem_(ev, cfg);
    if (item.kind === 'crew') { crew.push(item); return; }
    if (!item.tech && !cfg.showUnassigned) return;
    item.tasks.forEach(t => { t.done = !!state[item.id + '|' + t.key]; });
    jobs.push(item);
  });
  jobs.sort((a, b) => (a.allDay === b.allDay ? a.start - b.start : a.allDay ? -1 : 1));

  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  const me = cfg.techs.find(t => t.email && t.email === email);
  return {
    company: cfg.company,
    demo: cfg.calendarId.toLowerCase() === DEMO_ID,
    date: Utilities.formatDate(day, cfg.tz, 'yyyy-MM-dd'),
    dateLabel: Utilities.formatDate(day, cfg.tz, 'EEE, MMM d'),
    techs: cfg.techs.filter(t => t.tag && t.role !== 'viewer').map(t => ({ tag: t.tag, name: t.name })),
    me: me && me.role !== 'viewer' ? me.tag : '',
    jobs: jobs,
    crew: crew.map(c => ({ text: c.title, tech: c.tech }))
  };
}

/** Called by the page when a box is checked or unchecked. */
function setTask(dateStr, eventId, jobTitle, taskKey, taskText, done) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const who = Session.getActiveUser().getEmail() || 'unknown';
    SpreadsheetApp.getActive().getSheetByName(SHEETS.LOG)
      .appendRow([new Date(), dateStr, eventId + '|' + taskKey, jobTitle, taskText, done ? 'yes' : 'no', who]);
    CacheService.getScriptCache().remove('state_' + dateStr);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/* ------------------------------------------------------------------ */
/* Config                                                              */
/* ------------------------------------------------------------------ */

function loadConfig_() {
  const ss = SpreadsheetApp.getActive();
  const settingsSheet = ss.getSheetByName(SHEETS.SETTINGS);
  if (!settingsSheet) throw new Error('Open the sheet and run Punchlist > Set up sheet first.');

  const s = {};
  settingsSheet.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) s[String(r[0]).trim().toLowerCase()] = String(r[1]).trim(); });
  const list = v => (v || '').split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
  const yes = v => /^(y|yes|true|1)$/i.test(v || '');

  const techs = ss.getSheetByName(SHEETS.TECHS).getDataRange().getValues().slice(1)
    .filter(r => r[0])
    .map(r => ({
      name: String(r[0]).trim(),
      tag: String(r[1]).trim().toUpperCase(),
      tags: [String(r[1])].concat(String(r[2]).split(',')).map(x => x.trim().toUpperCase()).filter(Boolean),
      email: String(r[3]).trim().toLowerCase(),
      role: (String(r[4]).trim().toLowerCase() || 'tech')
    }));

  const checklists = {};
  ss.getSheetByName(SHEETS.CHECKLISTS).getDataRange().getValues().slice(1).forEach(r => {
    const k = String(r[0]).trim().toLowerCase(), t = String(r[1]).trim();
    if (k && t) (checklists[k] = checklists[k] || []).push(t);
  });

  const statusWords = list(s['status words']);
  return {
    company: s['company name'] || 'Punchlist',
    calendarId: s['calendar id'] || '',
    tz: s['time zone'] || ss.getSpreadsheetTimeZone() || Session.getScriptTimeZone(),
    tagPosition: (s['tag position'] || 'either').toLowerCase(),
    matchGuests: s['match guests'] === undefined ? true : yes(s['match guests']),
    showUnassigned: s['show unassigned'] === undefined ? true : yes(s['show unassigned']),
    statusRe: statusWords.length ? new RegExp('\\b(' + statusWords.map(escapeRe_).join('|') + ')\\b', 'i') : null,
    infoLabels: list(s['info labels']),
    techs: techs,
    checklists: checklists
  };
}

function getCalendar_(cfg) {
  if (cfg.calendarId.toLowerCase() === DEMO_ID) return sampleCalendar_(cfg);
  if (!cfg.calendarId) return CalendarApp.getDefaultCalendar();
  let cal = CalendarApp.getCalendarById(cfg.calendarId);
  if (!cal) {
    const byName = CalendarApp.getCalendarsByName(cfg.calendarId);
    cal = byName && byName[0];
  }
  if (!cal) throw new Error('Calendar "' + cfg.calendarId + '" not found. The account that deployed the app must be able to see it (subscribe to it in Google Calendar first).');
  return cal;
}

/* ------------------------------------------------------------------ */
/* Turning an event into a job                                         */
/* ------------------------------------------------------------------ */

function toItem_(ev, cfg) {
  const title = ev.getTitle() || '(no title)';
  const rawDesc = ev.getDescription() || '';
  const parsed = parseTitle_(title, cfg);

  let tech = parsed.tech;
  if (!tech && cfg.matchGuests) {
    const guests = ev.getGuestList(true).map(g => g.getEmail().toLowerCase());
    const t = cfg.techs.find(x => x.email && x.tag && guests.indexOf(x.email) !== -1);
    if (t) tech = t.tag;
  }

  const lines = descToLines_(rawDesc);
  if (cfg.statusRe && cfg.statusRe.test(title) && !lines.length) {
    return { kind: 'crew', title: title, tech: tech };
  }

  const info = [], tasks = [], seen = {};
  const addTask = (text, source) => {
    const key = taskKey_(text);
    if (seen[key]) return;
    seen[key] = true;
    tasks.push({ key: key, text: text, source: source });
  };

  lines.forEach(line => {
    const m = line.match(/^([^:]{1,24}):\s*(.+)$/);
    if (m && cfg.infoLabels.indexOf(m[1].trim().toLowerCase()) !== -1) info.push({ label: m[1].trim(), value: m[2].trim() });
    else addTask(line, 'notes');
  });

  const hay = (title + ' ' + rawDesc).toLowerCase();
  Object.keys(cfg.checklists).forEach(k => {
    if (new RegExp('\\b' + escapeRe_(k)).test(hay)) cfg.checklists[k].forEach(t => addTask(t, k));
  });

  return {
    kind: 'job',
    id: ev.getId(),
    title: parsed.client || title,
    rawTitle: title,
    tech: tech || '',
    allDay: ev.isAllDayEvent(),
    start: ev.getStartTime().getTime(),
    end: ev.getEndTime().getTime(),
    time: ev.isAllDayEvent() ? 'All day' :
      Utilities.formatDate(ev.getStartTime(), cfg.tz, 'h:mm a') + ' to ' + Utilities.formatDate(ev.getEndTime(), cfg.tz, 'h:mm a'),
    location: ev.getLocation() || '',
    info: info,
    tasks: tasks
  };
}

/** Finds a tech tag at the end ("Smith - TD", "Smith TD", "Smith (TD)") or start ("TD: Smith", "[TD] Smith"). */
function parseTitle_(title, cfg) {
  const t = title.trim();
  const tryEnd = cfg.tagPosition !== 'start';
  const tryStart = cfg.tagPosition !== 'end';
  for (const tech of cfg.techs) {
    if (!tech.tag) continue;
    for (const tag of tech.tags) {
      const re = escapeRe_(tag);
      if (tryEnd) {
        const m = t.match(new RegExp('^(.*?\\S)[\\s\\-–—:|/]*[\\s\\-–—:|/(\\[]' + re + '[\\])]?\\s*$', 'i'));
        if (m) return { tech: tech.tag, client: m[1].replace(/[\s\-–—:|/]+$/, '').trim() };
      }
      if (tryStart) {
        const m = t.match(new RegExp('^[\\[(]?' + re + '[\\])]?(?:\\s*[-–—:|/]\\s*|\\s+)(.+)$', 'i'));
        if (m) return { tech: tech.tag, client: m[1].trim() };
      }
    }
  }
  return { tech: '', client: t };
}

/** Calendar descriptions can be plain text or HTML. Returns clean, non-empty lines. */
function descToLines_(desc) {
  const text = desc
    .replace(/<\s*br\s*\/?>/gi, '\n')
    .replace(/<\/\s*(p|div|li|h\d)\s*>/gi, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'");
  return text.split(/\r?\n/)
    .map(l => l.replace(/^\s*([-*•▪◦]|\[\s?[xX]?\s?\]|\d+[.)])\s*/, '').trim())
    .filter(l => l && !/^https?:\/\/\S+$/.test(l));
}

/* ------------------------------------------------------------------ */
/* Log / state                                                         */
/* ------------------------------------------------------------------ */

/** Latest done/undone value per task for one day, from the Log tab (cached for 60 seconds). */
function loadState_(dateStr) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('state_' + dateStr);
  if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.LOG);
  const state = {};
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(r => {
      const d = r[1] instanceof Date ? Utilities.formatDate(r[1], SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(r[1]);
      if (d === dateStr) state[r[2]] = r[5] === 'yes';
    });
  }
  try { cache.put('state_' + dateStr, JSON.stringify(state), 60); } catch (e) { /* too big to cache; fine */ }
  return state;
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function parseDate_(dateStr, tz) {
  if (!dateStr) dateStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  // Midnight in the app's time zone, whatever zone the script runs in.
  return Utilities.parseDate(dateStr + ' 00:00:00', tz, 'yyyy-MM-dd HH:mm:ss');
}

function taskKey_(text) {
  const s = text.toLowerCase().replace(/\s+/g, ' ').trim();
  let h = 0;
  for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) | 0;
  return (h >>> 0).toString(36);
}

function escapeRe_(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
