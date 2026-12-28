/**
 * PUBLIC COPY, for reference only: family names, school, times, Wi-Fi name and IDs are placeholders.
 * The real script lives in the Apps Script editor. Do not paste this file over it.
 *
 * Fridge Dashboard – data endpoint (Google Apps Script)  · v3
 *
 * Returns JSON: today/tomorrow calendar events, meals, to-dos, shopping list,
 * countdowns, message, pack reminder, photos (with orientation + date taken).
 *
 * After pasting: Save → run setupForm() once (family quick-add form)
 * → Deploy → Manage deployments → Edit → New version → Deploy.
 */

// ---------- CONFIG (edit these) ----------
const CONFIG = {
  // One entry per calendar. Use either a calendar NAME (as shown in Google
  // Calendar's left sidebar) or its ID. Colour = that person's dot.
  // Run listCalendars() to see every calendar name and ID you have access to.
  CALENDARS: [
    { id: 'primary', color: '#F2A65A', who: 'Me' },                          // You
    { name: 'Family', color: '#E8E2D6', who: 'All' },                        // Family
    { name: 'School calendar', color: '#7FB3FF', who: 'Kids' },              // Kids' school
    // { name: 'Holidays in India', color: '#8FD3B6', who: 'All' },          // off: noisy
  ],

  // Google Drive folder ID for photo mode (the part after /folders/ in its URL).
  PHOTO_FOLDER_ID: '',   // blanked in the public repo: the real ID lives only in the Apps Script editor

  MAX_PHOTOS: 300,
  TASK_LISTS: ['Fridge', '@default'],   // Google Tasks lists shown under REMIND ('@default' = your main list)
  CACHE_SECONDS: 120,   // dashboard polls every 5 min; Sheet edits show within ~5–7 min
};
// -----------------------------------------

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'presence') {   // phones report Arrive / Leave (write-only key)
  const out = presence_(e);
  if (!/"error"/.test(out.getContent())) CacheService.getScriptCache().remove('payload');   // fresh presence on the next dashboard poll
    return out;
  }
  if (e && e.parameter && e.parameter.action === 'workout') {   // iPhone Shortcut: set the dashboard's next workout (write-only presence key)
    const wout = workoutSet_(e);
    if (!/"error"/.test(wout.getContent())) CacheService.getScriptCache().remove('payload');
    return wout;
  }
  if (e && e.parameter && e.parameter.action === 'cardio') {   // Apple Watch workout started / ended (write-only presence key)
    const cout = cardio_(e);
    if (!/"error"/.test(cout.getContent())) CacheService.getScriptCache().remove('payload');
    return cout;
  }
  if (e && e.parameter && e.parameter.action === 'family') return family_(e);   // iPhone widgets: read-only presence (separate key)
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('DASH_KEY');
  if (!key || !e || !e.parameter || e.parameter.key !== key) {
    return json_({ error: 'unauthorized' });
  }
  if (e.parameter.presencekey) return json_({ presenceKey: presenceKey_() });
  if (e.parameter.familykey) return json_({ familyKey: familyKey_() });   // dashboard-key holders can fetch the read-only family key   // dashboard-key holders can fetch the write-only presence key
  if (e.parameter.action === 'done') {   // desk Pad tick-off sheet: mark a task / list row / due item done (or &undo=1)
    const dout = done_(e);
    if (!/"error"/.test(dout.getContent())) CacheService.getScriptCache().remove('payload');
    return dout;
  }
  if (e.parameter.action === 'train') {   // panel: lift done / cardio minutes, add or undo
    const tout = train_(e);
    if (!/"error"/.test(tout.getContent())) CacheService.getScriptCache().remove('payload');
    return tout;
  }
  const cache = CacheService.getScriptCache();
  const hit = cache.get('payload');
  if (hit && !e.parameter.nocache) {
    return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
  }
  let payload;
  try {
    payload = JSON.stringify(build_());
  } catch (err) {
    return json_({ error: String(err) });
  }
  if (payload.length < 95000) cache.put('payload', payload, CONFIG.CACHE_SECONDS);
  return ContentService.createTextOutput(payload).setMimeType(ContentService.MimeType.JSON);
}

function build_() {
  const tz = Session.getScriptTimeZone();
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const now = new Date();
  const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const tomorrow = new Date(today.getTime() + 86400000);
  const dayAfter = new Date(today.getTime() + 2 * 86400000);

  const bdays = birthdays_(today, ss);

  return {
    v: 3,
    generatedAt: now.getTime(),
    today: withBirthdays_(events_(today, tomorrow, tz), bdays, 0, today),
    workout: workout_(ss),   // Liftin up-next, shown as its own line
    tomorrow: withBirthdays_(events_(tomorrow, dayAfter, tz), bdays, 1, tomorrow),   // workout is 'up next', shown once under Today
    meals: { today: mealFor_(ss, today, tz), tomorrow: mealFor_(ss, tomorrow, tz) },
    todos: listItems_(ss, 'todo'),
    shopping: listItems_(ss, 'buy'),
    countdowns: countdowns_(ss, today, bdays),
    message: setting_(ss, 'message'),
    presence: presenceList_(ss),
    pack: setting_(ss, 'pack'),
    photos: photos_(),
    tasks: tasks_(today, tomorrow),
    due: due_(ss, today),                 // household due list (Due tab)
    tick: tick_(ss, today, tomorrow),     // everything the Pad's tick-off sheet can mark done, with ids
    family: familyTime_(ss, now),         // hours the FAMILY members were home together, last 7 days (PresenceLog tab)
    kid1: kid1Time_(ss, now),             // one person's own hours at home, last 7 days
    training: training_(ss, now),         // LIFT + CARDIO widgets (Liftin and CardioLog tabs)
    panel: panelCfg_(ss),                 // personal page settings (Settings row panel_config), kept out of the public pages
    vo2: vo2_(ss),                        // VO2 max: now, start, goal (Settings tab)
    gym: gym_(ss, now),                   // gym.html taps, last 14 days (GymLog tab)
    deliveries: deliveries_(),            // today's out-for-delivery mails (Gmail)
  };
}

// ---------- Calendar ----------
function calendarFor_(c) {
  if (c.name) {
    const list = CalendarApp.getCalendarsByName(c.name);
    return list && list.length ? list[0] : null;
  }
  if (!c.id || c.id === 'primary') return CalendarApp.getDefaultCalendar();
  return CalendarApp.getCalendarById(c.id);
}

function events_(start, end, tz) {
  const out = [];
  const seen = {};
  CONFIG.CALENDARS.forEach(function (c) {
    const cal = calendarFor_(c);
    if (!cal) return;
    cal.getEvents(start, end).forEach(function (ev) {
      const k = ev.getId() + ev.getStartTime().getTime();
      if (seen[k]) return;          // same event shared across calendars
      seen[k] = true;
      const allDay = ev.isAllDayEvent();
      const p = splitWho_(ev.getTitle());
      out.push({
        title: p.title,
        who: p.who || c.who || '',
        allDay: allDay,
        start: ev.getStartTime().getTime(),
        end: ev.getEndTime().getTime(),
        time: allDay ? 'All day' : Utilities.formatDate(ev.getStartTime(), tz, 'h:mm'),
        color: c.color,
      });
    });
  });
  out.sort(function (a, b) {
    return (a.allDay ? 0 : 1) - (b.allDay ? 0 : 1) || a.start - b.start;
  });
  return out;
}

/** Run from the editor: logs every calendar you can see, with its ID. */
function listCalendars() {
  CalendarApp.getAllCalendars().forEach(function (c) {
    Logger.log(c.getName() + '  →  ' + c.getId());
  });
}

// ---------- Liftin workout (synced daily into Settings by a scheduled Claude task) ----------
// Settings rows: "workout" = Liftin's up-next routine name, "workout_synced" = date of last sync.
// Shown as a "Gym" row on today's and tomorrow's lists. Value "Rest" (or blank) hides it.
function withWorkout_(events, ss, dayStart) {
  const rows = rows_(ss, 'Settings');
  const get = function (k) {
    const r = rows.find(function (x) { return String(x.key).trim().toLowerCase() === k; });
    return r ? r.value : '';
  };
  const name = String(get('workout') || '').trim();
  if (!name || /^rest/i.test(name)) return events;
  const synced = get('workout_synced');
  const syncedAt = synced instanceof Date ? synced : new Date(String(synced));
  const stale = isNaN(syncedAt.getTime()) || (Date.now() - syncedAt.getTime()) > 3 * 86400000;
  const short = name.replace(/^day\s*\d+\s*[—–-]\s*/i, '');
  const color = (CONFIG.CALENDARS[0] && CONFIG.CALENDARS[0].color) || '#F2A65A';
  return [{
    who: 'Me', title: short + (stale ? ' (sync overdue)' : ''),
    allDay: true, start: dayStart.getTime(), end: dayStart.getTime() + 86400000,
    time: 'Gym', color: color,
  }].concat(events);
}

// Next Liftin workout as its own item: { title, stale } or null
function workout_(ss) {
  const rows = rows_(ss, 'Settings');
  const get = function (k) {
    const r = rows.find(function (x) { return String(x.key).trim().toLowerCase() === k; });
    return r ? r.value : '';
  };
  const name = String(get('workout') || '').trim();
  if (!name || /^rest/i.test(name)) return null;
  const synced = get('workout_synced');
  const syncedAt = synced instanceof Date ? synced : new Date(String(synced));
  const stale = isNaN(syncedAt.getTime()) || (Date.now() - syncedAt.getTime()) > 3 * 86400000;
  return { title: name.replace(/^day\s*\d+\s*[—–-]\s*/i, ''), stale: stale };
}

// "Name · Test" → who: Name, title: Test
function splitWho_(s) {
  const m = /^\s*([^·]{1,14}?)\s*·\s+(.+)$/.exec(String(s));
  return m ? { who: m[1].trim(), title: m[2].trim() } : { who: '', title: String(s) };
}

// ---------- Google Tasks (needs the "Tasks" advanced service) ----------
const TASK_SOON_DAYS = 7;   // Fridge-list tasks due within this many days show early, with a weekday prefix

function tasks_(today, tomorrow) {
  const out = { today: [], tomorrow: [], open: [], soon: [] };
  const soonRaw = [];
  if (typeof Tasks === 'undefined') return out;
  const tz = Session.getScriptTimeZone();
  const tKey = Utilities.formatDate(today, tz, 'yyyy-MM-dd');
  const mKey = Utilities.formatDate(tomorrow, tz, 'yyyy-MM-dd');
  const soonKey = Utilities.formatDate(new Date(today.getTime() + TASK_SOON_DAYS * 86400000), tz, 'yyyy-MM-dd');
  let lists = [];
  try { lists = Tasks.Tasklists.list({ maxResults: 100 }).items || []; } catch (e) { return out; }
  let defaultId = '';
  try { defaultId = Tasks.Tasklists.get('@default').id; } catch (e) {}
  const want = (CONFIG.TASK_LISTS || []).map(function (w) { return String(w).trim().toLowerCase(); });
  const seen = {};

  lists.forEach(function (l) {
    const name = String(l.title || '').trim().toLowerCase();
    const isFridge = name === 'fridge';
    const isDefault = want.indexOf('@default') >= 0 && l.id === defaultId;
    if (!isFridge && !isDefault && want.indexOf(name) < 0) return;
    let res;
    try { res = Tasks.Tasks.list(l.id, { showCompleted: false, showHidden: false, maxResults: 100 }); } catch (e) { return; }
    (res.items || []).forEach(function (t) {
      const text = String(t.title || '').trim();
      if (!text || seen[text.toLowerCase() + '|' + (t.due || '')]) return;
      seen[text.toLowerCase() + '|' + (t.due || '')] = true;
      if (!t.due) { if (isFridge) out.open.push(text); return; }   // undated: Fridge list only
      const d = String(t.due).slice(0, 10);
      if (d <= tKey) out.today.push(text);                          // overdue counts as today
      else if (d === mKey) out.tomorrow.push(text);
      else if (isFridge && d <= soonKey) soonRaw.push({ d: d, text: text });
    });
  });
  out.today = out.today.slice(0, 6);
  out.tomorrow = out.tomorrow.slice(0, 6);
  out.open = out.open.slice(0, 6);
  out.soon = soonRaw.sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : 0; }).slice(0, 6).map(function (x) {
    const p = x.d.split('-');
    return Utilities.formatDate(new Date(+p[0], +p[1] - 1, +p[2]), tz, 'EEE') + ' \u00b7 ' + x.text;
  });
  return out;
}

function fridgeListId_() {
  const lists = Tasks.Tasklists.list({ maxResults: 100 }).items || [];
  const f = lists.find(function (l) { return l.title === 'Fridge'; });
  return f ? f.id : Tasks.Tasklists.insert({ title: 'Fridge' }).id;
}

// ---------- Birthdays from Google Contacts (needs the "People" advanced service) ----------
// The "Birthdays" tab in the Sheet decides who shows: tick "Show on fridge".
// New contacts with birthdays are added to that tab automatically, unticked.
const BIRTHDAY_COUNTDOWN_DAYS = 14;
const BIRTHDAY_DEFAULT_ON = ['Kid One', 'Kid Two', 'Parent One', 'Parent Two'];
const MON3 = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function contactBirthdays_() {
  const list = [];
  const seen = {};
  let token = null;
  do {
    const res = People.People.Connections.list('people/me', { personFields: 'names,birthdays', pageSize: 1000, pageToken: token });
    (res.connections || []).forEach(function (p) {
      const b = (p.birthdays || []).map(function (x) { return x.date; }).find(function (d) { return d && d.month && d.day; });
      if (!b) return;
      const n = String(p.names && p.names[0] ? (p.names[0].displayName || p.names[0].givenName || '') : '').trim();
      const k = n.toLowerCase() + '|' + b.month + '|' + b.day;
      if (!n || seen[k]) return;          // same person saved twice
      seen[k] = true;
      list.push({ name: n, m: b.month, d: b.day, y: b.year || 0 });
    });
    token = res.nextPageToken;
  } while (token);
  return list;
}

function birthdayTab_(ss, list) {
  let sh = ss.getSheetByName('Birthdays');
  if (!sh) {
    sh = ss.insertSheet('Birthdays');
    sh.getRange(1, 1, 1, 3).setValues([['Name (as in Google Contacts)', 'Show on fridge', 'Birthday']]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const have = {};
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim().toLowerCase()] = true; });
  }
  const add = [];
  list.slice().sort(function (a, b) { return a.name.localeCompare(b.name); }).forEach(function (b) {
    const k = b.name.toLowerCase();
    if (have[k]) return;
    have[k] = true;
    const on = BIRTHDAY_DEFAULT_ON.some(function (x) { return x.toLowerCase() === k; });
    add.push([b.name, on, (b.d < 10 ? '0' : '') + b.d + ' ' + MON3[b.m - 1]]);
  });
  if (!add.length) return;
  const start = sh.getLastRow() + 1;
  sh.getRange(start, 3, add.length, 1).setNumberFormat('@');
  sh.getRange(start, 1, add.length, 3).setValues(add);
  const cb = sh.getRange(start, 2, add.length, 1);
  cb.insertCheckboxes();
  cb.setValues(add.map(function (r) { return [r[1]]; }));
  sh.autoResizeColumns(1, 3);
}

function birthdays_(today, ss) {
  if (typeof People === 'undefined') return [];
  const cache = CacheService.getScriptCache();
  let list = null;
  const hit = cache.get('bdays2');
  if (hit) list = JSON.parse(hit);
  if (!list) {
    list = contactBirthdays_();
    try { birthdayTab_(ss, list); } catch (e) { console.warn('Birthdays tab: ' + e); }
    cache.put('bdays2', JSON.stringify(list), 21600);   // re-read contacts every 6 h
  }
  const on = {};
  rows_(ss, 'Birthdays').forEach(function (r) {
    if (r['show on fridge'] === true) on[String(r['name (as in google contacts)']).trim().toLowerCase()] = true;
  });
  return list.filter(function (b) { return on[b.name.toLowerCase()]; }).map(function (b) {
    let next = new Date(today.getFullYear(), b.m - 1, b.d);
    if (next < today) next = new Date(today.getFullYear() + 1, b.m - 1, b.d);
    const age = b.y ? next.getFullYear() - b.y : 0;
    return {
      name: b.name, short: b.name.split(' ')[0],
      days: Math.round((next - today) / 86400000),
      age: age >= 1 && age <= 110 ? age : 0,          // ignore placeholder years
    };
  }).sort(function (a, b) { return a.days - b.days; });
}

/** Run once (or any time): re-reads contacts now and adds any new names to the Birthdays tab. */
function setupBirthdays() {
  CacheService.getScriptCache().remove('bdays2');
  CacheService.getScriptCache().remove('payload');
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const now = new Date();
  const shown = birthdays_(new Date(now.getFullYear(), now.getMonth(), now.getDate()), ss);
  Logger.log('Showing on fridge: ' + shown.map(function (b) { return b.short + ' (' + b.days + ' days)'; }).join(', '));
}

// Adds "Name's birthday" rows for day `offset` (0 = today, 1 = tomorrow), skipping ones the calendar already has
function withBirthdays_(events, bdays, offset, dayStart) {
  const rows = (bdays || []).filter(function (b) { return b.days === offset; }).filter(function (b) {
    const first = b.name.split(' ')[0].toLowerCase();
    return !events.some(function (e) { return /birthday/i.test(e.title) && e.title.toLowerCase().indexOf(first) >= 0; });
  }).map(function (b) {
    return {
      title: b.short + "'s birthday" + (b.age ? ' · turns ' + b.age : ''),
      who: 'All', allDay: true, start: dayStart.getTime(), end: dayStart.getTime() + 86400000,
      time: '🎂', color: '#E8E2D6',
    };
  });
  return rows.concat(events);
}

// ---------- Sheet helpers ----------
function rows_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const head = v.shift().map(function (h) { return String(h).trim().toLowerCase(); });
  return v
    .filter(function (r) { return r.some(function (x) { return x !== '' && x !== false; }); })
    .map(function (r) {
      const o = {};
      head.forEach(function (h, i) { o[h] = r[i]; });
      return o;
    });
}

function mealFor_(ss, date, tz) {
  const day = Utilities.formatDate(date, tz, 'EEE').toLowerCase();
  const row = rows_(ss, 'Meals').find(function (r) {
    return String(r.day).trim().toLowerCase().slice(0, 3) === day;
  });
  if (!row) return null;
  return {
    breakfast: String(row.breakfast || ''),
    lunch: String(row['lunch box'] || ''),
    dinner: String(row.dinner || ''),
    prep: String(row.prep || ''),
  };
}

function listItems_(ss, type) {
  return rows_(ss, 'Lists')
    .filter(function (r) {
      return String(r.type).trim().toLowerCase() === type && r.done !== true;
    })
    .map(function (r) { return String(r.item); })
    .slice(0, 6);
}

// Countdowns = upcoming one-off events on the Family calendar (next 90 days)
// plus any rows in the Countdowns tab. Recurring events are skipped so a weekly
// class doesn't crowd out tests. Today's events are left to the Today list.
const COUNTDOWN_CALENDAR = 'Family';
const COUNTDOWN_DAYS = 90;

function countdowns_(ss, today, bdays) {
  const out = [];
  const seen = {};
  const add = function (label, d) {
    const day = new Date(d.getFullYear(), d.getMonth(), d.getDate());
    const days = Math.round((day - today) / 86400000);
    const k = label.toLowerCase() + '|' + days;
    if (days < 0 || seen[k]) return;
    seen[k] = true;
    out.push({ label: label, days: days });
  };
  try {
    const cal = calendarFor_({ name: COUNTDOWN_CALENDAR });
    if (cal) {
      const from = new Date(today.getTime() + 86400000);
      const to = new Date(today.getTime() + COUNTDOWN_DAYS * 86400000);
      cal.getEvents(from, to).forEach(function (ev) {
        if (ev.isRecurringEvent()) return;
        add(ev.getTitle(), ev.getStartTime());
      });
    }
  } catch (err) {
    console.warn('Countdown calendar read failed: ' + err);
  }
  rows_(ss, 'Countdowns').forEach(function (r) {
    if (r.date instanceof Date) add(String(r.event), r.date);
  });
  (bdays || []).forEach(function (b) {
    if (b.days >= 1 && b.days <= BIRTHDAY_COUNTDOWN_DAYS) add(b.short + "'s birthday", new Date(today.getTime() + b.days * 86400000));
  });
  return out.sort(function (a, b) { return a.days - b.days; }).slice(0, 8);
}

function setting_(ss, key) {
  const row = rows_(ss, 'Settings').find(function (r) {
    return String(r.key).trim().toLowerCase() === key;
  });
  return row ? String(row.value || '') : '';
}

// Personal settings for the panel pages (people, home area, usual times, places, goals): one JSON value in Settings row panel_config.
function panelCfg_(ss) {
  try { return JSON.parse(setting_(ss, 'panel_config')); } catch (err) { console.warn('panel_config', err); return null; }
}

// VO2 max for the desk panel: Settings rows vo2 (update monthly), vo2_from, vo2_goal. Null hides it.
function vo2_(ss) {
  const v = parseFloat(setting_(ss, 'vo2')), from = parseFloat(setting_(ss, 'vo2_from')), goal = parseFloat(setting_(ss, 'vo2_goal'));
  return v > 0 && from > 0 && goal > from ? { v: v, from: from, goal: goal } : null;
}

// ---------- Photos ----------
// With the "Drive API" service enabled (Services → + → Drive API), photos carry
// orientation and the date they were taken. Without it, they still work, just
// without captions and with every photo treated as landscape.
function photos_() {
  if (!CONFIG.PHOTO_FOLDER_ID) return [];
  try {
    if (typeof Drive !== 'undefined') return photosRich_();
  } catch (err) {
    console.warn('Drive API failed, falling back: ' + err);
  }
  const it = DriveApp.getFolderById(CONFIG.PHOTO_FOLDER_ID).getFiles();
  const out = [];
  while (it.hasNext() && out.length < CONFIG.MAX_PHOTOS) {
    const f = it.next();
    if (f.getMimeType().indexOf('image/') === 0) out.push({ id: f.getId() });
  }
  return out;
}

function photosRich_() {
  const out = [];
  let token = null;
  do {
    const res = Drive.Files.list({
      q: "'" + CONFIG.PHOTO_FOLDER_ID + "' in parents and trashed = false and mimeType contains 'image/'",
      fields: 'nextPageToken, files(id, imageMediaMetadata(width, height, rotation, time))',
      pageSize: 200,
      pageToken: token,
    });
    (res.files || []).forEach(function (f) {
      const m = f.imageMediaMetadata || {};
      let w = m.width || 0, h = m.height || 0;
      if (m.rotation === 1 || m.rotation === 3) { const t = w; w = h; h = t; }
      let taken = '';
      if (m.time && /^\d{4}:\d{2}/.test(m.time)) taken = m.time.slice(0, 4) + '-' + m.time.slice(5, 7) + (/^\d{4}:\d{2}:\d{2}/.test(m.time) ? '-' + m.time.slice(8, 10) : '');
      out.push({ id: f.id, w: w, h: h, t: taken });
    });
    token = res.nextPageToken;
  } while (token && out.length < CONFIG.MAX_PHOTOS);
  return out.slice(0, CONFIG.MAX_PHOTOS);
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- Family quick-add form ----------
// Branching form: buy / to-do / reminder / test-or-event. Re-running setupForm()
// rebuilds the questions on the SAME form, so the shared link never changes.
const Q_KIND = 'What are you adding?';
const Q_ITEM = 'What is it?';
const Q_EVENT = 'Name of the test or event';
const Q_DATE = 'Date';
const Q_WHO = 'Whose is it? (optional)';
const Q_TYPE = 'Kind';
const Q_REM = 'Remind about';
const Q_REM_DATE = 'On which day?';

function setupForm() {
  const props = PropertiesService.getScriptProperties();
  let form;
  const existing = props.getProperty('FORM_ID');
  if (existing) {
    form = FormApp.openById(existing);
    form.getItems().forEach(function (it) { form.deleteItem(it); });
  } else {
    form = FormApp.create('Add to fridge');
    props.setProperty('FORM_ID', form.getId());
  }
  form.setTitle('Add to fridge')
      .setDescription('Adds something to the fridge dashboard. It shows up within a few minutes.')
      .setConfirmationMessage('Added! It will show on the fridge in a few minutes.')
      .setShowLinkToRespondAgain(true)
      .setCollectEmail(false)
      .setProgressBar(false);

  const kind = form.addMultipleChoiceItem().setTitle(Q_KIND).setRequired(true);

  const itemPage = form.addPageBreakItem().setTitle('Shopping or to-do');
  form.addTextItem().setTitle(Q_ITEM).setRequired(true);

  const eventPage = form.addPageBreakItem().setTitle('Test or event')
      .setHelpText('It appears as a countdown on the fridge and on the Family calendar for that day.');
  form.addTextItem().setTitle(Q_EVENT).setHelpText('e.g. Physics unit test, Annual day, Science project due').setRequired(true);
  form.addDateItem().setTitle(Q_DATE).setRequired(true);
  form.addTextItem().setTitle(Q_WHO).setHelpText('Your name, or leave blank for the whole family');
  form.addMultipleChoiceItem().setTitle(Q_TYPE).setChoiceValues(['Test', 'Event', 'Deadline', 'Birthday']).setRequired(true);

  const remPage = form.addPageBreakItem().setTitle('Reminder')
      .setHelpText('Shows under REMIND on the fridge on that day (and the evening before, under Tomorrow).');
  form.addTextItem().setTitle(Q_REM).setHelpText('e.g. Carry sports shoes, Pay school fee').setRequired(true);
  form.addDateItem().setTitle(Q_REM_DATE).setRequired(true);

  // A page break's goTo = where to go after the section BEFORE it.
  eventPage.setGoToPage(FormApp.PageNavigationType.SUBMIT);   // after shopping/to-do → submit
  remPage.setGoToPage(FormApp.PageNavigationType.SUBMIT);     // after test/event → submit
  kind.setChoices([
    kind.createChoice('Something to buy', itemPage),
    kind.createChoice('A to-do', itemPage),
    kind.createChoice('A reminder (with a date)', remPage),
    kind.createChoice('A test or event', eventPage),
  ]);

  fridgeListId_();   // make sure the "Fridge" task list exists

  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'fridgeFormSubmit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('fridgeFormSubmit').forForm(form).onFormSubmit().create();
  Logger.log('Form link (unchanged): ' + form.getPublishedUrl());
}

function fridgeFormSubmit(e) {
  const a = {};
  e.response.getItemResponses().forEach(function (r) { a[r.getItem().getTitle()] = r.getResponse(); });
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const kind = String(a[Q_KIND] || a['Type'] || '');
  const ymd = function (s) { return /^(\d{4})-(\d{2})-(\d{2})/.exec(String(s || '')); };

  if (/test or event/i.test(kind)) {
    const name = String(a[Q_EVENT] || '').trim();
    const m = ymd(a[Q_DATE]);
    if (!name || !m) return;
    const date = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
    const who = String(a[Q_WHO] || '').trim();
    const label = (who ? who + ' · ' : '') + name;
    try {
      const cal = calendarFor_({ name: COUNTDOWN_CALENDAR }) || CalendarApp.getDefaultCalendar();
      cal.createAllDayEvent(label, date, { description: 'Added from the fridge form (' + (a[Q_TYPE] || 'Event') + ')' });
    } catch (err) {
      console.warn('Calendar add failed: ' + err);
    }
  } else if (/reminder/i.test(kind)) {
    const what = String(a[Q_REM] || '').trim();
    const m = ymd(a[Q_REM_DATE]);
    if (!what || !m) return;
    Tasks.Tasks.insert({ title: what, due: m[1] + '-' + m[2] + '-' + m[3] + 'T00:00:00.000Z' }, fridgeListId_());
  } else {
    const what = String(a[Q_ITEM] || a['What?'] || '').trim();
    if (!what) return;
    const type = /buy/i.test(kind) ? 'buy' : 'todo';
    ss.getSheetByName('Lists').appendRow([what, type, false]);
  }
  CacheService.getScriptCache().remove('payload');   // show it on the next poll
}

// ---------- One-time setup (already done) ----------
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('DASH_KEY')) {
    props.setProperty('DASH_KEY', Utilities.getUuid().replace(/-/g, ''));
  }
  makeTab_(ss, 'Meals', ['Day', 'Breakfast', 'Lunch box', 'Dinner', 'Prep'], [
    ['Mon', 'Idli', 'Lemon rice', 'Dal, rice, beans fry', ''],
    ['Tue', 'Upma', 'Chapati, sabzi', 'Sambar, rice', ''],
    ['Wed', 'Dosa', 'Curd rice', 'Rajma, rice', 'Soak rajma tonight'],
    ['Thu', 'Poha', 'Veg pulao', 'Rajma chawal', ''],
    ['Fri', 'Pesarattu', 'Curd rice', 'Dal, jeera rice, bhindi fry', 'Soak moong dal tonight'],
    ['Sat', 'Puri, aloo', '', 'Biryani', ''],
    ['Sun', 'Pongal', '', 'Something light', ''],
  ]);
  makeTab_(ss, 'Lists', ['Item', 'Type', 'Done'], [
    ['Pay internet bill', 'todo', false],
    ['Curd', 'buy', false],
  ]);
  const lists = ss.getSheetByName('Lists');
  lists.getRange('C2:C500').insertCheckboxes();
  lists.getRange('B2:B500').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['todo', 'buy'], true).build()
  );
  makeTab_(ss, 'Countdowns', ['Event', 'Date'], [['Unit test', new Date(Date.now() + 14 * 86400000)]]);
  ss.getSheetByName('Countdowns').getRange('B2:B200').setNumberFormat('d mmm yyyy');
  makeTab_(ss, 'Settings', ['Key', 'Value'], [['message', 'Proud of you, champ!'], ['pack', 'Hall ticket, umbrella']]);
  const blank = ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  Logger.log('YOUR KEY: ' + props.getProperty('DASH_KEY'));
}

function makeTab_(ss, name, header, sample) {
  if (ss.getSheetByName(name)) return;
  const sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
  if (sample.length) sh.getRange(2, 1, sample.length, header.length).setValues(sample);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, header.length);
}

/** Logs exactly what the dashboard receives. */
function test() {
  Logger.log(JSON.stringify(build_(), null, 2));
}

function showKey() {
  Logger.log(PropertiesService.getScriptProperties().getProperty('DASH_KEY'));
}

/** Diagnostic: run from the editor to list every task list and open task with its due date. */
function debugTasks() {
  const lists = Tasks.Tasklists.list({ maxResults: 100 }).items || [];
  Logger.log('Task lists: ' + lists.map(function (l) { return '"' + l.title + '"'; }).join(', '));
  lists.forEach(function (l) {
    const res = Tasks.Tasks.list(l.id, { showCompleted: false, showHidden: false, maxResults: 100 });
    (res.items || []).forEach(function (t) { Logger.log('[' + l.title + '] ' + t.title + '   due=' + (t.due || 'none')); });
  });
}

// ---------- Family presence (iPhone Shortcuts: Arrive / Leave automations) ----------
// Each phone calls:  <web app URL>?action=presence&pkey=<PRESENCE KEY>&person=Name&place=School&event=arrive
// The presence key is write-only: it cannot read the dashboard. Only each person's latest state is kept (no history).
// event=leave marks someone as on the way; event=clear removes them from the fridge.
function presence_(e) {
  const p = e.parameter || {};
  const key = PropertiesService.getScriptProperties().getProperty('PRESENCE_KEY');
  if (!key || p.pkey !== key) return json_({ error: 'unauthorized' });
  const clean = function (s, n) { return String(s || '').replace(/[^A-Za-z0-9 .'&-]/g, '').trim().slice(0, n); };
  const person = clean(p.person, 24), place = clean(p.place, 32);
  const ev0 = String(p.event || '').trim().toLowerCase();   // accept Leave / LEAVE from hand-typed Shortcut links
  const event = ev0 === 'leave' ? 'leave' : ev0 === 'clear' ? 'clear' : 'arrive';
  if (!person || (!place && event !== 'clear')) return json_({ error: 'person and place are required' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    let sh = ss.getSheetByName('Presence');
    if (!sh) { sh = ss.insertSheet('Presence'); sh.appendRow(['Person', 'Place', 'Event', 'Time']); sh.setFrozenRows(1); }
    const rows = sh.getDataRange().getValues();
    let r = -1;
    for (let i = 1; i < rows.length; i++) if (String(rows[i][0]).toLowerCase() === person.toLowerCase()) { r = i; break; }
    // Out-of-order guard (CarPlay 'Driving' + late geofences): a 'leave' only counts if the person is currently AT that place.
    // e.g. a late Leave Home must not overwrite Driving; CarPlay disconnecting after Arrive Home must not overwrite Home.
    // Exception: a Driving row older than 90 min (60 min drive + 30 min buffer; CarPlay disconnect missed) no longer blocks anything.
    if (event === 'leave' && r > 0 && String(rows[r][2]) === 'arrive' && String(rows[r][1]).toLowerCase() !== place.toLowerCase()) {
      const curDriving = /\bdriving\b/i.test(String(rows[r][1])), ageH = (Date.now() - new Date(rows[r][3]).getTime()) / 3600e3;
      if (!(curDriving && ageH > 1.5)) return json_({ ok: true, ignored: true, person: person, current: String(rows[r][1]) });
    }
    // Wi-Fi blip guard (28 Dec 2026): home is reported by Wi-Fi joins/leaves, so a short drop sends arrive + leave seconds apart and
    // the leave can land last and stick. Ignore a home 'leave' within 3 min of that arrive. A real exit is corrected by the next report (Driving, School...).
    const HOME_BLIP_MS = 3 * 60e3;
    if (event === 'leave' && r > 0 && String(rows[r][2]) === 'arrive' && /^\s*home\b/i.test(place)) {
      const sinceMs = Date.now() - new Date(rows[r][3]).getTime();
      if (String(rows[r][1]).toLowerCase() === place.toLowerCase() && sinceMs >= 0 && sinceMs < HOME_BLIP_MS) return json_({ ok: true, ignored: true, person: person, current: String(rows[r][1]) });
    }
    if (event === 'clear') { if (r > 0) sh.getRange(r + 1, 1, 1, 4).clearContent(); }
    else if (r > 0) sh.getRange(r + 1, 1, 1, 4).setValues([[person, place, event, new Date()]]);
    else sh.appendRow([person, place, event, new Date()]);
    logPresence_(ss, person, place, event);   // history for the family-time ring
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('payload');
  return json_({ ok: true, person: person, place: place, event: event });
}

function presenceList_(ss) {
  const sh = ss.getSheetByName('Presence');
  if (!sh || sh.getLastRow() < 2) return [];
  schoolFill_(ss, sh);   // optional gap filler: see SCHOOL_FILL
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) { return { who: String(r[0]), place: String(r[1]), event: String(r[2] || 'arrive'), at: r[3] instanceof Date ? r[3].getTime() : 0 }; });
}

function presenceKey_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('PRESENCE_KEY')) props.setProperty('PRESENCE_KEY', Utilities.getUuid().replace(/-/g, ''));
  return props.getProperty('PRESENCE_KEY');
}

// ---------- Family widget (iPhone, Scriptable): read-only presence with its own key ----------
function family_(e) {
  const p = (e && e.parameter) || {};
  const key = PropertiesService.getScriptProperties().getProperty('FAMILY_KEY');
  if (!key || p.rkey !== key) return json_({ error: 'unauthorized' });
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  return json_({ presence: presenceList_(ss) });
}

function familyKey_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('FAMILY_KEY')) props.setProperty('FAMILY_KEY', Utilities.getUuid().replace(/-/g, ''));
  return props.getProperty('FAMILY_KEY');
}


// ---------- Manual workout update (iPhone Shortcut "Gym done") ----------
// Shortcut calls: <web app URL>?action=workout&pkey=<PRESENCE KEY>&title=<next session name>
// Writes Settings rows "workout" (name) and "workout_synced" (now). Replaces the Liftin scheduled sync.
function workoutSet_(e) {
  const p = e.parameter || {};
  const pk = PropertiesService.getScriptProperties().getProperty('PRESENCE_KEY');
  if (!pk || p.pkey !== pk) return json_({ error: 'unauthorized' });
  const title = String(p.title || '').replace(/[^A-Za-z0-9 .,'&()\/+\-\u2013\u2014]/g, '').trim().slice(0, 60);
  if (!title) return json_({ error: 'title is required' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    const sh = ss.getSheetByName('Settings');
    if (!sh) return json_({ error: 'no Settings sheet' });
    const v = sh.getDataRange().getValues();
    const head = v[0].map(function (h) { return String(h).trim().toLowerCase(); });
    const kc = head.indexOf('key'), vc = head.indexOf('value');
    if (kc < 0 || vc < 0) return json_({ error: 'Settings needs key and value columns' });
    const put = function (name, val) {
      for (let r = 1; r < v.length; r++) {
        if (String(v[r][kc]).trim().toLowerCase() === name) { sh.getRange(r + 1, vc + 1).setValue(val); return; }
      }
      const row = new Array(head.length).fill('');
      row[kc] = name; row[vc] = val;
      sh.appendRow(row);
    };
    put('workout', title);
    put('workout_synced', new Date());
    logGym_(ss, title);   // gym days for the panel's 14-day ring
    return json_({ ok: true, workout: title });
  } finally {
    lock.releaseLock();
  }
}


// ---------- Household due list (Due tab) + tick-off from the desk Pad (25 Nov 2026) ----------
// Due tab columns: Item | Emoji | Every (days) | Last done | Show days before | Previous done (kept by the script, for undo).
// An item shows on the panels from "Show days before" days ahead of its due date (default 3). A blank "Last done" hides it.
// The tab is created with sample rows the first time the dashboard loads.
const DUE_HEAD = ['Item', 'Emoji', 'Every (days)', 'Last done', 'Show days before', 'Previous done'];

function dueSheet_(ss) {
  let sh = ss.getSheetByName('Due');
  if (!sh) {
    sh = ss.insertSheet('Due');
    sh.getRange(1, 1, 1, DUE_HEAD.length).setValues([DUE_HEAD]).setFontWeight('bold');
    sh.getRange(2, 1, 5, 5).setValues([
      ['Gas cylinder booking', '🔥', 45, '', 5],
      ['RO filter change', '💧', 180, '', 7],
      ['AC service', '❄️', 180, '', 7],
      ['Car service', '🚗', 180, '', 7],
      ['Car insurance renewal', '📄', 365, '', 14],
    ]);
    sh.getRange('D2:D200').setNumberFormat('d mmm yyyy');
    sh.getRange('F2:F200').setNumberFormat('d mmm yyyy');
    sh.setFrozenRows(1);
    sh.autoResizeColumns(1, DUE_HEAD.length);
  }
  return sh;
}

// [{ id: 'row|item', item, emoji, days (to due date; negative = overdue), lead }], soonest first
function due_(ss, today) {
  const sh = dueSheet_(ss), out = [];
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(function (r, i) {
    const item = String(r[0] || '').trim(), every = Number(r[2]), last = r[3];
    if (!item || !(every > 0) || !(last instanceof Date)) return;
    const next = new Date(last.getFullYear(), last.getMonth(), last.getDate() + every);
    const lead = (r[4] === '' || r[4] == null || isNaN(Number(r[4]))) ? 3 : Number(r[4]);
    out.push({ id: (i + 2) + '|' + item, item: item, emoji: String(r[1] || ''), days: Math.round((next - today) / 86400000), lead: lead });
  });
  return out.sort(function (a, b) { return a.days - b.days; });
}

// Everything the Pad can tick off: [{ k: 'task'|'list'|'due', id, text, g: group, wn?: when }]
function tick_(ss, today, tomorrow) {
  const out = [], tz = Session.getScriptTimeZone();
  const fmt = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
  const tKey = fmt(today), mKey = fmt(tomorrow), wKey = fmt(new Date(today.getTime() + TASK_SOON_DAYS * 86400000));
  // Google Tasks: the same lists tasks_() reads
  if (typeof Tasks !== 'undefined') {
    try {
      const lists = Tasks.Tasklists.list({ maxResults: 100 }).items || [];
      let defaultId = '';
      try { defaultId = Tasks.Tasklists.get('@default').id; } catch (e) {}
      const want = (CONFIG.TASK_LISTS || []).map(function (w) { return String(w).trim().toLowerCase(); });
      lists.forEach(function (l) {
        const name = String(l.title || '').trim().toLowerCase(), isFridge = name === 'fridge';
        if (!isFridge && !(want.indexOf('@default') >= 0 && l.id === defaultId) && want.indexOf(name) < 0) return;
        let res;
        try { res = Tasks.Tasks.list(l.id, { showCompleted: false, showHidden: false, maxResults: 100 }); } catch (e) { return; }
        (res.items || []).forEach(function (t) {
          const text = String(t.title || '').trim();
          if (!text) return;
          const d = t.due ? String(t.due).slice(0, 10) : '';
          const g = !d ? (isFridge ? 'To-do' : '') : d <= tKey ? 'Today' : d === mKey ? 'Tomorrow' : (isFridge && d <= wKey) ? 'This week' : '';
          if (g) out.push({ k: 'task', id: l.id + '|' + t.id, text: text, g: g });
        });
      });
    } catch (e) { console.warn('tick tasks: ' + e); }
  }
  // Lists tab (to-dos and shopping)
  const sh = ss.getSheetByName('Lists');
  if (sh && sh.getLastRow() > 1) {
    const v = sh.getDataRange().getValues(), head = v[0].map(function (h) { return String(h).trim().toLowerCase(); });
    const ic = head.indexOf('item'), tc = head.indexOf('type'), dc = head.indexOf('done');
    if (ic >= 0 && tc >= 0 && dc >= 0) {
      for (let r = 1; r < v.length; r++) {
        const item = String(v[r][ic] || '').trim(), type = String(v[r][tc] || '').trim().toLowerCase();
        if (!item || v[r][dc] === true || (type !== 'buy' && type !== 'todo')) continue;
        out.push({ k: 'list', id: (r + 1) + '|' + item, text: item, g: type === 'buy' ? 'Shopping' : 'To-do' });
      }
    }
  }
  // Due tab: only what is showing on the panels
  due_(ss, today).filter(function (d) { return d.days <= d.lead; }).forEach(function (d) {
    out.push({ k: 'due', id: d.id, text: d.item, g: 'Due', wn: d.days < 0 ? 'late' : d.days === 0 ? 'today' : 'in ' + d.days + (d.days === 1 ? ' day' : ' days') });
  });
  return out.slice(0, 40);
}

// ?action=done&key=<dashboard key>&k=task|list|due&id=<id from tick>[&undo=1]
function done_(e) {
  const p = e.parameter || {}, k = String(p.k || ''), id = String(p.id || ''), undo = !!p.undo;
  const bar = id.indexOf('|');
  if (bar < 1) return json_({ error: 'bad id' });
  const a = id.slice(0, bar), b = id.slice(bar + 1);
  if (k === 'task') {
    if (typeof Tasks === 'undefined') return json_({ error: 'Tasks service is off' });
    try { Tasks.Tasks.patch(undo ? { status: 'needsAction', completed: null } : { status: 'completed' }, a, b); }
    catch (err) { return json_({ error: String(err) }); }
    return json_({ ok: true, k: k, undo: undo });
  }
  const row = parseInt(a, 10);
  if (!(row >= 2)) return json_({ error: 'bad id' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    if (k === 'list') {
      const sh = ss.getSheetByName('Lists');
      if (!sh) return json_({ error: 'no Lists sheet' });
      const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim().toLowerCase(); });
      const ic = head.indexOf('item'), dc = head.indexOf('done');
      if (ic < 0 || dc < 0) return json_({ error: 'Lists needs Item and Done columns' });
      if (row > sh.getLastRow() || String(sh.getRange(row, ic + 1).getValue()).trim() !== b) return json_({ error: 'item moved; reload' });
      sh.getRange(row, dc + 1).setValue(!undo);
      return json_({ ok: true, k: k, undo: undo });
    }
    if (k === 'due') {
      const sh = dueSheet_(ss);
      if (row > sh.getLastRow() || String(sh.getRange(row, 1).getValue()).trim() !== b) return json_({ error: 'item moved; reload' });
      const lastC = sh.getRange(row, 4), prevC = sh.getRange(row, 6);
      if (undo) { lastC.setValue(prevC.getValue()); prevC.clearContent(); }
      else { prevC.setValue(lastC.getValue()); const n = new Date(); lastC.setValue(new Date(n.getFullYear(), n.getMonth(), n.getDate())); }
      return json_({ ok: true, k: k, undo: undo });
    }
    return json_({ error: 'unknown kind' });
  } finally {
    lock.releaseLock();
  }
}


// ---------- Desk panel extras (20 Dec 2026): family time, gym days, deliveries ----------
// PresenceLog tab: one row per accepted presence change (Time | Person | Place | Event), kept 30 days.
// Used only to count family time; the Presence tab still holds each person's latest state.
const FAMILY = ['Parent1', 'Parent2', 'Kid2'];   // these must be at Home at the same time to count
const KID1_HOME = /^\s*home\b/i;  // place names that count as home for this counter
const FAMILY_WAKE = [7, 23];          // only waking hours count (07:00-23:00), so sleeping at home is not "family time"
const FAMILY_GOAL_H = 40;             // default weekly goal; override with a Settings row "family_goal_h"

function presenceLogSheet_(ss) {
  let sh = ss.getSheetByName('PresenceLog');
  if (!sh) {
    sh = ss.insertSheet('PresenceLog'); sh.appendRow(['Time', 'Person', 'Place', 'Event']); sh.setFrozenRows(1);
    presenceList_(ss).forEach(function (p) { sh.appendRow([p.at ? new Date(p.at) : new Date(), p.who, p.place, p.event]); });   // seed with everyone's current state
  }
  return sh;
}

function logPresence_(ss, person, place, event, when) {
  try {
    const sh = presenceLogSheet_(ss);
    sh.appendRow([when || new Date(), person, place || '', event]);
    if (sh.getLastRow() > 400) {   // trim rows older than 30 days
      const t = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues(), cut = Date.now() - 30 * 864e5;
      let n = 0; while (n < t.length && t[n][0] instanceof Date && t[n][0].getTime() < cut) n++;
      if (n > 0) sh.deleteRows(2, n);
    }
  } catch (err) { console.warn('presence log', err); }
}

// Hours in the rolling last 7 days (waking hours only) when everyone in `names` was "home" at once.
// home(who, place) decides what counts as home for each person; only 'arrive' rows count as being somewhere.
function hoursHome_(ss, now, names, home) {
  const sh = presenceLogSheet_(ss);
  if (sh.getLastRow() < 2) return null;
  names = names.map(function (n) { return n.toLowerCase(); });
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] instanceof Date && r[1]; })
    .map(function (r) { const who = String(r[1]).toLowerCase(); return { t: r[0].getTime(), who: who, home: String(r[3]) === 'arrive' && home(who, String(r[2]).trim()) }; })
    .sort(function (a, b) { return a.t - b.t; });
  const end = now.getTime(), start = end - 7 * 864e5;
  const state = {}; names.forEach(function (n) { state[n] = false; });
  const ev = [];
  rows.forEach(function (r) { if (names.indexOf(r.who) < 0) return; if (r.t <= start) state[r.who] = r.home; else if (r.t < end) ev.push(r); });
  const tz = Session.getScriptTimeZone();
  const wake = function (a, b) {   // waking milliseconds inside [a, b)
    let ms = 0, d = new Date(Utilities.formatDate(new Date(a), tz, "yyyy-MM-dd'T'00:00:00") + Utilities.formatDate(new Date(a), tz, 'XXX'));
    for (; d.getTime() < b; d = new Date(d.getTime() + 864e5)) {
      const w0 = d.getTime() + FAMILY_WAKE[0] * 3600e3, w1 = d.getTime() + FAMILY_WAKE[1] * 3600e3;
      ms += Math.max(0, Math.min(b, w1) - Math.max(a, w0));
    }
    return ms;
  };
  let ms = 0, t = start;
  const all = function () { return names.every(function (n) { return state[n]; }); };
  ev.forEach(function (e) { if (all()) ms += wake(t, e.t); state[e.who] = e.home; t = e.t; });
  if (all()) ms += wake(t, end);
  return { h: Math.round(ms / 360e3) / 10, max: Math.round(wake(start, end) / 360e3) / 10 };
}

// Family time: everyone in FAMILY together at Home. Goal: Settings row "family_goal_h" (default 40).
function familyTime_(ss, now) {
  const r = hoursHome_(ss, now, FAMILY, function (who, place) { return /^home$/i.test(place); });
  if (!r) return null;
  const g = parseFloat(setting_(ss, 'family_goal_h'));
  return { h: r.h, goal: g > 0 ? g : FAMILY_GOAL_H };
}

// One person's own counter: hours at home (waking hours, last 7 days); max = all waking hours in the window.
function kid1Time_(ss, now) {
  return hoursHome_(ss, now, ['Kid1'], function (who, place) { return KID1_HOME.test(place); });
}

// GymLog tab: one row per gym.html tap (Time | Next session). Returns the last 14 days of session times.
function logGym_(ss, title) {
  try {
    let sh = ss.getSheetByName('GymLog');
    if (!sh) { sh = ss.insertSheet('GymLog'); sh.appendRow(['Time', 'Next session']); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), title]);
  } catch (err) { console.warn('gym log', err); }
}

function gym_(ss, now) {
  const sh = ss.getSheetByName('GymLog');
  if (!sh || sh.getLastRow() < 2) return [];
  const from = now.getTime() - 15 * 864e5;
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues()
    .map(function (r) { return r[0] instanceof Date ? r[0].getTime() : 0; })
    .filter(function (t) { return t > from; });
}

// Deliveries today: "Out for delivery" mails received today (any shop; Amazon subjects carry the item name),
// minus items whose "Delivered" mail has since arrived. Cached 10 min. Needs Gmail permission (run testDeliveries once).
function deliveries_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('deliveries');
  if (hit) return JSON.parse(hit);
  let out = [];
  try { out = deliveriesFor_(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')); }
  catch (err) { console.warn('deliveries', err); out = []; }
  cache.put('deliveries', JSON.stringify(out), 600);
  return out;
}

// day = 'yyyy-MM-dd' (script time zone). Throws on Gmail errors, so testDeliveries shows them.
function deliveriesFor_(day, until) {   // until (ms, optional): ignore mails after this time, to replay a past moment
  const tz = Session.getScriptTimeZone();
  const item = function (subj) { const m = /["\u201C\u201D]([^"\u201C\u201D]+)["\u201C\u201D]/.exec(subj); return (m ? m[1] : subj).replace(/\.{3}|\u2026/g, '').trim(); };
  const shop = function (from) { const m = /@([a-z0-9-]+)\./i.exec(from); return m ? m[1].charAt(0).toUpperCase() + m[1].slice(1) : ''; };
  const msgs = [];
  GmailApp.search('newer_than:3d subject:("out for delivery" OR "arriving today" OR delivered)', 0, 50).forEach(function (th) {
    th.getMessages().forEach(function (m) {
      if (Utilities.formatDate(m.getDate(), tz, 'yyyy-MM-dd') !== day || (until && m.getDate().getTime() > until)) return;
      const s = m.getSubject();
      const kind = /^\s*delivered\b/i.test(s) ? 'done' : /out for delivery|arriving today/i.test(s) ? 'out' : '';
      if (kind) msgs.push({ t: m.getDate().getTime(), kind: kind, item: item(s), shop: shop(m.getFrom()) });
    });
  });
  msgs.sort(function (a, b) { return a.t - b.t; });
  const open = {};
  msgs.forEach(function (m) { const k = m.item.toLowerCase(); if (m.kind === 'out') open[k] = { shop: m.shop, item: m.item }; else delete open[k]; });
  return Object.keys(open).map(function (k) { return open[k]; }).slice(0, 6);
}

function testDeliveries() {   // run from the editor: grants Gmail access and logs today's and yesterday's results (errors are not hidden)
  CacheService.getScriptCache().remove('deliveries');
  const tz = Session.getScriptTimeZone(), d = function (n) { return Utilities.formatDate(new Date(Date.now() - n * 864e5), tz, 'yyyy-MM-dd'); };
  Logger.log('matching threads (3 days): ' + GmailApp.search('newer_than:3d subject:("out for delivery" OR "arriving today" OR delivered)', 0, 50).length);
  Logger.log('today ' + d(0) + ': ' + JSON.stringify(deliveriesFor_(d(0))));
  Logger.log('yesterday ' + d(1) + ': ' + JSON.stringify(deliveriesFor_(d(1))));
  Logger.log('yesterday as of 11:00: ' + JSON.stringify(deliveriesFor_(d(1), new Date(d(1) + 'T11:00:00+05:30').getTime())));
}

// ---------- School fill: fills the gap for a person whose last report was 'on the way' ----------
// Between fillAt and until, if the latest report is from the travel window, the person is set to arrive at the given place.
// The next real report replaces it. Runs whenever presence is read, so it needs no trigger. All values here are placeholders.
const SCHOOL_FILL = {
  // name: { place: 'School', days: [1], leftFrom: 'HH:mm', fillAt: 'HH:mm', until: 'HH:mm', at: 'HH:mm' },
};

function schoolFill_(ss, sh) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return;   // a phone report is being written: try again on the next read
  try {
    const tz = Session.getScriptTimeZone(), now = new Date();
    const hm = function (d) { return Utilities.formatDate(d, tz, 'HH:mm'); };
    const day = Number(Utilities.formatDate(now, tz, 'u')) % 7;   // 'u' = 1 (Mon) .. 7 (Sun) -> 0 = Sunday, like JS getDay()
    const today = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), off = Utilities.formatDate(now, tz, 'XXX');
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
    rows.forEach(function (r, i) {
      const rule = SCHOOL_FILL[String(r[0]).trim().toLowerCase()];
      if (!rule || rule.days.indexOf(day) < 0 || !(r[3] instanceof Date)) return;
      if (hm(now) < rule.fillAt || hm(now) >= rule.until) return;
      if (Utilities.formatDate(r[3], tz, 'yyyy-MM-dd') !== today || hm(r[3]) < rule.leftFrom || hm(r[3]) >= rule.fillAt) return;
      const place = String(r[1]).trim(), event = String(r[2]);
      const onTheWay = /^driving$/i.test(place) || (/^home$/i.test(place) && event === 'leave');
      if (!onTheWay) return;
      const at = new Date(today + 'T' + rule.at + ':00' + off);
      sh.getRange(i + 2, 2, 1, 3).setValues([[rule.place, 'arrive', at]]);
      logPresence_(ss, String(r[0]), rule.place, 'arrive', at);
      CacheService.getScriptCache().remove('payload');
    });
  } catch (err) { console.warn('school fill', err); }
  finally { lock.releaseLock(); }
}


// ---------- LIFT + CARDIO widgets (26 Dec 2026) ----------
// "Liftin" tab: overwritten in one go by the scheduled Liftin sync (12:45 and 20:45). A failed sync writes nothing, so the last good data stays.
//   A:E  Start (UTC) | End (UTC) | Routine | Zone 2 sec | Id     G:I  Routine | Exercise | Amount     K:L  next / synced
// "CardioLog" tab: Time | Type | Event, one row per Apple Watch workout start or end:
//   <web app URL>?action=cardio&pkey=<PRESENCE KEY>&event=start            (any workout type may send this)
//   <web app URL>?action=cardio&pkey=<PRESENCE KEY>&event=end&type=Indoor Walk
// Minutes = end minus the latest start. To correct one, edit or delete its rows.
// "TrainLog" tab: Id | When | Lift (1-3) | Minutes | Added, one row per entry made on the panel itself (tap a lift or the dial).
//   On a day with cardio entered on the panel, Liftin's and the Watch's cardio for that day are ignored, so nothing counts twice.
const CARDIO_TYPES = ['Workout', 'Indoor Walk', 'Outdoor Walk', 'Indoor Cycle', 'Elliptical'];   // 'Workout' = any Watch workout: lifting is tracked only in Liftin, so all of them are cardio
const CARDIO_MAX_H = 4;   // an end with no start in the last 4 hours is ignored
const TRAIN_NAMES = ['1 \u2014 Quads + Push', '2 \u2014 Hinge + Pull', '3 \u2014 Glutes + Upper'];
const TRAIN_LIFTS = ['1 quads push', '2 hinge pull', '3 glutes upper'];

function trainFlat_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim(); }
function trainMs_(v) { const t = v instanceof Date ? v.getTime() : Date.parse(String(v || '')); return isNaN(t) ? 0 : t; }

function cardio_(e) {
  const p = e.parameter || {};
  const key = PropertiesService.getScriptProperties().getProperty('PRESENCE_KEY');
  if (!key || p.pkey !== key) return json_({ error: 'unauthorized' });
  const event = String(p.event || '').trim().toLowerCase();
  if (event !== 'start' && event !== 'end') return json_({ error: 'event must be start or end' });
  const type = CARDIO_TYPES.filter(function (t) { return trainFlat_(t) === trainFlat_(p.type); })[0] || '';
  if (event === 'end' && !type) return json_({ error: 'unknown type' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
    let sh = ss.getSheetByName('CardioLog');
    if (!sh) { sh = ss.insertSheet('CardioLog'); sh.appendRow(['Time', 'Type', 'Event']); sh.setFrozenRows(1); }
    sh.appendRow([new Date(), type, event]);
  } finally { lock.releaseLock(); }
  return json_({ ok: true, event: event, type: type });
}

// Panel entry (dashboard key, checked in doGet): op=add&id=..&n=1..3 | op=add&id=..&min=1..240 [&back=1 for yesterday] | op=del&id=..
// The panel makes the id, so a retry after a lost reply never adds twice.
function train_(e) {
  const p = e.parameter || {}, op = String(p.op || ''), id = String(p.id || '').replace(/[^A-Za-z0-9-]/g, '').slice(0, 40);
  const n = Math.floor(+p.n || 0), min = Math.round(+p.min || 0);
  if (!id || (op !== 'add' && op !== 'del')) return json_({ error: 'bad request' });
  if (op === 'add' && !((n >= 1 && n <= 3 && !min) || (!n && min >= 1 && min <= 240))) return json_({ error: 'n must be 1-3, or min 1-240' });
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')), now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let sh = ss.getSheetByName('TrainLog');
    if (!sh) { sh = ss.insertSheet('TrainLog'); sh.appendRow(['Id', 'When', 'Lift', 'Minutes', 'Added']); sh.setFrozenRows(1); }
    const last = sh.getLastRow(), ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [], at = ids.indexOf(id);
    if (op === 'add' && at < 0) sh.appendRow([id, new Date(now.getTime() - (p.back === '1' ? 86400000 : 0)), n || '', min || '', now]);
    if (op === 'del' && at >= 0) sh.deleteRow(at + 2);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
  return json_({ ok: true, training: training_(ss, now) });
}

// start/end rows -> [{ t, end, k }]. Each end takes the latest unused start; older unused starts are dropped, so a repeated start or end never counts twice.
function cardioPairs_(rows) {
  const ev = rows.map(function (r) { return { t: trainMs_(r[0]), k: String(r[1] || ''), e: String(r[2] || '').toLowerCase() }; })
    .filter(function (x) { return x.t; }).sort(function (a, b) { return a.t - b.t; });
  let start = 0; const out = [];
  ev.forEach(function (x) {
    if (x.e === 'start') { start = x.t; return; }
    if (x.e !== 'end' || !start) return;
    const ms = x.t - start;
    if (ms >= 60000 && ms <= CARDIO_MAX_H * 3600000) out.push({ t: start, end: x.t, k: x.k });
    start = 0;
  });
  return out;
}

// -> { at, next, sessions: [{ t: start ms, n: lift 1-3 or 0, z: cardio seconds, k?: Watch type, id?: panel entry }], ex: { 1: [[name, amount]] } }. No weights, reps or body data.
function trainingFrom_(grid, cardioRows, nowMs, logRows) {
  const from = nowMs - 14 * 86400000, out = { at: 0, next: '', sessions: [], ex: {} }, seen = {};
  const day = function (t) { return Math.floor((t + 19800000) / 86400000); };   // India calendar day
  const own = (logRows || []).map(function (r) { return { id: String(r[0] || ''), t: trainMs_(r[1]), n: +r[2] || 0, z: (+r[3] || 0) * 60, added: trainMs_(r[4]) }; })
    .filter(function (x) { return x.id && x.t >= from && (x.n || x.z); });
  const ownDays = {}; own.forEach(function (x) { if (x.z) ownDays[day(x.t)] = 1; });
  // safety net: a Watch session covering 80%+ of a Liftin lift is that lift itself (Liftin's own Watch session), not cardio
  const isLift = function (c) { return (grid || []).slice(1).some(function (r) {
    const a = trainMs_(r[0]), b = trainMs_(r[1]);
    return a && b && b - a >= 300000 && TRAIN_LIFTS.indexOf(trainFlat_(r[2])) >= 0 && Math.min(c.end, b) - Math.max(c.t, a) >= .8 * (b - a);
  }); };
  const watch = cardioPairs_(cardioRows || []).filter(function (c) { return c.t >= from && !ownDays[day(c.t)] && !isLift(c); });
  (grid || []).forEach(function (r) {
    const lab = String(r[10] || '').trim().toLowerCase();
    if (lab === 'next') out.next = String(r[11] || '');
    if (lab === 'synced') out.at = trainMs_(r[11]);
  });
  (grid || []).slice(1).forEach(function (r) {
    const a = trainMs_(r[0]), b = trainMs_(r[1]), id = String(r[4] || a);
    if (a && b && a >= from && !seen[id]) {
      seen[id] = 1;
      const n = b - a >= 300000 ? TRAIN_LIFTS.indexOf(trainFlat_(r[2])) + 1 : 0;   // under 5 minutes: opened by accident
      const both = watch.some(function (c) { return c.t < b && c.end > a; });      // the Watch already timed this cardio
      const z = both || ownDays[day(a)] ? 0 : Math.max(0, +r[3] || 0);
      if (n || z) out.sessions.push({ t: a, n: n, z: z });
    }
    const l = TRAIN_LIFTS.indexOf(trainFlat_(r[6])) + 1;
    if (l && r[7]) (out.ex[l] = out.ex[l] || []).push([String(r[7]), String(r[8] || '')]);
  });
  watch.forEach(function (c) { out.sessions.push({ t: c.t, n: 0, z: Math.round((c.end - c.t) / 1000), k: c.k }); });
  // entries newer than the last Liftin sync move the rotation on: lift -> Zone 2 -> next lift (a finisher under 20 min does not count as a Zone 2 session)
  let lift = 0, when = 0;
  out.sessions.forEach(function (s) { if (s.n && s.t > when) { when = s.t; lift = s.n; } });
  own.sort(function (a, b) { return a.added - b.added; }).forEach(function (x) {
    out.sessions.push({ t: x.t, n: x.n, z: x.z, id: x.id });
    if (x.added <= out.at) { if (x.n && x.t > when) { when = x.t; lift = x.n; } return; }
    if (x.n) { lift = x.n; out.next = 'Zone 2 \u2014 ' + (x.n === 3 ? 50 : 40) + ' min'; }
    else if (x.z >= 1200 && /zone 2/i.test(out.next)) out.next = TRAIN_NAMES[lift % 3];
  });
  own.forEach(function (x) { out.at = Math.max(out.at, x.added); });
  return out;
}

function training_(ss, now) {
  try {
    const sh = ss.getSheetByName('Liftin'), cl = ss.getSheetByName('CardioLog'), tl = ss.getSheetByName('TrainLog');
    if (!sh) return null;
    const tail = function (s, w) { const n = s ? s.getLastRow() - 1 : 0, k = Math.min(n, 200); return k > 0 ? s.getRange(n - k + 2, 1, k, w).getValues() : []; };
    return trainingFrom_(sh.getRange(1, 1, 60, 12).getValues(), tail(cl, 3), now.getTime(), tail(tl, 5));
  } catch (err) { console.warn('training', err); return null; }
}
