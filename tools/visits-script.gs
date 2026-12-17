/**
 * LAUNCH app: Yeshiva & Seminary visit choices.
 * Standalone Apps Script connected to the "Israel Trip Schedule - February 2027" sheet by ID.
 *
 * Tabs it uses:
 *   Team Boys / Team Girls : the student lists (Last name | First name | Region)
 *   Visit Options          : which schools are open in which slot (edit freely)
 *   Visit Choices          : one row per student, written by the app
 *
 * Run setup() once to create the Visit Options and Visit Choices tabs.
 * Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone.
 */

const SLOTS = [
  ['sunam', 'Sunday Morning'],
  ['sunpm', 'Sunday Afternoon'],
  ['monam', 'Monday Morning'],
  ['monpm', 'Monday Afternoon'],
];
const SHEET_ID = '1qvrWlMB0tT3cjtASO1Uc9UeX1VRfUbVKtrvXgy9Rk74';
const book = () => SpreadsheetApp.openById(SHEET_ID);
const OPT = 'Visit Options';
const CH = 'Visit Choices';
const NONE = 'Not going / Chessed option';
// Leave blank for no deadline, or set like '2027-02-05T23:59:00-05:00'
const DEADLINE = '';
// Staff Hub password, kept in Project Settings > Script properties as STAFF_KEY (never in this file).
const staffKey = () => PropertiesService.getScriptProperties().getProperty('STAFF_KEY');
// Admin (Send Alert) password and the OneSignal REST API key, also kept in Script properties.
const adminKey = () => PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
const osKey = () => PropertiesService.getScriptProperties().getProperty('ONESIGNAL_KEY');
const OS_APP = '9928e184-2c25-40e0-b9c1-a90677184d52';
const AL = 'Alerts Log';
const SEGMENTS = { all: 'Total Users', boys: 'Boys', girls: 'Girls', staff: 'Staff' };

const YESHIVAS = ['Aish Gesher', 'Derech', 'Netiv Aryeh', 'Ohr Dovid', 'Mevaseret', 'Lev HaTorah',
  'Torat Shraga', 'Lev Aharon', 'Reishit', 'Yishrei Lev'];
const SEMINARIES = ['Machon Maayan', 'Meorot', 'Aish Gesher Women', 'Baer Miriam', 'Midreshet Tehilla',
  "Sharfman's", 'Midreshet Lev', 'MMY', 'Tomer Devorah'];

function setup() {
  const ss = book();
  if (!ss.getSheetByName(OPT)) {
    const o = ss.insertSheet(OPT);
    const rows = [['Slot', 'Group', 'School', 'Time', 'Spots (blank = no limit)']];
    SLOTS.forEach(([k, l]) => {
      YESHIVAS.forEach(s => rows.push([l, 'Boys', s, '', '']));
      SEMINARIES.forEach(s => rows.push([l, 'Girls', s, '', '']));
      if (k === 'monpm') { rows.push([l, 'Boys', NONE, '', '']); rows.push([l, 'Girls', NONE, '', '']); }
    });
    o.getRange(1, 1, rows.length, 5).setValues(rows);
    o.getRange(1, 1, 1, 5).setFontWeight('bold');
    o.setFrozenRows(1);
    o.autoResizeColumns(1, 5);
  }
  if (!ss.getSheetByName(CH)) {
    const c = ss.insertSheet(CH);
    c.getRange(1, 1, 1, 9).setValues([['Last submitted', 'Student ID', 'Name', 'Group']
      .concat(SLOTS.map(s => s[1])).concat(['Times submitted'])]);
    c.getRange(1, 1, 1, 9).setFontWeight('bold');
    c.setFrozenRows(1);
  }
}

const norm = s => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
const cap = s => String(s || '').trim().replace(/\s+/g, ' ').replace(/(^|[\s\-'])([a-z])/g, (m, a, b) => a + b.toUpperCase());

function students() {
  const ss = book();
  const out = [];
  [['Team Boys', 'boys'], ['Team Girls', 'girls']].forEach(([name, g]) => {
    const sh = ss.getSheetByName(name);
    if (!sh) return;
    const v = sh.getDataRange().getValues();
    const h = v.findIndex(r => String(r[0]).trim().toLowerCase() === 'last name');
    if (h < 0) return;
    for (let i = h + 1; i < v.length; i++) {
      const last = cap(v[i][0]), first = cap(v[i][1]);
      if (!last || !first) continue;
      out.push({ id: g[0] + '_' + norm(last) + '_' + norm(first), g, first, last, name: first + ' ' + last,
        region: String(v[i][2] || '').trim() });
    }
  });
  // Display name: full first and last name
  out.forEach(s => { s.label = s.first + ' ' + s.last; });
  return out;
}

function slotKey(v) {
  const t = norm(v);
  const hit = SLOTS.find(([k, l]) => norm(k) === t || norm(l) === t);
  return hit ? hit[0] : null;
}

function options() {
  const ss = book();
  const sh = ss.getSheetByName(OPT);
  if (!sh) return [];
  const tz = ss.getSpreadsheetTimeZone();
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[2])
    .map(r => ({
      slot: slotKey(r[0]),
      g: /^g/i.test(String(r[1])) ? 'girls' : 'boys',
      school: String(r[2]).trim(),
      time: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'h:mm a') : String(r[3] || '').trim(),
      spots: (r[4] === '' || r[4] === null) ? null : Number(r[4]),
    }))
    .filter(o => o.slot);
}

function choiceRows() {
  const sh = book().getSheetByName(CH);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).map((r, i) => ({
    row: i + 2, id: String(r[1]), picks: { sunam: r[4], sunpm: r[5], monam: r[6], monpm: r[7] }, count: Number(r[8]) || 0,
  })).filter(c => c.id);
}

const isOpen = () => !DEADLINE || new Date() < new Date(DEADLINE);

function state(staff) {
  const st = students();
  const byId = {};
  st.forEach(s => { byId[s.id] = s; });
  const regions = [...new Set(st.map(s => s.region).filter(Boolean))].sort();
  return {
    ok: true,
    open: isOpen(),
    deadline: DEADLINE,
    regions,
    students: st.map(s => staff ? ({ id: s.id, label: s.label, g: s.g, region: s.region }) : ({ id: s.id, label: s.label, g: s.g })),
    options: options(),
    picks: choiceRows().filter(c => byId[c.id]).map(c => ({ id: c.id, label: byId[c.id].label, g: byId[c.id].g, picks: c.picks })),
    alerts: alertRows(!!staff),
  };
}


// Staff columns from the master Schedule tab (only sent to the unlocked Staff Hub)
const DAYNAMES = ['THURSDAY', 'FRIDAY', 'SHABBOS', 'SUNDAY', 'MONDAY'];
function staffRows() {
  const ss = book();
  const sh = ss.getSheetByName('Schedule') || ss.getSheets()[0];
  const v = sh.getDataRange().getDisplayValues();
  const hi = v.findIndex(r => r.map(c => String(c).trim().toLowerCase()).includes('activity'));
  if (hi < 0) return [];
  const h = v[hi].map(c => String(c).trim().toLowerCase());
  const at = pre => h.findIndex(c => c.startsWith(pre));
  const C = { time: at('time'), act: at('activity'), prog: at('program'), sup: at('support'), adv: at('advis'), lead: at('lead'), log: at('logistic') };
  const out = [];
  let day = -1;
  for (let i = hi + 1; i < v.length; i++) {
    const r = v[i];
    const first = String(r[0] || '').trim().toUpperCase();
    if (/^(REGIONAL ARRIVALS|OPTIONS TO RESEARCH)/.test(first)) break;
    const d = DAYNAMES.findIndex(n => first.startsWith(n) || (n === 'SHABBOS' && first.startsWith('SATURDAY')));
    if (d >= 0 && !String(r[C.act] || '').trim()) { day = d; continue; }
    if (day < 0) continue;
    const g = k => (C[k] >= 0 ? String(r[C[k]] || '').trim() : '');
    const row = { d: day, time: g('time'), act: g('act'), prog: g('prog'), sup: g('sup'), adv: g('adv'), lead: g('lead'), log: g('log') };
    if (row.act && (row.sup || row.adv || row.lead || row.log)) out.push(row);
  }
  return out;
}


// ---- Alerts (sent from the app's Admin section) ----
function alertSheet() {
  const ss = book();
  let sh = ss.getSheetByName(AL);
  if (!sh) {
    sh = ss.insertSheet(AL);
    sh.getRange(1, 1, 1, 7).setValues([['Sent', 'Title', 'Message', 'Audience', 'Sent by', 'OneSignal ID', 'Recipients']]);
    sh.getRange(1, 1, 1, 7).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}
function alertRows(includeStaff) {
  const sh = book().getSheetByName(AL);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[2] && (includeStaff || String(r[3]) !== 'staff'))
    .map(r => ({ at: new Date(r[0]).toISOString(), title: String(r[1]), body: String(r[2]), g: String(r[3] || 'all'), by: String(r[4] || '') }))
    .reverse().slice(0, 50);
}
function sendAlert(b) {
  const key = osKey();
  if (!key) return { ok: false, err: 'The OneSignal key isn’t set up yet (Script properties > ONESIGNAL_KEY).' };
  const aud = SEGMENTS[b.aud] ? b.aud : 'all';
  const title = String(b.title || 'LAUNCH').slice(0, 60);
  const body = String(b.body || '').trim().slice(0, 400);
  if (!body) return { ok: false, err: 'Write a message first.' };
  const res = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: (/^os_v2_/.test(key) ? 'Key ' : 'Basic ') + key },
    payload: JSON.stringify({ app_id: OS_APP, target_channel: 'push', included_segments: [SEGMENTS[aud]],
      headings: { en: title }, contents: { en: body }, url: 'https://aviweber.github.io/launch/#news' }),
  });
  let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (x) {}
  if (res.getResponseCode() >= 300 || !j.id) {
    const why = (j.errors && JSON.stringify(j.errors)) || res.getContentText().slice(0, 200);
    return { ok: false, err: 'OneSignal didn’t send it: ' + why };
  }
  alertSheet().appendRow([new Date(), title, body, aud, String(b.by || '').slice(0, 40), j.id, j.recipients || '']);
  return { ok: true, id: j.id, recipients: j.recipients || null };
}

const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doGet() {
  return json(state());
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const fail = msg => json({ ok: false, err: msg });
    let b;
    try { b = JSON.parse(e.postData.contents); } catch (x) { return fail('Something went wrong. Please try again.'); }
    const isAdmin = () => adminKey() && b.key === adminKey();
    if (b.action === 'adminCheck') return isAdmin() ? json({ ok: true }) : fail('Wrong admin password.');
    if (b.action === 'sendAlert') return isAdmin() ? json(sendAlert(b)) : fail('Wrong admin password.');
    if (b.action === 'adminLog') return isAdmin() ? json({ ok: true, alerts: alertRows(true) }) : fail('Wrong admin password.');
    if (b.action === 'staff') return (staffKey() && b.key === staffKey()) ? json(Object.assign(state(true), { sched: staffRows() })) : fail('Wrong staff password.');
    if (!isOpen()) return fail('Visit choices are closed. Message Rabbi Locker if you need a change.');
    const s = students().find(x => x.id === b.id);
    if (!s) return fail('We couldn’t find that name. Message Rabbi Locker.');
    if (norm(b.region) !== norm(s.region)) {
      return fail('We have a different region on file for ' + s.label + '. Double-check it, or message Rabbi Locker.');
    }
    const opts = options().filter(o => o.g === s.g);
    const rows = choiceRows();
    const used = {};
    const picks = {};
    for (const [k, label] of SLOTS) {
      const v = String((b.picks || {})[k] || '').trim();
      if (!v) return fail('Please choose for ' + label + '.');
      const o = opts.find(o => o.slot === k && o.school === v);
      if (!o) return fail(v + ' isn’t an option for ' + label + '. Refresh the app and try again.');
      if (v !== NONE) {
        if (used[v]) return fail('You picked ' + v + ' twice. Choose a different school for one of the times.');
        used[v] = true;
      }
      if (o.spots !== null && !isNaN(o.spots)) {
        const taken = rows.filter(c => c.id !== s.id && c.picks[k] === v).length;
        if (taken >= o.spots) return fail(v + ' is full for ' + label + '. Please pick another.');
      }
      picks[k] = v;
    }
    const sh = book().getSheetByName(CH);
    const prev = rows.find(c => c.id === s.id);
    const line = [new Date(), s.id, s.last + ', ' + s.first, s.g === 'boys' ? 'Boys' : 'Girls',
      picks.sunam, picks.sunpm, picks.monam, picks.monpm, (prev ? prev.count : 0) + 1];
    if (prev) sh.getRange(prev.row, 1, 1, line.length).setValues([line]);
    else sh.appendRow(line);
    return json({ ok: true, id: s.id, label: s.label, g: s.g, picks });
  } finally {
    lock.releaseLock();
  }
}

// Removes one student's row from Visit Choices (used for tests / fixes)
function removeChoice(id) {
  const r = choiceRows().find(c => c.id === id);
  if (r) book().getSheetByName(CH).deleteRow(r.row);
}
function removeTestRow() { removeChoice('b_alter_henry'); }

// Run once from the editor after adding the alert feature, so Google asks for the "connect to an external service" permission.
function authorizeAlerts() { UrlFetchApp.fetch('https://onesignal.com', { muteHttpExceptions: true }); alertSheet(); }
