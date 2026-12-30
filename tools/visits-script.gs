/**
 * LAUNCH app: Yeshiva & Seminary visit choices.
 * Standalone Apps Script connected to the "Israel Trip Schedule - February 2027" sheet by ID.
 *
 * Tabs it uses:
 *   Team Boys / Team Girls : the student lists (Last name | First name | Region)
 *   Visit Options          : which schools are open in which slot (edit freely)
 *   Visit Choices          : one row per student, written by the app
 *   Student Links          : each student's private code + personal login link (add Phone / Email / Bus here)
 *   Check-In Lists/Check-Ins : attendance lists made in the Staff Hub, and every scan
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

// ---- Personal links & check-ins ----
const LINKS = 'Student Links';
const CIL = 'Check-In Lists';
const CI = 'Check-Ins';
const APP_URL = 'https://aviweber.github.io/launch/';
// While false, the public app no longer lists student names (kids log in with their personal link instead).
const PUBLIC_NAMES = true;
const LH = ['Name', 'Group', 'Region', 'Bus', 'Phone', 'Email', 'Code', 'Personal link', 'First login', 'Last seen', 'Student ID'];
const LC = {}; LH.forEach((h, i) => { LC[h] = i; });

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


// ---- Staff-assigned visits ----
// Visit Assignments: one row per student; pick a school in each time slot (dropdowns come from Visit Details).
// Visit Details: one row per school per time slot, with the logistics the app shows on each visit card.
const VA = 'Visit Assignments', VD = 'Visit Details';
const VA_H = ['Name', 'Group', 'Region', 'Sunday Morning', 'Sunday Afternoon', 'Monday Morning', 'Monday Afternoon', 'Student ID'];
const VD_H = ['Slot', 'Group', 'School', 'Meet time', 'Meeting spot', 'Start', 'End', 'Address', 'Bus / transportation', 'Staff lead', 'Also with', 'Getting back'];
const SLOT_ID = {}; SLOTS.forEach(([id, label]) => { SLOT_ID[norm(label)] = id; });
function hm(v) {
  if (v instanceof Date) return Utilities.formatDate(v, book().getSpreadsheetTimeZone(), 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2})(?::(\d{2}))?\s*([ap])?\.?m?\.?$/i);
  if (!m) return '';
  let h = +m[1]; const mi = m[2] || '00', ap = (m[3] || '').toLowerCase();
  if (ap === 'p' && h < 12) h += 12; if (ap === 'a' && h === 12) h = 0;
  return (h < 10 ? '0' : '') + h + ':' + mi;
}
function buildVisitTabs() {
  const ss = book();
  let d = ss.getSheetByName(VD);
  if (!d) {
    d = ss.insertSheet(VD);
    d.getRange(1, 1, 1, VD_H.length).setValues([VD_H]).setFontWeight('bold').setBackground('#0B1C3A').setFontColor('#ffffff');
    d.setFrozenRows(1);
    d.getRange('A2:A200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(SLOTS.map(s => s[1]), true).build());
    d.getRange('B2:B200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Boys', 'Girls'], true).build());
    [120, 70, 190, 85, 160, 70, 70, 240, 160, 170, 200, 200].forEach((w, i) => d.setColumnWidth(i + 1, w));
    d.getRange('D2:D200').setNumberFormat('h:mm am/pm'); d.getRange('F2:G200').setNumberFormat('h:mm am/pm');
  }
  let a = ss.getSheetByName(VA);
  if (!a) {
    a = ss.insertSheet(VA);
    a.getRange(1, 1, 1, VA_H.length).setValues([VA_H]).setFontWeight('bold').setBackground('#0B1C3A').setFontColor('#ffffff');
    a.setFrozenRows(1); a.setFrozenColumns(1);
    [180, 70, 150, 190, 190, 190, 190, 150].forEach((w, i) => a.setColumnWidth(i + 1, w));
    a.hideColumns(8);
  }
  // School dropdowns in every slot column, from the Visit Details school list (typing is still allowed)
  a.getRange('D2:G1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(d.getRange('C2:C200'), true).setAllowInvalid(true).build());
  syncAssignments();
}
// Adds students who aren't listed yet (sorted Boys/Girls, region, name); never touches filled-in schools
let HOLDING = false; // true while a request already holds the script lock
function syncAssignments() {
  if (HOLDING) return syncAssignments_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return;
  try { syncAssignments_(); } finally { lock.releaseLock(); }
}
function syncAssignments_() {
  const a = book().getSheetByName(VA);
  if (!a) return;
  const have = {};
  const V = a.getDataRange().getValues();
  const st = students(), byId = {};
  st.forEach(s => { byId[s.id] = s; });
  // Keep name / group / region in step with Team Boys / Team Girls (e.g. Canada split into Toronto and Montreal)
  V.forEach((r, i) => {
    if (!i || !r[7]) return;
    have[String(r[7])] = true;
    const s = byId[String(r[7])];
    if (!s) return;
    const grp = s.g === 'boys' ? 'Boys' : 'Girls';
    if (r[0] !== s.label || r[1] !== grp || r[2] !== s.region) a.getRange(i + 1, 1, 1, 3).setValues([[s.label, grp, s.region]]);
  });
  const add = st.filter(s => !have[s.id])
    .sort((x, y) => (x.g + x.region + x.label).localeCompare(y.g + y.region + y.label))
    .map(s => [s.label, s.g === 'boys' ? 'Boys' : 'Girls', s.region, '', '', '', '', s.id]);
  if (add.length) {
    const r0 = a.getLastRow() + 1;
    a.getRange(r0, 1, add.length, VA_H.length).setValues(add);
    // New rows get their group's school dropdowns (boys -> Visit Dropdowns A:D, girls -> E:H)
    const dd = book().getSheetByName('Visit Dropdowns');
    if (dd) add.forEach((row, i) => {
      const base = row[1] === 'Boys' ? 1 : 5;
      a.getRange(r0 + i, 4, 1, 4).setDataValidations([[0, 1, 2, 3].map(j =>
        SpreadsheetApp.newDataValidation().requireValueInRange(dd.getRange(2, base + j, 199, 1), true).setAllowInvalid(true).build())]);
    });
  }
}
function assignmentRows() {
  const a = book().getSheetByName(VA);
  if (!a) return null;
  return a.getDataRange().getDisplayValues().slice(1).filter(r => r[7]).map(r => ({
    id: String(r[7]), picks: { sunam: r[3].trim(), sunpm: r[4].trim(), monam: r[5].trim(), monpm: r[6].trim() } }))
    .filter(c => c.picks.sunam || c.picks.sunpm || c.picks.monam || c.picks.monpm);
}
// The real visit plan lives in '2027 Yeshiva Visits' (boys) and '2027 Seminary Visits' (girls).
// One row per school; Sun AM / Sun PM / Mon AM / Mon PM cells hold a status. Only school, slot, times, address
// and status leave the sheet — Contact, Next step, Notes and Last contact stay private.
const PLAN_TABS = [['2027 Yeshiva Visits', 'boys'], ['2027 Seminary Visits', 'girls']];
const PLAN_SLOTS = [['sunam', 2, '09:00', '10:30'], ['sunpm', 3, '11:30', '13:00'], ['monam', 4, '09:00', '10:30'], ['monpm', 5, '11:30', '13:00']];
function planStatus(t) {
  const x = String(t || '').toLowerCase().replace(/\s+/g, ' ').trim();
  if (!x || x === '-' || /unconfirmed|not offered|declined|not planned|not preferred|prefer one day|head is away|not available|not held|n\/a/.test(x)) return '';
  if (/confirmed/.test(x) && !/not confirmed/.test(x)) return 'confirmed';
  if (/day agreed|^available/.test(x)) return 'agreed';
  if (/tentative|pencil/.test(x)) return 'tentative';
  if (/planned/.test(x)) return 'planned';
  return 'open';
}
function planTime(t, dflt) {
  t = String(t || '').replace(/(lunch|breakfast)[^\n;]*/ig, '');   // "lunch 1:15" is not the visit time
  const m = String(t || '').match(/(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})/);
  const h24 = (h, mm) => { h = +h; if (h < 8) h += 12; return ('0' + h).slice(-2) + ':' + mm; };
  if (m) return [h24(m[1], m[2]), h24(m[3], m[4])];
  const one = String(t || '').match(/(\d{1,2}):(\d{2})/);
  if (one) { const st = h24(one[1], one[2]); const [hh, mi] = st.split(':').map(Number), e = hh * 60 + mi + 90; return [st, ('0' + Math.floor(e / 60)).slice(-2) + ':' + ('0' + e % 60).slice(-2)]; }
  return dflt;
}
function planVisits() {
  const out = [];
  PLAN_TABS.forEach(([name, g]) => {
    const sh = book().getSheetByName(name); if (!sh) return;
    const rows = sh.getDataRange().getDisplayValues();
    const hi = rows.findIndex(r => norm(r[0]) === 'school'); if (hi < 0) return;
    rows.slice(hi + 1).forEach(r => {
      const school = String(r[0] || '').trim(); if (!school || /not visiting|closed/i.test(r[1])) return;
      PLAN_SLOTS.forEach(([slot, c, s0, e0]) => {
        const status = planStatus(r[c]); if (!status) return;
        const [start, end] = planTime(r[c], [s0, e0]);
        out.push({ slot, g, school, status, start, end, addr: String(r[6] || '').trim(), meet: '', spot: '', bus: '', lead: '', also: '', back: '' });
      });
    });
  });
  return out;
}
function visitDetails() {
  const plan = (() => { try { return planVisits(); } catch (x) { return []; } })();
  const logi = visitLogistics();
  if (!plan.length) return logi;
  // Visit Details rows (if any) add meeting spot, bus, staff lead etc. to the matching school + slot
  const k = v => v.slot + '|' + v.g + '|' + norm(v.school);
  const extra = {}; logi.forEach(v => { extra[k(v)] = v; });
  return plan.map(v => { const x = extra[k(v)]; if (!x) return v;
    return Object.assign({}, v, { meet: x.meet, spot: x.spot, bus: x.bus, lead: x.lead, also: x.also, back: x.back, addr: x.addr || v.addr, start: x.start || v.start, end: x.end || v.end }); });
}
// Every school in the 2027 tabs (minus "Not visiting"), for ranking top-4 choices
function planSchools() {
  const out = { boys: [], girls: [] };
  PLAN_TABS.forEach(([name, g]) => {
    const sh = book().getSheetByName(name); if (!sh) return;
    const rows = sh.getDataRange().getDisplayValues(), hi = rows.findIndex(r => norm(r[0]) === 'school'); if (hi < 0) return;
    // Only confirmed schools: Status says Confirmed, or one of its four time-slot boxes does
    rows.slice(hi + 1).forEach(r => { const school = String(r[0] || '').trim(); if (!school || /not visiting|closed/i.test(r[1])) return;
      const ok = (/confirmed/i.test(r[1]) && !/not confirmed/i.test(r[1])) || [2, 3, 4, 5].some(c => planStatus(r[c]) === 'confirmed');
      if (ok) out[g].push({ school, status: 'confirmed' }); });
  });
  return out;
}
const TOP4 = 'Top 4 Choices';
function top4Sheet() {
  const ss = book(); let sh = ss.getSheetByName(TOP4);
  if (!sh) { sh = ss.insertSheet(TOP4, ss.getSheets().length); sh.getRange(1, 1, 1, 10).setValues([['Name', 'Group', 'Region', 'Choice 1', 'Choice 2', 'Choice 3', 'Choice 4', 'Submitted by', 'Submitted', 'Student ID']]); sh.setFrozenRows(1); }
  return sh;
}
// The two readable tabs ('Top Yeshiva Choices' / 'Top Seminary Choices') ARE the record:
// the app writes them on every submit/unsubmit and reads them back, so edits typed in the sheet show up in the app.
const TOP_TABS = [['boys', 'Top Yeshiva Choices'], ['girls', 'Top Seminary Choices']];
const TOP_HEAD = ['Name', 'Region', 'Choice 1', 'Choice 2', 'Choice 3', 'Choice 4', 'Choice 5', 'Submitted by', 'Submitted', 'Student ID'];
const PICK_MIN = 3, PICK_MAX = 5;   // at least 3 preferences, up to 5
function kidIndex() {
  const byId = {}, byName = {};
  const va = book().getSheetByName(VA); if (!va) return { byId, byName };
  va.getDataRange().getDisplayValues().slice(1).forEach(r => { if (!r[7]) return; byId[r[7]] = r; byName[norm(r[0]) + '|' + (/^girl/i.test(r[1]) ? 'girls' : 'boys')] = r; });
  return { byId, byName };
}
function top4Read() {
  const ss = book(), K = kidIndex(), out = [];
  const haveTabs = TOP_TABS.some(([, t]) => ss.getSheetByName(t));
  if (haveTabs) {
    TOP_TABS.forEach(([g, t]) => {
      const sh = ss.getSheetByName(t); if (!sh) return;
      const all = sh.getDataRange().getDisplayValues(), five = all[0] && all[0].some(h => /choice 5/i.test(h));
      const nC = five ? 5 : 4;                                 // older tabs had 4 choice columns
      all.slice(1).forEach(r => {
        const picks = r.slice(2, 2 + nC).map(x => String(x || '').trim()).filter(Boolean);
        if (!r[0] || !picks[0]) return;                       // region headings and blank rows
        const k = K.byId[r[2 + nC + 2]] || K.byName[norm(r[0]) + '|' + g]; if (!k) return;
        out.push({ id: k[7], name: k[0], g, region: k[2], picks, by: r[2 + nC], at: r[2 + nC + 1] });
      });
    });
  } else {
    const raw = ss.getSheetByName(TOP4);                       // first run: carry over the old Top 4 Choices tab
    if (raw) raw.getDataRange().getDisplayValues().slice(1).forEach(r => { if (!r[9] || !r[3]) return; const k = K.byId[r[9]]; if (!k) return;
      out.push({ id: k[7], name: k[0], g: /^girl/i.test(k[1]) ? 'girls' : 'boys', region: k[2], picks: [r[3], r[4], r[5], r[6]].filter(Boolean), by: r[7], at: r[8] }); });
  }
  return out;
}
function top4Write(list) {
  const ss = book();
  TOP_TABS.forEach(([g, title]) => {
    let sh = ss.getSheetByName(title);
    if (!sh) sh = ss.insertSheet(title, ss.getSheets().length);
    sh.clear();
    const kids = list.filter(x => x.g === g), regions = [...new Set(kids.map(x => x.region || 'Other'))].sort();
    const rows = [TOP_HEAD], heads = [];
    regions.forEach(rg => {
      const l = kids.filter(x => (x.region || 'Other') === rg).sort((a, b) => a.name.localeCompare(b.name));
      heads.push(rows.length + 1);
      rows.push([rg + '  (' + l.length + ' submitted)', '', '', '', '', '', '', '', '', '']);
      l.forEach(x => rows.push([x.name, rg].concat([0, 1, 2, 3, 4].map(i => x.picks[i] || ''), [x.by || '', x.at || '', x.id])));
    });
    if (rows.length === 1) rows.push(['No ' + g + ' submitted yet.', '', '', '', '', '', '', '', '', '']);
    sh.getRange(1, 1, rows.length, 10).setValues(rows);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setFontColor('#ffffff').setBackground(g === 'girls' ? '#7C3AED' : '#2563EB');
    heads.forEach(n => sh.getRange(n, 1, 1, 10).setFontWeight('bold').setBackground(g === 'girls' ? '#EDE9FE' : '#DBEAFE'));
    sh.setFrozenRows(1);
    try { sh.showColumns(1, 10); sh.setColumnWidth(1, 190); for (let c = 3; c <= 7; c++) sh.setColumnWidth(c, 180); sh.hideColumns(10); } catch (x) {}
  });
}
function top4Choices() {
  const out = {}; top4Read().forEach(x => { out[x.id] = x.picks; }); return out;
}
function top4Save(list, by) {
  const K = kidIndex(), avail = planSchools(), data = top4Read();
  (list || []).forEach(c => {
    const id = String(c.id || ''), k = K.byId[id]; if (!k) return;
    const g = /^girl/i.test(k[1]) ? 'girls' : 'boys', ok = avail[g].map(x => x.school);
    const lo = Math.min(PICK_MIN, ok.length), hi = Math.min(PICK_MAX, ok.length);
    const picks = (c.picks || []).map(x => String(x || '').trim().slice(0, 80)).filter(x => ok.includes(x)).slice(0, hi);
    if (!lo || picks.length < lo || new Set(picks).size !== picks.length) throw new Error('Pick at least ' + lo + ' different schools for ' + k[0] + '.');
    const at = Utilities.formatDate(new Date(), 'America/New_York', 'MM/dd/yyyy HH:mm');
    const row = { id, name: k[0], g, region: k[2], picks, by: String(by || '').slice(0, 60), at };
    const i = data.findIndex(x => x.id === id); if (i >= 0) data[i] = row; else data.push(row);
  });
  top4Write(data);
}
function top4Remove(ids) {
  const want = (ids || []).map(String); top4Write(top4Read().filter(x => !want.includes(x.id)));
}
function top4Rebuild() { top4Write(top4Read()); }
// Keep the hidden 'Visit Dropdowns' tab = confirmed schools per group/slot (feeds the Visit Assignments dropdowns).
// Writes only when something changed.
function dropdownSync(conf) {
  const sh = book().getSheetByName('Visit Dropdowns'); if (!sh) return;
  const cols = [];
  ['boys', 'girls'].forEach(g => PLAN_SLOTS.forEach(([slot]) => cols.push(conf.filter(v => v.g === g && v.slot === slot).map(v => v.school))));
  const n = Math.max(1, ...cols.map(c => c.length)), want = [];
  for (let i = 0; i < Math.max(n, 39); i++) want.push(cols.map(c => c[i] || ''));
  const have = sh.getRange(2, 1, want.length, 8).getDisplayValues();
  if (JSON.stringify(have) !== JSON.stringify(want)) sh.getRange(2, 1, want.length, 8).setValues(want);
}
function visitLogistics() {
  const d = book().getSheetByName(VD);
  if (!d) return [];
  return d.getDataRange().getValues().slice(1).map(r => ({
    slot: SLOT_ID[norm(r[0])] || '', g: norm(r[1]).indexOf('girl') === 0 ? 'girls' : norm(r[1]).indexOf('boy') === 0 ? 'boys' : '',
    school: String(r[2] || '').trim(), meet: hm(r[3]), spot: String(r[4] || '').trim(), start: hm(r[5]), end: hm(r[6]),
    addr: String(r[7] || '').trim(), bus: String(r[8] || '').trim(), lead: String(r[9] || '').trim(), also: String(r[10] || '').trim(), back: String(r[11] || '').trim(),
  })).filter(v => v.slot && v.g && v.school);
}

// ---- Plan Visits screen in the Staff Hub (staff password) ----
const SLOT_LABEL = {}; SLOTS.forEach(([id, label]) => { SLOT_LABEL[id] = label; });
const SLOT_COL = { sunam: 3, sunpm: 4, monam: 5, monpm: 6 }; // 0-based columns in Visit Assignments
function visitPlan() {
  buildVisitTabsIfMissing();
  syncAssignments();
  const a = book().getSheetByName(VA).getDataRange().getDisplayValues().slice(1).filter(r => r[7]);
  try { if (!TOP_TABS.some(([, t]) => book().getSheetByName(t))) top4Rebuild(); } catch (x) {}
  return { ok: true, details: visitDetails(), schools: planSchools(), choices: top4Choices(), assign: a.map(r => ({ id: String(r[7]), name: r[0], g: norm(r[1]).indexOf('girl') === 0 ? 'girls' : 'boys', region: r[2],
    picks: { sunam: r[3].trim(), sunpm: r[4].trim(), monam: r[5].trim(), monpm: r[6].trim() } })) };
}
function buildVisitTabsIfMissing() { if (!book().getSheetByName(VA) || !book().getSheetByName(VD)) buildVisitTabs(); }
const hm12 = t => { const m = String(t || '').match(/^(\d{1,2}):(\d{2})$/); if (!m) return ''; let h = +m[1]; const ap = h >= 12 ? 'PM' : 'AM'; h = h % 12 || 12; return h + ':' + m[2] + ' ' + ap; };
// b.details: [{ old: {slot,g,school} | null, slot, g, school, meet, spot, start, end, addr, bus, lead, also, back, del }]
// b.assign:  [{ id, slot, school }]   (school '' clears the slot)
function visitSave(b) {
  buildVisitTabsIfMissing();
  if (b.choices) { top4Save(b.choices, b.by); return visitPlan(); }
  if (b.unsubmit) { top4Remove(b.unsubmit); return visitPlan(); }
  const d = book().getSheetByName(VD), a = book().getSheetByName(VA);
  const key = (slot, g, school) => slot + '|' + g + '|' + norm(school);
  const rowsD = d.getDataRange().getValues();
  const rowOf = k => { for (let i = 1; i < rowsD.length; i++) { const r = rowsD[i]; const sl = SLOT_ID[norm(r[0])], g = norm(r[1]).indexOf('girl') === 0 ? 'girls' : 'boys'; if (sl && r[2] && key(sl, g, r[2]) === k) return i + 1; } return 0; };
  const renames = [];
  const delRows = [];
  (b.details || []).forEach(v => {
    const slot = SLOT_LABEL[v.slot] ? v.slot : '', g = v.g === 'girls' ? 'girls' : 'boys', school = String(v.school || '').trim().slice(0, 80);
    const oldK = v.old ? key(v.old.slot, v.old.g, v.old.school) : '';
    const row = oldK ? rowOf(oldK) : 0;
    if (v.del) { if (row) delRows.push(row); if (v.old) renames.push([v.old, '']); return; }
    if (!slot || !school) return;
    if (!row && rowOf(key(slot, g, school))) throw new Error(school + ' is already listed for ' + SLOT_LABEL[slot] + '.');
    const vals = [SLOT_LABEL[slot], g === 'girls' ? 'Girls' : 'Boys', school, hm12(v.meet), String(v.spot || '').slice(0, 120), hm12(v.start), hm12(v.end),
      String(v.addr || '').slice(0, 200), String(v.bus || '').slice(0, 80), String(v.lead || '').slice(0, 80), String(v.also || '').slice(0, 200), String(v.back || '').slice(0, 200)];
    if (row) d.getRange(row, 1, 1, vals.length).setValues([vals]); else { d.appendRow(vals); rowsD.push(vals); }
    if (v.old && norm(v.old.school) !== norm(school) && v.old.slot === slot && v.old.g === g) renames.push([v.old, school]);
  });
  delRows.sort((x, y) => y - x).forEach(r => d.deleteRow(r));
  // Keep student assignments in step with renamed or removed schools
  const A = a.getDataRange().getValues();
  const idRow = {}; for (let i = 1; i < A.length; i++) if (A[i][7]) idRow[String(A[i][7])] = i;
  renames.forEach(([old, to]) => { const c = SLOT_COL[old.slot]; for (let i = 1; i < A.length; i++) { const g = norm(A[i][1]).indexOf('girl') === 0 ? 'girls' : 'boys'; if (g === old.g && norm(A[i][c]) === norm(old.school)) { A[i][c] = to; a.getRange(i + 1, c + 1).setValue(to); } } });
  (b.assign || []).forEach(x => { const i = idRow[String(x.id)], c = SLOT_COL[x.slot]; if (i === undefined || c === undefined) return; const v = String(x.school || '').slice(0, 80); if (String(A[i][c]) !== v) { A[i][c] = v; a.getRange(i + 1, c + 1).setValue(v); } });
  return visitPlan();
}

// Students no longer choose: visits are assigned by staff in the sheet, so submissions stay closed.
const STUDENTS_CHOOSE = false;
const isOpen = () => STUDENTS_CHOOSE && (!DEADLINE || new Date() < new Date(DEADLINE));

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
    students: (staff || PUBLIC_NAMES) ? st.map(s => ({ id: s.id, label: s.label, g: s.g, region: s.region })) : [],
    options: options(),
    visits: (() => { try { syncAssignments(); } catch (x) {} const c = visitDetails().filter(v => !v.status || v.status === 'confirmed'); try { dropdownSync(c.filter(v => v.status)); } catch (x) {} return c; })(),
    picks: (assignmentRows() || choiceRows()).filter(c => byId[c.id]).map(c => ({ id: c.id, label: (staff || PUBLIC_NAMES) ? byId[c.id].label : byId[c.id].first + ' ' + byId[c.id].last[0] + '.', g: byId[c.id].g, picks: c.picks })),
    contacts: contactRows(),
    checkins: ciLists().filter(l => !l.closed).map(l => ({ id: l.id, name: l.name, who: l.who, region: l.region, bus: l.bus, at: l.at })),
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
    sh.getRange(1, 1, 1, 8).setValues([['Sent', 'Title', 'Message', 'Audience', 'Sent by', 'OneSignal ID', 'Recipients', 'Region']]);
    sh.getRange(1, 1, 1, 8).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (sh.getRange(1, 8, 1, 1).getValues()[0][0] !== 'Region') sh.getRange(1, 8, 1, 1).setValues([['Region']]).setFontWeight('bold');
  return sh;
}
function alertRows(includeStaff) {
  const sh = book().getSheetByName(AL);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[2] && (includeStaff || String(r[3]) !== 'staff'))
    .map(r => ({ at: new Date(r[0]).toISOString(), title: String(r[1]), body: String(r[2]), g: String(r[3] || 'all'), by: String(r[4] || ''), region: String(r[7] || '') }))
    .reverse().slice(0, 50);
}
// Who gets a push. Students are tagged with their own gender + region when they pick their name;
// phones that haven't reopened since fall back to the Boys/Girls tab they were on. Advisors & admin get every student alert.
function alertTarget(aud, region) {
  if (aud === 'staff' || (aud === 'all' && !region)) return { included_segments: [SEGMENTS[aud]] };
  const T = (k, v) => ({ field: 'tag', key: k, relation: '=', value: v });
  const OR = { operator: 'OR' };
  const f = [];
  if (aud === 'all') f.push(T('region', region));
  else if (region) f.push(T('gender', aud), T('region', region));
  else f.push(T('gender', aud), OR, { field: 'tag', key: 'gender', relation: 'not_exists' }, T('group', aud));
  f.push(OR, T('staff', 'yes'));
  return { filters: f };
}
function sendAlert(b) {
  const key = osKey();
  if (!key) return { ok: false, err: 'The OneSignal key isn’t set up yet (Script properties > ONESIGNAL_KEY).' };
  const aud = SEGMENTS[b.aud] ? b.aud : 'all';
  const title = String(b.title || 'LAUNCH').slice(0, 60);
  const body = String(b.body || '').trim().slice(0, 400);
  if (!body) return { ok: false, err: 'Write a message first.' };
  const region = aud === 'staff' ? '' : String(b.region || '').trim().slice(0, 60);
  const target = alertTarget(aud, region);
  const res = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: (/^os_v2_/.test(key) ? 'Key ' : 'Basic ') + key },
    payload: JSON.stringify(Object.assign({ app_id: OS_APP, target_channel: 'push',
      headings: { en: title }, contents: { en: body }, url: 'https://aviweber.github.io/launch/#news' }, target)),
  });
  let j = {};
  try { j = JSON.parse(res.getContentText()); } catch (x) {}
  if (res.getResponseCode() >= 300 || !j.id) {
    const why = (j.errors && JSON.stringify(j.errors)) || res.getContentText().slice(0, 200);
    return { ok: false, err: 'OneSignal didn’t send it: ' + why };
  }
  alertSheet().appendRow([new Date(), title, body, aud, String(b.by || '').slice(0, 40), j.id, j.recipients || '', region]);
  return { ok: true, id: j.id, recipients: j.recipients || null };
}


// ---- Student Links: one private code per student (the personal login link) ----
const CODE_CH = 'BCDFGHJKMNPQRSTVWXZ23456789'; // no vowels, so codes can't spell words
const normCode = c => String(c || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
function newCode(used) {
  for (;;) {
    let c = '';
    for (let i = 0; i < 6; i++) c += CODE_CH[Math.floor(Math.random() * CODE_CH.length)];
    if (!used[c]) { used[c] = true; return c.slice(0, 3) + '-' + c.slice(3); }
  }
}
function linkSheet() {
  const ss = book();
  let sh = ss.getSheetByName(LINKS);
  if (!sh) {
    sh = ss.insertSheet(LINKS);
    sh.getRange(1, 1, 1, LH.length).setValues([LH]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 170); sh.setColumnWidth(8, 330);
  }
  return sh;
}
// Adds any new students (with a fresh code) and keeps name/group/region in step with Team Boys / Team Girls.
// Phone, Email and Bus are typed in by staff and never overwritten.
function syncLinks() {
  const sh = linkSheet();
  const st = students();
  const v = sh.getDataRange().getValues();
  const rows = v.slice(1);
  const used = {};
  rows.forEach(r => { const c = normCode(r[LC['Code']]); if (c) used[c] = true; });
  const at = {};
  rows.forEach((r, i) => { const id = String(r[LC['Student ID']] || ''); if (id) at[id] = i; });
  let changed = false;
  st.forEach(s => {
    const grp = s.g === 'boys' ? 'Boys' : 'Girls';
    if (at[s.id] !== undefined) {
      const r = rows[at[s.id]];
      if (r[0] !== s.label || r[1] !== grp || r[2] !== s.region) { r[0] = s.label; r[1] = grp; r[2] = s.region; changed = true; }
      if (!normCode(r[LC['Code']])) { const c = newCode(used); r[LC['Code']] = c; r[LC['Personal link']] = APP_URL + '#k=' + c; changed = true; }
    } else {
      const c = newCode(used);
      const r = new Array(LH.length).fill('');
      r[0] = s.label; r[1] = grp; r[2] = s.region; r[LC['Code']] = c; r[LC['Personal link']] = APP_URL + '#k=' + c; r[LC['Student ID']] = s.id;
      at[s.id] = rows.length; rows.push(r); changed = true;
    }
  });
  if (changed && rows.length) {
    // Only write the columns the script owns, so typed-in Phone / Email / Bus are never touched
    sh.getRange(2, 1, rows.length, 3).setValues(rows.map(r => r.slice(0, 3)));
    sh.getRange(2, LC['Code'] + 1, rows.length, 2).setValues(rows.map(r => [r[LC['Code']], r[LC['Personal link']]]));
    sh.getRange(2, LC['Student ID'] + 1, rows.length, 1).setValues(rows.map(r => [r[LC['Student ID']]]));
  }
  const byId = {};
  st.forEach(s => { byId[s.id] = s; });
  return rows.map((r, i) => {
    const s = byId[String(r[LC['Student ID']])];
    if (!s) return null;
    return { row: i + 2, id: s.id, first: s.first, last: s.last, name: s.label, g: s.g, region: s.region,
      bus: String(r[LC['Bus']] || '').trim(), phone: String(r[LC['Phone']] || '').trim(), email: String(r[LC['Email']] || '').trim(),
      code: String(r[LC['Code']]), login: r[LC['First login']] ? new Date(r[LC['First login']]).toISOString() : '',
      seen: r[LC['Last seen']] ? new Date(r[LC['Last seen']]).toISOString() : '' };
  }).filter(Boolean);
}
// Cached copy for the busy check-in screens (refreshed every 2 minutes or after a login)
function links(fresh) {
  const cache = CacheService.getScriptCache();
  if (!fresh) { const c = cache.get('links'); if (c) return JSON.parse(c); }
  const L = syncLinks();
  try { cache.put('links', JSON.stringify(L), 120); } catch (x) {}
  return L;
}
function kidByCode(code) {
  const c = normCode(code);
  if (c.length !== 6) return null;
  return links().find(k => normCode(k.code) === c) || links(true).find(k => normCode(k.code) === c) || null;
}
function login(b) {
  const k = kidByCode(b.code);
  if (!k) return { ok: false, err: 'That link didn’t work. Ask Rabbi Locker for your personal link.' };
  const sh = linkSheet();
  const now = new Date();
  if (!k.login) sh.getRange(k.row, LC['First login'] + 1).setValue(now);
  sh.getRange(k.row, LC['Last seen'] + 1).setValue(now);
  CacheService.getScriptCache().remove('links');
  return { ok: true, kid: { id: k.id, first: k.first, last: k.last, name: k.name, g: k.g, region: k.region, bus: k.bus, code: k.code } };
}

// ---- Check-ins (staff scan My Pass codes) ----
const CIL_H = ['List ID', 'Name', 'Who', 'Region', 'Bus', 'Created by', 'Created', 'Closed'];
const CI_H = ['Time', 'Check-in', 'Student', 'Group', 'Scanned by', 'How', 'List ID', 'Student ID'];
function tab(name, head) {
  const ss = book();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}
function ciLists() {
  const v = tab(CIL, CIL_H).getDataRange().getValues().slice(1);
  return v.map((r, i) => ({ row: i + 2, id: String(r[0]), name: String(r[1]), who: String(r[2] || 'all'), region: String(r[3] || ''),
    bus: String(r[4] || ''), by: String(r[5] || ''), at: r[6] ? new Date(r[6]).toISOString() : '', closed: !!r[7] })).filter(l => l.id);
}
function ciRecs() {
  const v = tab(CI, CI_H).getDataRange().getValues().slice(1);
  return v.map((r, i) => ({ row: i + 2, at: r[0] ? new Date(r[0]).toISOString() : '', ci: String(r[6]), id: String(r[7]), by: String(r[4] || ''), m: String(r[5] || '') }))
    .filter(x => x.ci && x.id);
}
// Live check-ins that a new one would overlap. Bus check-ins are separate and never block or get closed.
function ciConflicts(n, lists) {
  if (n.bus) return [];
  const who = ['boys', 'girls'].includes(n.who) ? n.who : 'all', reg = String(n.region || '');
  const gOv = w => w === 'all' || who === 'all' || w === who;
  return lists.filter(l => !l.closed && !l.bus && gOv(l.who) && (!reg || !l.region || l.region === reg));
}
function ciWho(l) {
  const g = l.who === 'boys' ? 'Boys' : l.who === 'girls' ? 'Girls' : 'Boys & Girls';
  return l.region ? l.region + ' ' + g : 'everyone (' + g + ')';
}
// ---- Planned check-ins: Avi lists mandatory check-ins in 'Planned Check-Ins'; admins start each with one tap ----
const PLAN_CI = 'Planned Check-Ins';
const TRIP_DAY = { thu: '2027-02-11', fri: '2027-02-12', sha: '2027-02-13', sat: '2027-02-13', sun: '2027-02-14', mon: '2027-02-15' };
function plannedCheckins() {
  const sh = book().getSheetByName(PLAN_CI); if (!sh) return [];
  const rows = sh.getDataRange().getDisplayValues(), started = {};
  ciLists().forEach(l => { const m = String(l.id).match(/^pl-([a-z0-9]+)-/); if (m) started[m[1]] = true; });
  return rows.slice(1).map(r => {
    const name = String(r[0] || '').trim(); if (!name) return null;
    const day = TRIP_DAY[norm(r[1]).slice(0, 3)] || '';
    const tm = hm(r[2]);   // 24h "HH:MM", Israel time
    const who = /^b/i.test(r[3]) ? 'boys' : /^g/i.test(r[3]) ? 'girls' : 'all';
    const region = /^all/i.test(r[4]) ? '' : String(r[4] || '').trim();
    const id = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, name + '|' + r[1] + '|' + r[2] + '|' + who + '|' + region)).replace(/[^A-Za-z0-9]/g, '').slice(0, 10).toLowerCase();
    return { id, name: name.slice(0, 60), day: String(r[1] || ''), time: String(r[2] || ''), due: day && tm ? day + 'T' + tm + ':00+02:00' : '', who, region,
      notify: !/^n/i.test(r[5]), started: !!started[id] };
  }).filter(Boolean);
}
function ciState() {
  const L = ciLists();
  const keep = {};
  const dayAgo = Date.now() - 36 * 3600 * 1000;
  L.forEach(l => { if (!l.closed || new Date(l.at).getTime() > dayAgo) keep[l.id] = true; });
  let planned = []; try { planned = plannedCheckins(); } catch (x) {}
  return { planned, lists: L.filter(l => keep[l.id]).map(l => { const o = Object.assign({}, l); delete o.row; return o; }),
    recs: ciRecs().filter(r => keep[r.ci]).map(r => ({ at: r.at, ci: r.ci, id: r.id, by: r.by, m: r.m })) };
}
function ciSync(b, admin) {
  const lists = ciLists();
  const known = {}; lists.forEach(l => { known[l.id] = l; });
  const cl = tab(CIL, CIL_H);
  (admin ? (b.create || []) : []).forEach(n => {
    const id = String(n.id || '').slice(0, 20);
    if (!id || known[id]) return;
    const row = [id, String(n.name || 'Check-in').slice(0, 60), ['boys', 'girls'].includes(n.who) ? n.who : 'all',
      String(n.region || '').slice(0, 60), String(n.bus || '').slice(0, 20), String(n.by || '').slice(0, 40), new Date(n.at || Date.now()), ''];
    cl.appendRow(row);
    known[id] = { id, name: row[1], row: cl.getLastRow() };
  });
  (admin ? (b.close || []) : []).forEach(id => { const l = known[id]; if (l && l.row && !l.closed) cl.getRange(l.row, 8).setValue(new Date()); });
  const recs = ciRecs();
  const have = {}; recs.forEach(r => { have[r.ci + '|' + r.id] = r; });
  const kids = {}; links().forEach(k => { kids[k.id] = k; });
  const sh = tab(CI, CI_H);
  const add = [];
  (b.items || []).forEach(it => {
    const k = kids[it.id], l = known[it.ci];
    if (!k || !l || have[it.ci + '|' + it.id]) return;
    have[it.ci + '|' + it.id] = true;
    add.push([new Date(it.at || Date.now()), l.name, k.name, k.g === 'boys' ? 'Boys' : 'Girls', String(it.by || '').slice(0, 40), it.m === 'scan' ? 'Scan' : 'Checked off', it.ci, it.id]);
  });
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
  // Undo: remove a check-in (bottom-up so row numbers stay right)
  const del = [];
  (b.undo || []).forEach(u => { const r = have[u.ci + '|' + u.id]; if (r && r.row) del.push(r.row); });
  del.sort((a, c) => c - a).forEach(r => sh.deleteRow(r));
  return Object.assign({ ok: true }, ciState());
}
// Staff roster for check-ins (codes are only sent with the staff password)
function roster() {
  return links().map(k => ({ id: k.id, name: k.name, g: k.g, region: k.region, bus: k.bus, phone: k.phone, code: normCode(k.code), login: k.login }));
}

// ---- Staff Roster tab -> app Contacts (name, role, region, gender, phone; never email or notes) ----
function contactRows() {
  const sh = book().getSheetByName('Staff Roster');
  if (!sh) return [];
  const v = sh.getDataRange().getDisplayValues();
  const hr = v.findIndex(r => r.some(c => norm(c) === 'lastname'));
  if (hr < 0) return [];
  const H = v[hr].map(norm);
  const col = name => H.indexOf(name);
  const c = { last: col('lastname'), first: col('firstname'), role: col('role'), region: col('region'), gender: col('gender'), phone: H.findIndex(h => h.indexOf('phone') >= 0) };
  const get = (r, k) => c[k] >= 0 ? String(r[c[k]] || '').trim() : '';
  return v.slice(hr + 1).filter(r => get(r, 'last') || get(r, 'first')).map(r => {
    const d = get(r, 'phone').replace(/\D/g, '');
    return [get(r, 'first'), get(r, 'last'), get(r, 'role'), get(r, 'region'), get(r, 'gender').slice(0, 1).toUpperCase(), d ? '+' + d : ''];
  });
}

const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doGet() {
  return json(state());
}

function doPost(e) {
  const fail = msg => json({ ok: false, err: msg });
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (x) { return fail('Something went wrong. Please try again.'); }
  const isStaff = () => staffKey() && b.key === staffKey();
  // Quick staff read for the check-in screen (no lock needed)
  if (b.action === 'ciState') return isStaff() ? json(Object.assign({ ok: true }, ciState())) : fail('Wrong staff password.');
  // A logged-in kid: which open check-ins are for them, and are they checked in yet
  if (b.action === 'kidCI') {
    const k = kidByCode(b.code);
    if (!k) return fail('Not logged in.');
    const mine = ciLists().filter(l => !l.closed && (l.who === 'all' || l.who === k.g) && (!l.region || l.region === k.region) && (!l.bus || l.bus === k.bus));
    const got = {}; ciRecs().forEach(r => { if (r.id === k.id) got[r.ci] = r.at; });
    return json({ ok: true, lists: mine.map(l => ({ id: l.id, name: l.name, who: l.who, region: l.region, bus: l.bus, at: l.at, done: !!got[l.id], doneAt: got[l.id] || '' })) });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  HOLDING = true;
  try {
    if (b.action === 'login') return json(login(b));
    // A student picked their name on first open: note it in Student Links (no password)
    if (b.action === 'hello') {
      const k = links().find(x => x.id === String(b.id || '')) || links(true).find(x => x.id === String(b.id || ''));
      if (!k) return fail('Unknown student.');
      const sh = linkSheet(), now = new Date();
      if (!k.login) sh.getRange(k.row, LC['First login'] + 1).setValue(now);
      sh.getRange(k.row, LC['Last seen'] + 1).setValue(now);
      CacheService.getScriptCache().remove('links');
      return json({ ok: true });
    }
    if (b.action === 'ciSync') return isStaff() ? json(ciSync(b, false)) : fail('Wrong staff password.');
    // Visit planning is admin-only
    const isAdm = () => adminKey() && b.key === adminKey();
    if (b.action === 'visitPlan') return isAdm() ? json(visitPlan()) : fail('Wrong admin password.');
    if (b.action === 'visitSave') { if (!isAdm()) return fail('Wrong admin password.'); try { return json(visitSave(b)); } catch (x) { return fail(String(x.message || x)); } }
    // Admins create and close check-ins; staff only scan into them
    if (b.action === 'ciAdmin') {
      if (!(adminKey() && b.key === adminKey())) return fail('Wrong admin password.');
      // One live check-in per region (Boys and Girls count separately). An everyone check-in overrides and closes the rest.
      const close = (b.close || []).slice(), overridden = [];
      for (const n of (b.create || [])) {
        const hit = ciConflicts(n, ciLists().filter(l => !close.includes(l.id)));
        if (!hit.length) continue;
        if (n.bus) continue;
        if (n.region) return fail('“' + hit[0].name + '” is already live for ' + ciWho(hit[0]) + '. Close it first, then start this one.');
        hit.forEach(l => { close.push(l.id); overridden.push(l.name); });
      }
      const r = ciSync({ create: b.create, close: close }, true);
      r.overridden = overridden;
      try { r.planned = plannedCheckins(); } catch (x) { r.planned = []; }
      const L = links();
      r.regions = [...new Set(L.map(k => k.region).filter(Boolean))].sort();
      r.buses = [...new Set(L.map(k => k.bus).filter(Boolean))].sort();
      r.counts = {}; L.forEach(k => { r.counts[k.id] = { g: k.g, region: k.region, bus: k.bus }; });
      if (b.notify && (b.create || []).length) {
        const n = b.create[0];
        sendAlert({ aud: 'staff', title: 'New Check-In', body: String(n.name || 'Check-in') + ' is live. Open Advisors Hub > Check-In and tap each student as you see them.', by: n.by });
      }
      return json(r);
    }
    const isAdmin = () => adminKey() && b.key === adminKey();
    if (b.action === 'adminCheck') return isAdmin() ? json({ ok: true, staffKey: staffKey() }) : fail('Wrong admin password.');  // admins also get into the Advisors Hub
    if (b.action === 'sendAlert') return isAdmin() ? json(sendAlert(b)) : fail('Wrong admin password.');
    if (b.action === 'adminLog') return isAdmin() ? json({ ok: true, alerts: alertRows(true) }) : fail('Wrong admin password.');
    if (b.action === 'staff') return isStaff() ? json(Object.assign(state(true), { sched: staffRows(), roster: roster() }, ciState())) : fail('Wrong staff password.');
    if (!isOpen()) return fail('Visit choices are closed. Message Rabbi Locker if you need a change.');
    let s;
    if (b.code) {
      // Logged in with a personal link: the code proves who it is
      const k = kidByCode(b.code);
      s = k && students().find(x => x.id === k.id);
      if (!s) return fail('Your login didn’t work. Open your personal link again, or message Rabbi Locker.');
    } else {
      s = students().find(x => x.id === b.id);
      if (!s) return fail('We couldn’t find that name. Message Rabbi Locker.');
    }
    if (!b.code && norm(b.region) !== norm(s.region)) {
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

// Run once from the editor to build the Student Links tab right away (it also builds itself on first use).
function buildStudentLinks() { links(true); tab(CIL, CIL_H); tab(CI, CI_H); }

// Run once from the editor after adding the alert feature, so Google asks for the "connect to an external service" permission.
function authorizeAlerts() { UrlFetchApp.fetch('https://onesignal.com', { muteHttpExceptions: true }); alertSheet(); }
