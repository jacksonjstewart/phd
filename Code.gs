/************************************************************************
 * PhD Pro© — Apps Script backend
 * --------------------------------------------------------------------
 * Endpoints (all GET):
 *   ?action=getNwCompletions&date=YYYY-MM-DD        → { date, tasks: [ids done that date] }
 *   ?action=addNwCompletion&date=…&task=ID          → { date, tasks: [...] }
 *   ?action=getNwHistory                            → { days: { 'YYYY-MM-DD': [task ids] } }
 *   ?action=getWeights                              → program dates + weights (see PROGRAM + WEIGHTS)
 *   ?action=getCascade                              → both cascades + weekly progress ledger
 *   (getWeights also keeps a daily snapshot on NW_Snapshot and auto-archives the old phase when the Start Date changes)
 *   ?action=getArchive                              → every archived phase (permanent record)
 *   ?action=archivePhase[&name=…]                   → freezes the current phase into the archive (once; idempotent)
 *   (no action)                                     → { ok, service, actions[] }   (health check)
 *
 * Sheets used (same workbook):
 *   THE GREAT WINTER   program start/end dates + daily weights   (read-only)
 *   PHYSIQUE ACADEMY   starting weight + weekly plan             (read-only)
 *   Pers Casc / PhD Casc   the two cascades                      (read-only)
 *   NW_Completions     one row per date+task                     (written)
 *   NW_CascadeSnap / NW_CascadeLog   cascade state + transitions (written)
 *   NW_Archive         one row per finished phase, full JSON summary (written, NEVER deleted)
 *   ARCHIVE – <name>   readable static snapshot of each finished phase (written)
 *
 * DEPLOY: save → Deploy → Manage deployments → edit (pencil) →
 *         Version: New version → Deploy (keeps the same web-app URL).
 ************************************************************************/

var NW_COMPLETIONS_SHEET = 'NW_Completions';   // Nightwing Dailies — date+task rows
// Three daily phases (00–08 Nightwing · 08–16 Dr. Jones · 16–24 Nordic Father). Only Nightwing defines a "perfect day".
var NW_CORE   = ['wake-0430','hydration-supps','training-complete','cals-protein'];
var NW_SLOT4  = ['sauna','hygiene','push-pull-raise'];          // Nightwing item 4: Sauna OR Full Hygiene ('push-pull-raise' = retired tile, still counts on old days)
var NW_JONES  = ['jn-inbox','jn-finance','jn-schedule','jn-canvas','jn-journal'];
var NW_FATHER = ['nf-phone','nf-workout','nf-nutrition','nf-ritual','nf-tidy'];
var NW_TASK_IDS = NW_CORE.concat(NW_SLOT4, NW_JONES, NW_FATHER);
function nwHas_(set, id) { return set.indexOf(id) !== -1; }
function nwNightDone_(set) { return NW_CORE.every(function (i) { return nwHas_(set, i); }) && NW_SLOT4.some(function (i) { return nwHas_(set, i); }); }
function nwAllDone_(set, ids) { return ids.every(function (i) { return nwHas_(set, i); }); }
var NW_START_DATE     = '2026-11-11';                     // fallback only — the sheet's Start Date wins (see programStart_)

/* =====================================================================
 * ROUTER
 * ===================================================================== */
function doGet(e) {
  var action = (e && e.parameter && e.parameter.action) || '';

  if (action === 'getNwCompletions') {
    var nwDate = (e.parameter && e.parameter.date) || '';
    return json_(getNwCompletions_(nwDate));
  }
  if (action === 'getNwHistory') {
    return json_(getNwHistory_());
  }
  if (action === 'getCascade') {
    return json_(getCascade_());
  }
  if (action === 'getWeights') {
    return json_(withSnapshot_(getWeights_()));
  }
  if (action === 'getArchive') {
    return json_(getArchive_());
  }
  if (action === 'archivePhase') {
    return json_(archivePhase_((e.parameter && e.parameter.name) || ''));
  }
  if (action === 'addNwCompletion') {
    var nwDate2 = (e.parameter && e.parameter.date) || '';
    var nwTask  = (e.parameter && e.parameter.task) || '';
    return json_(addNwCompletion_(nwDate2, nwTask));
  }

  // No/unknown action → health check.
  return json_({ ok: true, service: 'PhD Pro', actions: ['getNwCompletions', 'addNwCompletion', 'getNwHistory', 'getWeights', 'getCascade', 'getArchive', 'archivePhase'] });
}

/* =====================================================================
 * NIGHTWING DAILIES LEDGER — one row per (date, task) pair, so the five
 * tiles sync across devices.
 * ===================================================================== */

// Today in the script time zone, plus one day of slack for clock/zone skew.
function latestAllowedDate_() {
  var tz = Session.getScriptTimeZone() || 'America/Edmonton';
  return Utilities.formatDate(new Date(new Date().getTime() + 24 * 3600 * 1000), tz, 'yyyy-MM-dd');
}

// Program day 1 = the sheet's "Start Date" (so a reset/new cycle needs no code change); falls back to NW_START_DATE.
var _progStartCache_ = null;
function programStart_() {
  if (_progStartCache_) return _progStartCache_;
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone();
    var dv = findTab_(ss, ['GREAT WINTER', 'WINTER'], true).getDataRange().getValues();
    var ls = findLabel_(dv, /^start date$/i);
    var iso = ls ? isoOf_(rightOf_(dv, ls.r, ls.c, false), tz, Number(Utilities.formatDate(new Date(), tz, 'yyyy'))) : null;
    if (iso) return (_progStartCache_ = iso);
  } catch (err) {}
  return (_progStartCache_ = NW_START_DATE);
}

// All task ids done on a given date.
function getNwCompletions_(rawDate) {
  var date = normalizeDate_(rawDate) || todayInScriptTz_();
  var sheet = nwCompletionsSheet_();
  var last  = sheet.getLastRow();
  if (last < 2) return { date: date, tasks: [] };

  var values = sheet.getRange(2, 1, last - 1, 2).getValues(); // [date, task]
  var seen = {}, out = [];
  for (var i = 0; i < values.length; i++) {
    var d = normalizeDate_(values[i][0]);
    var t = String(values[i][1] || '').trim();
    if (d === date && t && !seen[t]) { seen[t] = true; out.push(t); }
  }
  return { date: date, tasks: out };
}

// Record one task done on one date. Idempotent per (date, task).
function addNwCompletion_(rawDate, rawTask) {
  var date = normalizeDate_(rawDate) || todayInScriptTz_();
  var task = String(rawTask || '').trim();
  if (!task || NW_TASK_IDS.indexOf(task) === -1 || date < programStart_() || date > latestAllowedDate_()) return getNwCompletions_(date);

  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return getNwCompletions_(date);
  }

  try {
    var sheet   = nwCompletionsSheet_();
    var current = getNwCompletions_(date).tasks;
    if (current.indexOf(task) === -1) {
      sheet.appendRow([date, task]);
      current.push(task);
    }
    return { date: date, tasks: current };
  } finally {
    lock.releaseLock();
  }
}

// Every Nightwing completion on record, grouped by date (de-duplicated).
function getNwHistory_() {
  var sheet = nwCompletionsSheet_();
  var last  = sheet.getLastRow();
  var days  = {};
  if (last >= 2) {
    var values = sheet.getRange(2, 1, last - 1, 2).getValues();
    for (var i = 0; i < values.length; i++) {
      var d = normalizeDate_(values[i][0]);
      var t = String(values[i][1] || '').trim();
      if (!d || d < programStart_() || NW_TASK_IDS.indexOf(t) === -1) continue;
      if (!days[d]) days[d] = [];
      if (days[d].indexOf(t) === -1) days[d].push(t);
    }
  }
  return { days: days };
}

function nwCompletionsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(NW_COMPLETIONS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(NW_COMPLETIONS_SHEET);
    sheet.getRange(1, 1, 1, 2).setValues([['date', 'task']]);
  }
  return sheet;
}

/* ---- Weights: PHYSIQUE ACADEMY (baseline + weekly) and first tab (daily) ---- */
function numOrNull_(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var n = parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
  return isFinite(n) ? n : null;
}

/* =====================================================================
 * PROGRAM + WEIGHTS  (getWeights_)
 * Everything is located by TAB NAME and CELL LABEL, never by fixed position, so
 * adding rows, extending the end date, or shifting blocks around does not break it.
 *
 *   Tab "…GREAT WINTER…"  (falls back to any tab containing WINTER, then the first tab)
 *       label "Start Date"  → value to its right   (program day 1)
 *       label "End Date"    → value to its right   (last day; rows may be added below)
 *       label "OF"          → number to its right  (total weeks; optional)
 *       daily table         → header row containing "Date" and "Weight"; one row per day,
 *                             read until the sheet's last row (so extending the table just works).
 *   Tab "…PHYSIQUE…"
 *       label "Starting Weight" → numeric value to its right  (baseline)
 *       weekly table        → header row "Week | Date | Min | Exact | Max | CHECK-IN";
 *                             every following row whose first cell reads "WEEK n".
 *
 * Returned (all backward compatible):
 *   { ok, start:'YYYY-MM-DD', end:'YYYY-MM-DD', totalDays, totalWeeks, baseline,
 *     labels[], min[], target[], max[], actual[],
 *     daily[]  → weight for day 1, 2, 3 … (null where a day has no weigh-in) }
 *   Any missing piece comes back null/empty instead of failing the whole call.
 * ===================================================================== */
function normName_(s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').replace(/\s+/g, ' ').trim(); }

// App-written tabs (archives, snapshots, ledgers) are never program tabs, even though an archive tab's name
// contains the phase title ("ARCHIVE – THE GREAT WINTER …"). Exclude them so lookups always hit the live tab.
function isSystemTab_(name) { var n = normName_(name); return n.indexOf('ARCHIVE') === 0 || n.indexOf('NW ') === 0; }

function findTab_(ss, needles, fallbackFirst) {
  var sheets = ss.getSheets().filter(function (s) { return !isSystemTab_(s.getName()); }), i, j;
  for (j = 0; j < needles.length; j++)
    for (i = 0; i < sheets.length; i++)
      if (normName_(sheets[i].getName()).indexOf(needles[j]) !== -1) return sheets[i];
  return fallbackFirst ? sheets[0] : null;
}

// Scan the top-left block of a tab for a cell whose text matches `re`; returns {r,c} (0-based) or null.
function findLabel_(vals, re, fromRow) {
  for (var r = fromRow || 0; r < vals.length; r++)
    for (var c = 0; c < vals[r].length; c++) {
      var v = vals[r][c];
      if (v !== '' && v !== null && re.test(String(v instanceof Date ? '' : v).trim())) return { r: r, c: c };
    }
  return null;
}

// First non-empty cell to the right of (r,c) on the same row (skips merged-cell blanks), within 8 columns.
function rightOf_(vals, r, c, wantNumber) {
  for (var k = c + 1; k < Math.min(vals[r].length, c + 9); k++) {
    var v = vals[r][k];
    if (v === '' || v === null) continue;
    if (wantNumber) {                                   // strict: real numbers or plain "164.0" / "164 lb" only — never dates like "13-Oct"
      if (v instanceof Date) continue;
      if (typeof v === 'number') return v;
      var m = String(v).trim().match(/^(-?\d+(?:\.\d+)?)\s*(?:lbs?|kg)?$/i);
      if (m) return parseFloat(m[1]);
      continue;
    }
    return v;
  }
  return null;
}

var MONTHS_ = { jan:0, feb:1, mar:2, apr:3, may:4, jun:5, jul:6, aug:7, sep:8, oct:9, nov:10, dec:11 };
// Date cell → 'YYYY-MM-DD'. Accepts real Dates, "13-Oct-2026", "13-Oct" (year from refYear), "2026-10-13".
function isoOf_(v, tz, refYear) {
  if (v instanceof Date && !isNaN(v)) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var s = String(v === null || v === undefined ? '' : v).trim(), m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return m[1] + '-' + m[2] + '-' + m[3];
  if ((m = s.match(/^(\d{1,2})[-\s]([A-Za-z]{3})[A-Za-z]*(?:[-\s,]+(\d{2,4}))?$/))) {
    var mo = MONTHS_[m[2].toLowerCase()]; if (mo === undefined) return null;
    var y = m[3] ? (m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3])) : refYear;
    return y + '-' + ('0' + (mo + 1)).slice(-2) + '-' + ('0' + Number(m[1])).slice(-2);
  }
  return null;
}
function dayDiff_(a, b) { return Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 86400000); }

// Phase name = first non-empty cell of the program tab's top row, emoji stripped.
function phaseTitle_(dv) {
  var t = '', c;
  for (c = 0; c < (dv[0] || []).length && !t; c++) if (String(dv[0][c]).trim()) t = String(dv[0][c]).trim();
  return t.replace(/[^\x20-\x7E]/g, '').replace(/\s+/g, ' ').trim();
}

function getWeights_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone();
    var daily = findTab_(ss, ['GREAT WINTER', 'WINTER'], true);
    var phys  = findTab_(ss, ['PHYSIQUE'], false);
    var out = { ok: true, start: null, end: null, totalDays: null, totalWeeks: null, baseline: null,
                labels: [], min: [], target: [], max: [], actual: [], daily: [] };
    var i, r, c;

    // ---- program dates (daily tab) ----
    var dv = daily.getDataRange().getValues();
    out.name = phaseTitle_(dv) || 'New Phase';
    var yr = Number(Utilities.formatDate(new Date(), tz, 'yyyy'));
    var ls = findLabel_(dv, /^start date$/i), le = findLabel_(dv, /^end date$/i);
    if (ls) out.start = isoOf_(rightOf_(dv, ls.r, ls.c, false), tz, yr);
    if (le) out.end   = isoOf_(rightOf_(dv, le.r, le.c, false), tz, yr);

    // ---- daily weights: header row has "Date" and "Weight" ----
    var hdr = null;
    for (r = 0; r < Math.min(dv.length, 15) && !hdr; r++) {
      var dc = -1, wc = -1;
      for (c = 0; c < dv[r].length; c++) {
        var t = String(dv[r][c] instanceof Date ? '' : dv[r][c]).trim().toLowerCase();
        if (t === 'date' && dc < 0) dc = c;
        if (t === 'weight' && wc < 0) wc = c;
      }
      if (dc >= 0 && wc >= 0) hdr = { r: r, dc: dc, wc: wc };
    }
    if (hdr) {
      var rows = [], firstIso = null;
      for (r = hdr.r + 1; r < dv.length; r++) {
        var iso = isoOf_(dv[r][hdr.dc], tz, yr);
        if (!iso) continue;
        if (!firstIso) firstIso = iso;
        rows.push({ iso: iso, w: numOrNull_(dv[r][hdr.wc]) });
      }
      if (!out.start && firstIso) out.start = firstIso;           // last-resort: first dated row
      if (out.start) {
        for (i = 0; i < rows.length; i++) {
          var k = dayDiff_(out.start, rows[i].iso);
          if (k < 0 || k > 800) continue;
          while (out.daily.length <= k) out.daily.push(null);
          out.daily[k] = rows[i].w;
        }
        while (out.daily.length && out.daily[out.daily.length - 1] === null) out.daily.pop();
      }
    }

    // ---- program length ----
    if (out.start && out.end) {
      out.totalDays = dayDiff_(out.start, out.end) + 1;           // inclusive of both ends (Oct 13 → Feb 1 = 112 days = 16 weeks)
      out.totalWeeks = Math.ceil(out.totalDays / 7);
    }
    var lo = findLabel_(dv, /^of$/i);
    if (lo) { var tw = rightOf_(dv, lo.r, lo.c, true); if (tw && tw > 0 && tw < 200) out.totalWeeks = tw; }

    // ---- baseline + weekly plan (physique tab) ----
    if (phys) {
      var pv = phys.getDataRange().getValues();
      var lb = findLabel_(pv, /^starting weight$/i);
      if (lb) out.baseline = rightOf_(pv, lb.r, lb.c, true);
      var wh = null;
      for (r = 0; r < Math.min(pv.length, 20) && !wh; r++) {
        if (/^week$/i.test(String(pv[r][0]).trim())) {
          var m = { r: r, min: -1, exact: -1, max: -1, chk: -1 };
          for (c = 0; c < pv[r].length; c++) {
            var h = String(pv[r][c]).trim().toLowerCase();
            if (h === 'min') m.min = c; else if (h === 'exact') m.exact = c; else if (h === 'max') m.max = c;
            else if (h === 'check-in' || h === 'checkin') m.chk = c;
          }
          if (m.min >= 0 && m.exact >= 0 && m.max >= 0) wh = m;
        }
      }
      if (wh) {
        for (r = wh.r + 1; r < pv.length; r++) {
          var lab = String(pv[r][0]).trim();
          if (!/^week\s*\d+/i.test(lab)) break;
          out.labels.push(lab.replace(/^week\s*/i, 'W').replace(/\s+/g, ''));
          out.min.push(numOrNull_(pv[r][wh.min]));
          out.target.push(numOrNull_(pv[r][wh.exact]));
          out.max.push(numOrNull_(pv[r][wh.max]));
          out.actual.push(wh.chk >= 0 ? numOrNull_(pv[r][wh.chk]) : null);
        }
      }
    }
    if (out.baseline === null && out.daily.length && out.daily[0] !== null) out.baseline = out.daily[0];
    return out;
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

/* =====================================================================
 * CASCADES — "Pers Casc" and "PhD Casc" tabs (read-only mirror + progress ledger)
 *   Layout (both tabs): row 3 = headers; data from row 4.
 *   A Desk · B Subcategory · C ✅ · D Task · E Status · F Scheduled · G Next Due · H Days Until Act
 *   Rows are in priority order. Desk/Subcategory are merged cells (filled down here).
 *
 *   State of each item:  done (green) · sched (blue) · due (yellow, includes overdue)
 *   Progress = transitions  due→done, sched→done, due→sched.
 *   Each call compares against a snapshot (NW_CascadeSnap) and logs changes to
 *   NW_CascadeLog, so repeated calls never double-count. The very first call just
 *   records the baseline (nothing is credited).
 *   TWEAK cascState_() below if your Status wording differs.
 * ===================================================================== */
var CASC_TABS = [
  { key: 'pers', match: 'PERS CASC' },
  { key: 'phd',  match: 'PHD CASC'  }
];
var CASC_SNAP_SHEET = 'NW_CascadeSnap';
var CASC_LOG_SHEET  = 'NW_CascadeLog';

function cascState_(check, status, sched, tz) {
  var st = String(status || '').toLowerCase();
  var sc = (sched instanceof Date) ? 'date' : String(sched || '').trim();
  var hasSched = sc !== '' && !/^n\/?a$/i.test(sc);
  if (check === true || /^(done|complete|current|ok)/.test(st)) return 'done';
  if (/sched|booked|appoint/.test(st) || hasSched) {
    // a scheduled date that is today or already past = overdue / due now (yellow), not blue
    if (sched instanceof Date && tz) {
      var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      if (Utilities.formatDate(sched, tz, 'yyyy-MM-dd') <= today) return 'due';
    }
    return 'sched';
  }
  return 'due';
}

function cascDate_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var t = String(v || '').trim();
  return (t && !/^n\/?a$/i.test(t)) ? t : '';
}

function readCascade_(tab, tz) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sheets = ss.getSheets(), sh = null, i;
  for (i = 0; i < sheets.length; i++) {
    if (sheets[i].getName().toUpperCase().replace(/\s+/g, ' ').indexOf(tab.match) !== -1) { sh = sheets[i]; break; }
  }
  if (!sh) return [];
  var last = sh.getLastRow();
  if (last < 4) return [];
  var v = sh.getRange(4, 1, last - 3, 8).getValues(), out = [], desk = '', sub = '';
  for (i = 0; i < v.length; i++) {
    if (String(v[i][0] || '').trim()) desk = String(v[i][0]).replace(/\s+/g, ' ').trim();
    if (String(v[i][1] || '').trim()) sub  = String(v[i][1]).replace(/\s+/g, ' ').trim();
    var task = String(v[i][3] || '').trim();
    if (!task) continue;
    out.push({
      sheet: tab.key, desk: desk, sub: sub, task: task,
      state: cascState_(v[i][2], v[i][4], v[i][5], tz),
      sched: cascDate_(v[i][5], tz), due: cascDate_(v[i][6], tz), days: numOrNull_(v[i][7])
    });
  }
  return out;
}

function getCascade_() {
  try {
    var tz = Session.getScriptTimeZone() || 'America/Edmonton';
    var items = [], t;
    for (t = 0; t < CASC_TABS.length; t++) items = items.concat(readCascade_(CASC_TABS[t], tz));

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var lock = LockService.getScriptLock(), locked = false;
    try { lock.waitLock(15000); locked = true; } catch (err) {}
    var log = [];
    try {
      var snapSh = ss.getSheetByName(CASC_SNAP_SHEET), baseline = false;
      if (!snapSh) { snapSh = ss.insertSheet(CASC_SNAP_SHEET); snapSh.getRange(1, 1, 1, 2).setValues([['key', 'state']]); baseline = true; }
      var logSh = ss.getSheetByName(CASC_LOG_SHEET);
      if (!logSh) { logSh = ss.insertSheet(CASC_LOG_SHEET); logSh.getRange(1, 1, 1, 5).setValues([['date', 'sheet', 'task', 'from', 'to']]); }

      if (locked) {
        var snap = {}, sl = snapSh.getLastRow(), j;
        if (sl >= 2) { var sv = snapSh.getRange(2, 1, sl - 1, 2).getValues(); for (j = 0; j < sv.length; j++) snap[String(sv[j][0])] = String(sv[j][1]); }
        var today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), newRows = [], changed = baseline || sl < 2;
        for (j = 0; j < items.length; j++) {
          var it = items[j], key = it.sheet + '|' + it.desk + '|' + it.task, prev = snap[key];
          if (prev !== it.state) changed = true;
          if (!baseline && sl >= 2 && prev && prev !== it.state &&
              ((it.state === 'done' && (prev === 'due' || prev === 'sched')) || (it.state === 'sched' && prev === 'due'))) {
            newRows.push([today, it.sheet, it.task, prev, it.state]);
          }
        }
        if (newRows.length) logSh.getRange(logSh.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
        if (changed && items.length) {
          var rows = items.map(function (x) { return [x.sheet + '|' + x.desk + '|' + x.task, x.state]; });
          snapSh.getRange(2, 1, Math.max(snapSh.getLastRow(), 2), 2).clearContent();
          snapSh.getRange(2, 1, rows.length, 2).setValues(rows);
        }
      }
      var ll = logSh.getLastRow();
      if (ll >= 2) {
        var lv = logSh.getRange(2, 1, ll - 1, 5).getValues();
        for (var k = 0; k < lv.length; k++) {
          var d = normalizeDate_(lv[k][0]);
          if (d && d >= programStart_()) log.push({ date: d, sheet: String(lv[k][1]), task: String(lv[k][2]), from: String(lv[k][3]), to: String(lv[k][4]) });
        }
      }
    } finally {
      if (locked) lock.releaseLock();
    }
    return {
      ok: true,
      items: items.map(function (x) { return [x.sheet, x.desk, x.sub, x.task, x.state, x.sched, x.due, x.days]; }),
      log: log
    };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// Optional: add an hourly time-driven trigger on this function so progress is
// logged even on days the dashboard isn't opened.
function cascadeTick() { getCascade_(); }

function todayInScriptTz_() {
  var tz = Session.getScriptTimeZone() || 'America/Edmonton';
  return Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
}

/* =====================================================================
 * HELPERS
 * ===================================================================== */

// Accept a Date object or a string, return 'YYYY-MM-DD' or '' if unparseable.
function normalizeDate_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    var tz = Session.getScriptTimeZone() || 'Etc/UTC';
    return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? (m[1] + '-' + m[2] + '-' + m[3]) : '';
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}



/* =====================================================================
 * PHASE ARCHIVE — permanent record of a finished phase
 * archivePhase_() reads the live program tabs, builds a complete summary
 * (weights, weekly plan vs actual, every tracked metric, tile adherence,
 * cascade progress), and stores it in:
 *   • NW_Archive           — one row per phase, JSON in column F (the app reads this)
 *   • ARCHIVE – <name>     — readable static snapshot inside the workbook
 * It is idempotent: archiving the same start date twice returns the stored copy.
 * Nothing here ever deletes or edits an existing archive row.
 * ===================================================================== */
var NW_ARCHIVE_SHEET = 'NW_Archive';

function archiveSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(NW_ARCHIVE_SHEET);
  if (!sh) { sh = ss.insertSheet(NW_ARCHIVE_SHEET); sh.getRange(1, 1, 1, 6).setValues([['id', 'name', 'start', 'end', 'archivedAt', 'json']]); sh.setFrozenRows(1); }
  return sh;
}

function readArchiveRows_() {
  var sh = archiveSheet_(), last = sh.getLastRow(), out = [];
  if (last < 2) return out;
  var v = sh.getRange(2, 1, last - 1, 6).getValues();
  for (var i = 0; i < v.length; i++) {
    var o = null; try { o = JSON.parse(v[i][5]); } catch (e) {}
    if (o) out.push({ id: String(v[i][0]), name: String(v[i][1]), start: String(v[i][2]), end: String(v[i][3]), archivedAt: String(v[i][4]), summary: o });
  }
  return out;
}

function getArchive_() {
  try { var p = readArchiveRows_(); p.sort(function (a, b) { return a.start < b.start ? 1 : -1; }); return { ok: true, phases: p }; }
  catch (err) { return { ok: false, error: String(err) }; }
}

// Header text → column index map for the daily table (tolerant of added/reordered columns).
function dailyColumns_(dv, hdr) {
  var m = {}, c;
  for (c = 0; c < dv[hdr.r].length; c++) {
    var t = String(dv[hdr.r][c] instanceof Date ? '' : dv[hdr.r][c]).trim().toLowerCase();
    if (t) m[t] = c;
  }
  return m;
}

function buildPhaseSummary_(nameOverride) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone();
  var wk = getWeights_();
  if (!wk.ok || !wk.start || !wk.end) throw new Error('Program dates not found on the program tab.');
  var daily = findTab_(ss, ['GREAT WINTER', 'WINTER'], true), dv = daily.getDataRange().getValues();
  var yr = Number(Utilities.formatDate(new Date(), tz, 'yyyy')), r, c;

  // title → phase name (first non-empty cell of row 1, stripped of emoji/year suffix decoration)
  var name = String(nameOverride || '').trim() || phaseTitle_(dv) || 'Phase';

  // locate daily table header
  var hdr = null;
  for (r = 0; r < Math.min(dv.length, 15) && !hdr; r++) {
    var dc = -1, wc = -1;
    for (c = 0; c < dv[r].length; c++) { var t = String(dv[r][c] instanceof Date ? '' : dv[r][c]).trim().toLowerCase(); if (t === 'date' && dc < 0) dc = c; if (t === 'weight' && wc < 0) wc = c; }
    if (dc >= 0 && wc >= 0) hdr = { r: r, dc: dc, wc: wc };
  }
  if (!hdr) throw new Error('Daily table header not found.');
  var col = dailyColumns_(dv, hdr);
  var total = dayDiff_(wk.start, wk.end) + 1;

  // per-day records (index = day number − 1)
  var days = []; for (var k = 0; k < total; k++) days.push({ d: null, w: null, wake: null, hrv: null, cals: null, p: null, supps: null, train: null, steam: null, done: null });
  var isTrue = function (v) { return v === true || String(v).toUpperCase() === 'TRUE'; };
  var wakeMin = function (v) { // "4:30 AM" text or a time-of-day Date → minutes since midnight
    if (v instanceof Date) return Number(Utilities.formatDate(v, tz, 'H')) * 60 + Number(Utilities.formatDate(v, tz, 'm'));
    var m = String(v).trim().match(/^(\d{1,2}):(\d{2})\s*(AM|PM)?$/i); if (!m) return null;
    var h = Number(m[1]) % 12 + (/pm/i.test(m[3] || '') ? 12 : 0); if (!m[3]) h = Number(m[1]); return h * 60 + Number(m[2]);
  };
  for (r = hdr.r + 1; r < dv.length; r++) {
    var iso = isoOf_(dv[r][hdr.dc], tz, yr); if (!iso) continue;
    var idx = dayDiff_(wk.start, iso); if (idx < 0 || idx >= total) continue;
    var g = function (h) { return col[h] === undefined ? '' : dv[r][col[h]]; };
    days[idx] = { d: iso, w: numOrNull_(g('weight')), wake: wakeMin(g('wake early')), hrv: numOrNull_(g('hrv')), cals: numOrNull_(g('cals')), p: numOrNull_(g('p')),
                  supps: g('supps') === '' ? null : isTrue(g('supps')), train: g('train') === '' ? null : isTrue(g('train')), steam: g('steam') === '' ? null : isTrue(g('steam')),
                  done: g('✅') === '' ? null : isTrue(g('✅')) };
  }
  // fill dates for blank rows
  for (k = 0; k < total; k++) if (!days[k].d) days[k].d = Utilities.formatDate(new Date(Date.parse(wk.start + 'T12:00:00Z') + k * 86400000), 'Etc/UTC', 'yyyy-MM-dd');

  // tile adherence (NW_Completions): Nightwing per-tile + "perfect days"; Dr. Jones / Nordic Father as days fully complete
  var perTile = { 'wake-0430': 0, 'hydration-supps': 0, 'training-complete': 0, 'slot4': 0, 'cals-protein': 0 };
  var dayIds = {}, nw = nwCompletionsSheet_(), nl = nw.getLastRow();
  if (nl >= 2) {
    var nv = nw.getRange(2, 1, nl - 1, 2).getValues();
    for (r = 0; r < nv.length; r++) {
      var d0 = normalizeDate_(nv[r][0]), t0 = String(nv[r][1] || '').trim();
      if (!d0 || d0 < wk.start || d0 > wk.end || NW_TASK_IDS.indexOf(t0) === -1) continue;
      (dayIds[d0] = dayIds[d0] || []);
      if (dayIds[d0].indexOf(t0) === -1) dayIds[d0].push(t0);
    }
  }
  var perfectDays = 0, perDayTiles = {}, jonesDays = 0, fatherDays = 0, fullDays = 0;
  Object.keys(dayIds).forEach(function (d) {
    var set = dayIds[d], nCount = 0;
    NW_CORE.forEach(function (i) { if (nwHas_(set, i)) { perTile[i]++; nCount++; } });
    if (NW_SLOT4.some(function (i) { return nwHas_(set, i); })) { perTile.slot4++; nCount++; }
    perDayTiles[d] = nCount;
    var nd = nwNightDone_(set), jd = nwAllDone_(set, NW_JONES), fd = nwAllDone_(set, NW_FATHER);
    if (nd) perfectDays++; if (jd) jonesDays++; if (fd) fatherDays++; if (nd && jd && fd) fullDays++;
  });

  // cascade progress (NW_CascadeLog)
  var casc = { finished: 0, byWeek: [] }; var cl = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CASC_LOG_SHEET);
  for (k = 0; k < Math.ceil(total / 7); k++) casc.byWeek.push(0);
  if (cl && cl.getLastRow() >= 2) {
    var lv = cl.getRange(2, 1, cl.getLastRow() - 1, 5).getValues();
    for (r = 0; r < lv.length; r++) {
      var ld = normalizeDate_(lv[r][0]); if (!ld || ld < wk.start || ld > wk.end) continue;
      if (String(lv[r][4]) === 'done') { casc.finished++; var wi = Math.floor(dayDiff_(wk.start, ld) / 7); if (wi >= 0 && wi < casc.byWeek.length) casc.byWeek[wi]++; }
    }
  }

  // aggregate
  var avg = function (a) { var x = a.filter(function (v) { return v !== null && !isNaN(v); }); return x.length ? x.reduce(function (s, v) { return s + v; }, 0) / x.length : null; };
  var weights = days.map(function (x) { return x.w; });
  var firstW = null, lastW = null; for (k = 0; k < weights.length; k++) { if (weights[k] !== null) { if (firstW === null) firstW = weights[k]; lastW = weights[k]; } }
  var start = wk.baseline !== null ? wk.baseline : firstW;
  var weekly = [], nWeeks = Math.ceil(total / 7);
  for (var w = 0; w < nWeeks; w++) {
    var sl = days.slice(w * 7, w * 7 + 7), wv = sl.map(function (x) { return x.w; }).filter(function (v) { return v !== null; });
    var prevEnd = null; for (k = w * 7 - 1; k >= 0 && prevEnd === null; k--) if (weights[k] !== null) prevEnd = weights[k];
    var endW = wv.length ? wv[wv.length - 1] : null, begin = prevEnd !== null ? prevEnd : (w === 0 ? start : null);
    var tilesDone = 0, tilesPossible = 0; sl.forEach(function (x) { if (x.d && x.d <= wk.end) { tilesPossible += 5; tilesDone += perDayTiles[x.d] || 0; } });
    weekly.push({ week: w + 1, from: sl[0].d, to: sl[sl.length - 1].d, startW: begin, endW: endW, change: (begin !== null && endW !== null) ? Math.round((endW - begin) * 10) / 10 : null,
                  avgW: avg(wv), plan: { min: wk.min[w] === undefined ? null : wk.min[w], target: wk.target[w] === undefined ? null : wk.target[w], max: wk.max[w] === undefined ? null : wk.max[w] },
                  weighIns: wv.length, avgWake: avg(sl.map(function (x) { return x.wake; })), avgHrv: avg(sl.map(function (x) { return x.hrv; })), avgCals: avg(sl.map(function (x) { return x.cals; })),
                  avgProtein: avg(sl.map(function (x) { return x.p; })), tilesDone: tilesDone, tilesPossible: tilesPossible, cascade: casc.byWeek[w] || 0 });
  }
  var hi = null, lo = null; weights.forEach(function (v, i) { if (v === null) return; if (hi === null || v > hi.w) hi = { w: v, day: i + 1 }; if (lo === null || v < lo.w) lo = { w: v, day: i + 1 }; });
  var goal = null; for (k = wk.target.length - 1; k >= 0; k--) if (wk.target[k] !== null) { goal = wk.target[k]; break; }
  var tilesTotal = 0; Object.keys(perTile).forEach(function (t) { tilesTotal += perTile[t]; });
  var elapsed = Math.min(total, Math.max(0, dayDiff_(wk.start, Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd')) + 1));

  return {
    version: 1, name: name, start: wk.start, end: wk.end, totalDays: total, totalWeeks: nWeeks, daysElapsed: elapsed,
    weight: { start: start, end: lastW, change: (start !== null && lastW !== null) ? Math.round((lastW - start) * 10) / 10 : null, goal: goal, high: hi, low: lo, weighIns: weights.filter(function (v) { return v !== null; }).length },
    averages: { wakeMin: avg(days.map(function (x) { return x.wake; })), hrv: avg(days.map(function (x) { return x.hrv; })), cals: avg(days.map(function (x) { return x.cals; })), protein: avg(days.map(function (x) { return x.p; })) },
    adherence: { perTile: perTile, tilesDone: tilesTotal, tilesPossible: elapsed * 5, perfectDays: perfectDays, phases: { jones: jonesDays, father: fatherDays, full: fullDays }, trainDays: days.filter(function (x) { return x.train === true; }).length,
                 steamDays: days.filter(function (x) { return x.steam === true; }).length, suppsDays: days.filter(function (x) { return x.supps === true; }).length },
    cascade: { finished: casc.finished, byWeek: casc.byWeek },
    weekly: weekly,
    daily: days.map(function (x) { return { d: x.d, w: x.w, wake: x.wake, hrv: x.hrv, cals: x.cals, p: x.p }; }),
    plan: { labels: wk.labels, min: wk.min, target: wk.target, max: wk.max }
  };
}

function slug_(s) { return String(s).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 40) || 'phase'; }

// Stores a finished summary (never overwrites an existing phase with the same start date).
function archiveSummary_(sum) {
  var id = slug_(sum.name) + '-' + sum.start;
  var existing = readArchiveRows_().filter(function (p) { return p.id === id || p.start === sum.start; })[0];
  if (existing) return { ok: true, existed: true, phase: existing };
  var tz = Session.getScriptTimeZone() || 'America/Edmonton', stamp = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd'T'HH:mm:ss");
  archiveSheet_().appendRow([id, sum.name, sum.start, sum.end, stamp, JSON.stringify(sum)]);
  writeArchiveSnapshot_(sum);
  return { ok: true, existed: false, phase: { id: id, name: sum.name, start: sum.start, end: sum.end, archivedAt: stamp, summary: sum } };
}

function archivePhase_(nameOverride) {
  var lock = LockService.getScriptLock(), locked = false;
  try { lock.waitLock(20000); locked = true; } catch (e) {}
  try { return archiveSummary_(buildPhaseSummary_(nameOverride)); }
  catch (err) { return { ok: false, error: String(err) }; }
  finally { if (locked) lock.releaseLock(); }
}

/* ---- Automatic seal when the sheet's Start Date changes ----
 * Once a day (on the first app sync) the current phase is saved to ONE overwritten row on NW_Snapshot.
 * If the Start Date later changes, that last snapshot is moved into the permanent archive before the
 * new phase takes over — so editing the dates never loses the old phase (worst case: its final day). */
function snapshotSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName('NW_Snapshot');
  if (!sh) { sh = ss.insertSheet('NW_Snapshot'); sh.getRange(1, 1, 1, 3).setValues([['start', 'savedDate', 'json']]); sh.getRange(2, 1, 1, 3).setNumberFormat('@'); }
  return sh;
}
function withSnapshot_(res) {
  if (!res || !res.ok || !res.start) return res;
  var lock = LockService.getScriptLock(), locked = false;
  try {
    try { lock.waitLock(8000); locked = true; } catch (e) { return res; }
    var sh = snapshotSheet_(), row = sh.getRange(2, 1, 1, 3).getValues()[0], tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    var snapStart = normalizeDate_(row[0]) || '', saved = normalizeDate_(row[1]) || '', today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    if (snapStart && snapStart !== res.start) {                       // the Start Date changed → seal the old phase
      var old = null; try { old = JSON.parse(row[2]); } catch (e) {}
      if (old && old.start) archiveSummary_(old);
      sh.getRange(2, 1, 1, 3).setNumberFormat('@').setValues([['', '', '']]); snapStart = ''; saved = '';
    }
    if (today >= res.start && saved !== today) {                       // refresh the day's snapshot
      var sum = buildPhaseSummary_('');
      sh.getRange(2, 1, 1, 3).setNumberFormat('@').setValues([[res.start, today, JSON.stringify(sum)]]);
    }
  } catch (err) {
  } finally { if (locked) lock.releaseLock(); }
  return res;
}

// Readable, static copy inside the workbook (values only — survives even if the app is retired).
function writeArchiveSnapshot_(s) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), nm = ('ARCHIVE – ' + s.name).slice(0, 90), i = 2;
  while (ss.getSheetByName(nm)) nm = ('ARCHIVE – ' + s.name).slice(0, 84) + ' (' + (i++) + ')';
  var sh = ss.insertSheet(nm), rows = [];
  var f1 = function (v) { return v === null || v === undefined ? '' : Math.round(v * 10) / 10; };
  var clock = function (m) { if (m === null || m === undefined) return ''; var h = Math.floor(m / 60), mm = Math.round(m % 60); return (h % 12 || 12) + ':' + ('0' + mm).slice(-2) + (h < 12 ? ' AM' : ' PM'); };
  rows.push([s.name, '', '', '', '', '', '', '', '', '', '']);
  rows.push([s.start + ' → ' + s.end + '  (' + s.totalDays + ' days, ' + s.totalWeeks + ' weeks)', '', '', '', '', '', '', '', '', '', '']);
  rows.push(['', '', '', '', '', '', '', '', '', '', '']);
  rows.push(['WEIGHT', 'Start', 'End', 'Change', 'Goal', 'Highest', 'Lowest', 'Weigh-ins', '', '', '']);
  rows.push(['', f1(s.weight.start), f1(s.weight.end), f1(s.weight.change), f1(s.weight.goal), s.weight.high ? s.weight.high.w : '', s.weight.low ? s.weight.low.w : '', s.weight.weighIns, '', '', '']);
  rows.push(['', '', '', '', '', '', '', '', '', '', '']);
  rows.push(['ADHERENCE', 'Tiles done', 'Possible', 'Perfect days', 'Training days', 'Steam days', 'Supps days', 'Cascade items', 'Jones days', 'Father days', 'All-3 days']);
  rows.push(['', s.adherence.tilesDone, s.adherence.tilesPossible, s.adherence.perfectDays, s.adherence.trainDays, s.adherence.steamDays, s.adherence.suppsDays, s.cascade.finished, (s.adherence.phases || {}).jones || 0, (s.adherence.phases || {}).father || 0, (s.adherence.phases || {}).full || 0]);
  rows.push(['', '', '', '', '', '', '', '', '', '', '']);
  rows.push(['AVERAGES', 'Wake', 'HRV', 'Cals', 'Protein', '', '', '', '', '', '']);
  rows.push(['', clock(s.averages.wakeMin), f1(s.averages.hrv), f1(s.averages.cals), f1(s.averages.protein), '', '', '', '', '', '']);
  rows.push(['', '', '', '', '', '', '', '', '', '', '']);
  rows.push(['WEEK', 'From', 'To', 'Start wt', 'End wt', 'Change', 'Plan min', 'Plan target', 'Plan max', 'Tiles', 'Cascade']);
  s.weekly.forEach(function (w) { rows.push([w.week, w.from, w.to, f1(w.startW), f1(w.endW), f1(w.change), f1(w.plan.min), f1(w.plan.target), f1(w.plan.max), w.tilesDone + '/' + w.tilesPossible, w.cascade]); });
  rows.push(['', '', '', '', '', '', '', '', '', '', '']);
  rows.push(['DAY', 'Date', 'Weight', 'Wake', 'HRV', 'Cals', 'Protein', '', '', '', '']);
  s.daily.forEach(function (d, i) { rows.push([i + 1, d.d, f1(d.w), clock(d.wake), f1(d.hrv), f1(d.cals), f1(d.p), '', '', '', '']); });
  sh.getRange(1, 1, rows.length, 11).setValues(rows);
  sh.getRange(1, 1).setFontSize(14).setFontWeight('bold');
  [4, 7, 10, 13].forEach(function (r) { sh.getRange(r, 1, 1, 11).setFontWeight('bold'); });
  sh.setFrozenRows(2); sh.autoResizeColumns(1, 11);
}

// Run once from the editor to archive right now (e.g. a dry run on day 40). Safe to re-run.
function archivePhaseNow() { Logger.log(JSON.stringify(archivePhase_('')).slice(0, 300)); }

/* =====================================================================
 * ONE-TIME MAINTENANCE — retired features' sheet tabs
 * The old Completion Ledger / Competence Points / Tenure system no longer exists.
 *   1. Run previewLegacyTabs()  → View → Logs shows what WOULD be deleted (nothing is changed).
 *   2. Run deleteLegacyTabs()   → deletes exactly those tabs (exact-name match only).
 * Google Sheets version history (File → Version history) can restore a tab if needed.
 * After running, you may delete this whole section.
 * ===================================================================== */
var LEGACY_TABS_ = ['Completions', 'CompetenceData', 'TenureData'];
var LIVE_TABS_   = ['THE GREAT WINTER', 'PHYSIQUE ACADEMY', 'Pers Casc', 'PhD Casc', 'Master', 'NW_Completions', 'NW_CascadeSnap', 'NW_CascadeLog', 'NW_Archive', 'NW_OfficeToday', 'NW_Snapshot'];

function previewLegacyTabs() { return legacyTabs_(false); }
function deleteLegacyTabs()  { return legacyTabs_(true); }

function legacyTabs_(doDelete) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), out = [];
  LEGACY_TABS_.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { out.push(name + ': not present'); return; }
    var nm = normName_(name);
    var isLive = LIVE_TABS_.some(function (l) { return normName_(l) === nm; });
    if (isLive) { out.push(name + ': SKIPPED (live tab)'); return; }
    if (ss.getSheets().length <= 1) { out.push(name + ': SKIPPED (only tab)'); return; }
    if (doDelete) { ss.deleteSheet(sh); out.push(name + ': DELETED'); }
    else out.push(name + ': would delete (' + sh.getLastRow() + ' rows)');
  });
  Logger.log(out.join('\n'));
  return out;
}
