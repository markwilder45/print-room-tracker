/**
 * Print Room Tracker — Google Sheets backend.
 *
 * Paste this whole file into Extensions → Apps Script in the
 * "print-room-tracker" Google Sheet, then Deploy → New deployment →
 * Web app (Execute as: Me, Who has access: Anyone).
 *
 * The script creates two tabs on first use:
 *   Entries — one row per logged task (soft-deleted rows stay, marked deleted)
 *   Config  — the setup (products, steps, targets, people) as JSON in cell A2
 *   ShipStation — the last ShipStation import (orders awaiting shipment, recent shipments)
 *
 * ShipStation: put the API key and secret in Project Settings → Script Properties as
 * SHIPSTATION_KEY and SHIPSTATION_SECRET, then run installShipStationSchedule once.
 */

const PASSCODE = 'CHANGE-ME';   // change here to rotate; redeploy after changing
const SCRIPT_VERSION = 20;           // 2 = pause / resume, 3 = emailed forecast reports, 4 = oldest order dates, 5 = yesterday's results + saved plans, 6 = orders at ship, carry-over, output vs target, 7 = printer load per printer group, 8 = started units + where carried-over work is waiting, 9 = no logged / not-logged hours in the report, 10 = planned-but-not-logged warning, 11 = ShipStation import, 12 = ShipStation orders read per store, 13 = ShipStation order picking, hourly import, 14 = hours only in the by-tech table, 15 = done and hours by step, 16 = step hours at target rate, 17 = today's forecast before yesterday, 18 = pull hours worked from the timeclock, 19 = auto entries for unlogged ShipStation shipments, 20 = oldest dates saved with the plan
const MAX_RECIPIENTS = 25;          // per report
const MAX_REPORTS_PER_DAY = 20;     // guards the Gmail sending quota
const ENTRY_COLS = ['id','date','start','end','employee','productId','stepId','kind','qty','distributor','printer','note','createdAt','updatedAt','deleted','startLocal','endLocal','minutes','pausedMs','pausedAt','orders','picks'];
const SEED_CONFIG = {"version": 1, "employees": [], "distributors": ["Grove", "Amazon FBA", "Direct / Retail"], "printers": [{"name": "Printer 1", "hoursPerDay": 8}], "productiveHoursPerPerson": 6.5, "workdaysPerWeek": 5, "products": [{"id": "poster", "name": "Posters", "color": 0, "completeStep": "ship", "askDistributor": false, "steps": [{"id": "prep", "name": "Image file prep & queue", "kind": "labor", "est": 30, "share": 1}, {"id": "label", "name": "Print invoice / label", "kind": "labor", "est": 30, "share": 1}, {"id": "print", "name": "Print run", "kind": "machine", "est": null, "share": 1}, {"id": "trim", "name": "Cut & trim", "kind": "labor", "est": 45, "share": 1}, {"id": "roll", "name": "Rolling", "kind": "labor", "est": 30, "share": 1}, {"id": "tube", "name": "Tubing", "kind": "labor", "est": 40, "share": 1}, {"id": "ship", "name": "Pack & ship", "kind": "labor", "est": null, "share": 1}]}, {"id": "vinyl", "name": "Vinyl / Decals", "color": 1, "completeStep": "ship", "askDistributor": false, "steps": [{"id": "prep", "name": "Image file prep & queue", "kind": "labor", "est": 30, "share": 1}, {"id": "label", "name": "Print invoice / label", "kind": "labor", "est": 30, "share": 1}, {"id": "print", "name": "Print run", "kind": "machine", "est": null, "share": 1}, {"id": "trim", "name": "Cut & trim", "kind": "labor", "est": 45, "share": 1}, {"id": "weed", "name": "Weeding (peel excess)", "kind": "labor", "est": 20, "share": 1}, {"id": "roll", "name": "Rolling", "kind": "labor", "est": 30, "share": 1}, {"id": "tube", "name": "Tubing", "kind": "labor", "est": 40, "share": 1}, {"id": "ship", "name": "Pack & ship", "kind": "labor", "est": null, "share": 1}]}, {"id": "canvas", "name": "Canvas", "color": 2, "completeStep": "ship", "askDistributor": false, "steps": [{"id": "prep", "name": "Image file prep & queue", "kind": "labor", "est": 30, "share": 1}, {"id": "label", "name": "Print invoice / label", "kind": "labor", "est": 30, "share": 1}, {"id": "print", "name": "Print run", "kind": "machine", "est": null, "share": 1}, {"id": "trim", "name": "Cut & trim", "kind": "labor", "est": 45, "share": 1}, {"id": "frames", "name": "Cut / build frames", "kind": "labor", "est": 10, "share": 1}, {"id": "stretch", "name": "Stretch canvas", "kind": "labor", "est": 20, "share": 1}, {"id": "foam", "name": "Foam canvases", "kind": "labor", "est": 90, "share": 1}, {"id": "boxes", "name": "Build boxes", "kind": "labor", "est": 6, "share": 1}, {"id": "pack", "name": "Package canvas (box already built)", "kind": "labor", "est": 50, "share": 1}, {"id": "ship", "name": "Ship", "kind": "labor", "est": null, "share": 1}]}, {"id": "wrap_single", "name": "Wrapping Paper \u2013 Singles", "color": 3, "completeStep": "ship", "askDistributor": true, "steps": [{"id": "prep", "name": "Image file prep & queue", "kind": "labor", "est": 30, "share": 1}, {"id": "label", "name": "Print invoice / label", "kind": "labor", "est": 30, "share": 1}, {"id": "print", "name": "Print run", "kind": "machine", "est": null, "share": 1}, {"id": "trim", "name": "Cut & trim", "kind": "labor", "est": 42, "share": 1}, {"id": "rolltube", "name": "Roll & tube", "kind": "labor", "est": 24, "share": 1}, {"id": "sticker", "name": "Sticker", "kind": "labor", "est": null, "share": 1}, {"id": "ship", "name": "Pack & ship", "kind": "labor", "est": null, "share": 1}]}, {"id": "wrap_bulk", "name": "Wrapping Paper \u2013 Bulk", "color": 4, "completeStep": "ship", "askDistributor": true, "defaultDistributor": "Grove", "steps": [{"id": "prep", "name": "Image file prep & queue", "kind": "labor", "est": 30, "share": 1}, {"id": "label", "name": "Print invoice / label", "kind": "labor", "est": 30, "share": 1}, {"id": "print", "name": "Print run", "kind": "machine", "est": null, "share": 1}, {"id": "trim", "name": "Cut & trim", "kind": "labor", "est": 42, "share": 1}, {"id": "rolltube", "name": "Roll & tube", "kind": "labor", "est": 24, "share": 1}, {"id": "sticker", "name": "Sticker", "kind": "labor", "est": null, "share": 1}, {"id": "ship", "name": "Pack & ship", "kind": "labor", "est": null, "share": 1}]}, {"id": "ribbon", "name": "Ribbons", "color": 5, "completeStep": "package", "askDistributor": true, "defaultDistributor": "Grove", "steps": [{"id": "upc", "name": "UPC sticker", "kind": "labor", "est": null, "share": 1}, {"id": "package", "name": "Package", "kind": "labor", "est": null, "share": 1}]}, {"id": "photo", "name": "Photos (ScanCafe prints)", "color": 6, "completeStep": "ship", "askDistributor": false, "steps": [{"id": "pack", "name": "Pack", "kind": "labor", "est": null, "share": 1}, {"id": "ship", "name": "Ship", "kind": "labor", "est": null, "share": 1}]}, {"id": "general", "name": "General / overhead", "color": 7, "overhead": true, "completeStep": null, "askDistributor": false, "steps": [{"id": "maint", "name": "Machine maintenance", "kind": "labor", "perDay": 0.5}, {"id": "clean", "name": "Work space clean up", "kind": "labor", "perDay": 0.3}]}]};

function doGet(e) { return handle_(e.parameter || {}); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData && e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'Bad request body' }); }
  return handle_(body);
}

function handle_(req) {
  try {
    if (req.key !== PASSCODE) return json_({ ok: false, error: 'bad_passcode' });
    switch (req.action) {
      case 'load':       return json_(load_(req.since));
      case 'changes':    return json_(changes_(Number(req.after) || 0));
      case 'upsert':     return json_(withLock_(() => upsert_(req.entry)));
      case 'stop':       return json_(withLock_(() => stop_(req.id, Number(req.end), req.qty, req.orders, req.picks)));
      case 'delete':     return json_(withLock_(() => patch_(req.id, { deleted: true })));
      case 'pause':      return json_(withLock_(() => pause_(req.id, Number(req.at))));
      case 'resume':     return json_(withLock_(() => resume_(req.id, Number(req.at))));
      case 'saveConfig': return json_(withLock_(() => saveConfig_(req.config)));
      case 'emailReport': return json_(withLock_(() => emailReport_(req.report)));
      case 'getPlan':     return json_(getPlan_(String(req.date || '')));
      case 'ssStatus':    return json_(ssStatus_());
      case 'ssRefresh':   return json_(ssRefresh_());
      case 'pullHours':   return json_(pullHours_(String(req.date || '')));
      case 'ping':       return json_({ ok: true, serverTime: Date.now(), scriptVersion: SCRIPT_VERSION });
      default:           return json_({ ok: false, error: 'Unknown action' });
    }
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function withLock_(fn) { const lock = LockService.getScriptLock(); lock.waitLock(20000); try { return fn(); } finally { lock.releaseLock(); } }

function entriesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Entries');
  if (!sh) {
    sh = ss.insertSheet('Entries');
    sh.getRange(1, 1, 1, ENTRY_COLS.length).setValues([ENTRY_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('B:B').setNumberFormat('@');
  } else if (sh.getLastColumn() < ENTRY_COLS.length) {
    sh.getRange(1, 1, 1, ENTRY_COLS.length).setValues([ENTRY_COLS]).setFontWeight('bold');  // add new columns to an older sheet
  }
  return sh;
}
function configSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Config');
  if (!sh) {
    sh = ss.insertSheet('Config');
    sh.getRange('A1').setValue('Setup JSON (edit from the tracker\'s Setup tab, not here)').setFontWeight('bold');
    sh.getRange('A2').setValue(JSON.stringify(SEED_CONFIG));
    sh.getRange('B1').setValue('updatedAt');
    sh.getRange('B2').setValue(Date.now());
  }
  return sh;
}
function getConfig_() {
  const sh = configSheet_();
  return { config: JSON.parse(sh.getRange('A2').getValue() || 'null'), configUpdatedAt: Number(sh.getRange('B2').getValue()) || 0 };
}
function saveConfig_(config) {
  if (!config || !Array.isArray(config.products)) throw new Error('Setup is missing products');
  const sh = configSheet_();
  const now = Date.now();
  sh.getRange('A2').setValue(JSON.stringify(config));
  sh.getRange('B2').setValue(now);
  return { ok: true, configUpdatedAt: now };
}

function rowToEntry_(r) {
  const e = {};
  ENTRY_COLS.forEach((c, i) => { e[c] = r[i]; });
  e.id = String(e.id);
  e.date = typeof e.date === 'object' && e.date ? Utilities.formatDate(e.date, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(e.date);
  ['start','end','createdAt','updatedAt','pausedAt'].forEach(k => { e[k] = e[k] === '' || e[k] == null ? null : Number(e[k]); });
  e.pausedMs = Number(e.pausedMs) || 0;
  e.orders = e.orders === '' || e.orders == null ? null : Number(e.orders);
  e.qty = e.qty === '' ? null : Number(e.qty);
  e.deleted = e.deleted === true || e.deleted === 'TRUE';
  ['employee','distributor','printer','note','picks'].forEach(k => { if (e[k] === '') e[k] = null; });
  if (e.picks != null) e.picks = String(e.picks);
  delete e.startLocal; delete e.endLocal; delete e.minutes;
  return e;
}
function allRows_() {
  const sh = entriesSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, ENTRY_COLS.length).getValues();
}
function load_(since) {
  const rows = allRows_().map(rowToEntry_).filter(e => !e.deleted && (!since || e.date >= since));
  const c = getConfig_();
  return { ok: true, entries: rows, config: c.config, configUpdatedAt: c.configUpdatedAt, serverTime: Date.now(), scriptVersion: SCRIPT_VERSION };
}
function changes_(after) {
  const cutoff = after - 10000; // overlap so nothing slips between polls
  const rows = allRows_().map(rowToEntry_).filter(e => e.updatedAt && e.updatedAt > cutoff);
  const c = getConfig_();
  return { ok: true, entries: rows, config: c.configUpdatedAt > cutoff ? c.config : null, configUpdatedAt: c.configUpdatedAt, serverTime: Date.now() };
}

function localTime_(ms) { return ms ? Utilities.formatDate(new Date(Number(ms)), Session.getScriptTimeZone(), 'h:mm a') : ''; }
function rowFor_(e) {
  const mins = e.start && e.end ? Math.round((Number(e.end) - Number(e.start) - (Number(e.pausedMs) || 0)) / 600) / 100 : '';
  const v = Object.assign({}, e, { startLocal: localTime_(e.start), endLocal: localTime_(e.end), minutes: mins });
  return ENTRY_COLS.map(c => (v[c] === null || v[c] === undefined) ? '' : v[c]);
}
function findRow_(id) {
  const sh = entriesSheet_();
  if (sh.getLastRow() < 2) return 0;
  const hit = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}
function upsert_(entry) {
  if (!entry || !entry.productId || !entry.stepId || !entry.start || !entry.date) throw new Error('Entry is missing product, step, date or start time');
  const sh = entriesSheet_();
  const now = Date.now();
  const e = Object.assign({}, entry);
  e.id = e.id || Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  e.createdAt = e.createdAt || now;
  e.updatedAt = now;
  e.deleted = false;
  e.note = e.note ? String(e.note).slice(0, 200) : '';
  e.picks = picks_(e.picks);
  const row = findRow_(e.id);
  if (row) sh.getRange(row, 1, 1, ENTRY_COLS.length).setValues([rowFor_(e)]);
  else sh.appendRow(rowFor_(e));
  return { ok: true, entry: e };
}
function patch_(id, fields) {
  const row = findRow_(id);
  if (!row) throw new Error('That entry no longer exists');
  const sh = entriesSheet_();
  const e = rowToEntry_(sh.getRange(row, 1, 1, ENTRY_COLS.length).getValues()[0]);
  Object.assign(e, fields, { updatedAt: Date.now() });
  sh.getRange(row, 1, 1, ENTRY_COLS.length).setValues([rowFor_(e)]);
  return { ok: true, entry: e };
}

// ShipStation orders picked on an entry: {"orderNumber": units, ...}, kept as JSON text in the picks column.
function picks_(v) {
  if (v == null || v === '') return null;
  let o = v; if (typeof o === 'string') { try { o = JSON.parse(o); } catch (err) { return null; } }
  if (!o || typeof o !== 'object' || Array.isArray(o)) return null;
  const out = {}; Object.keys(o).slice(0, 400).forEach(k => { const n = Number(o[k]); if (String(k).length <= 40 && isFinite(n) && n >= 0) out[String(k)] = n; });
  return Object.keys(out).length ? JSON.stringify(out) : null;
}
function stop_(id, end, qty, orders, picks) {
  const row = findRow_(id); if (!row) throw new Error('That entry no longer exists');
  const e = rowToEntry_(entriesSheet_().getRange(row, 1, 1, ENTRY_COLS.length).getValues()[0]);
  const fields = { end: end, qty: qty === '' || qty == null ? '' : Number(qty) };
  if (orders !== undefined && orders !== '' && orders != null) fields.orders = Math.max(0, Math.round(Number(orders) || 0));
  if (picks !== undefined) fields.picks = picks_(picks);
  if (e.pausedAt) { fields.pausedMs = e.pausedMs + Math.max(0, end - e.pausedAt); fields.pausedAt = null; }  // stopped while paused
  return patch_(id, fields);
}
function pause_(id, at) {
  const row = findRow_(id); if (!row) throw new Error('That entry no longer exists');
  const e = rowToEntry_(entriesSheet_().getRange(row, 1, 1, ENTRY_COLS.length).getValues()[0]);
  if (e.end) throw new Error('That timer is already stopped');
  if (e.pausedAt) return { ok: true, entry: e };       // already paused
  return patch_(id, { pausedAt: at || Date.now() });
}
function resume_(id, at) {
  const row = findRow_(id); if (!row) throw new Error('That entry no longer exists');
  const e = rowToEntry_(entriesSheet_().getRange(row, 1, 1, ENTRY_COLS.length).getValues()[0]);
  if (!e.pausedAt) return { ok: true, entry: e };      // not paused
  return patch_(id, { pausedMs: e.pausedMs + Math.max(0, (at || Date.now()) - e.pausedAt), pausedAt: null });
}

// ---------- emailed forecast report ----------
const EMAIL_RE = /^[^\s@<>(),;:"]+@[^\s@<>(),;:"]+\.[^\s@<>(),;:"]+$/;
function esc_(v) { return String(v == null ? '' : v).replace(/[&<>"']/g, c => ({ '&':'&amp;', '<':'&lt;', '>':'&gt;', '"':'&quot;', "'":'&#39;' }[c])); }
function num_(v, dp) { const n = Number(v); if (!isFinite(n)) return '—'; return n.toLocaleString('en-US', { minimumFractionDigits: dp || 0, maximumFractionDigits: dp || 0 }); }
function hrs_(v) { return num_(Number(v) || 0, 1); }
function str_(v, max) { return String(v == null ? '' : v).slice(0, max || 120); }

function emailReport_(r) {
  if (!r || typeof r !== 'object') throw new Error('The report was empty.');
  // recipients come only from the saved setup, never from the request
  const cfg = getConfig_().config || {};
  const to = (cfg.reportEmails || []).map(e => String(e).trim().toLowerCase()).filter(e => EMAIL_RE.test(e));
  const list = [...new Set(to)].slice(0, MAX_RECIPIENTS);
  if (!list.length) throw new Error('No one is on the mailing list yet. Add addresses on the Setup tab.');

  const props = PropertiesService.getScriptProperties();
  const dayKey = 'reports-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const sentToday = Number(props.getProperty(dayKey)) || 0;
  if (sentToday >= MAX_REPORTS_PER_DAY) throw new Error('The daily limit of ' + MAX_REPORTS_PER_DAY + ' reports has been reached. Try again tomorrow.');
  if (MailApp.getRemainingDailyQuota() < list.length) throw new Error('Gmail\'s daily sending limit is used up. Try again tomorrow.');

  const period = ['day','week','month'].indexOf(r.period) >= 0 ? r.period : 'day';
  const label = str_(r.label, 60);
  const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const dateLabel_ = v => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(v || '')); return m ? MON[Number(m[2]) - 1] + ' ' + Number(m[3]) : ''; };
  const products = (Array.isArray(r.products) ? r.products : []).slice(0, 30).map(p => {
    const oldest = dateLabel_(p.oldest), days = oldest && isFinite(Number(p.daysWaiting)) ? Math.max(0, Math.round(Number(p.daysWaiting))) : null;
    return { name: str_(p.name, 60), units: Number(p.units) || 0, oldest: oldest, days: days };
  }).filter(p => p.units > 0 || p.oldest);
  const waiting = products.filter(p => p.days != null).sort((a, b) => b.days - a.days);
  const behind = waiting[0] || null;   // the product whose oldest order has waited longest
  const steps = (Array.isArray(r.steps) ? r.steps : []).slice(0, 120).map(x => ({ product: str_(x.product, 60), step: str_(x.step, 80), units: x.units == null ? null : Number(x.units), hours: Number(x.hours) || 0, printer: !!x.printer }));
  const labor = Number(r.laborHours) || 0, people = Number(r.peopleNeeded) || 0, printer = Number(r.printerHours) || 0, cap = Number(r.printerCapacity) || 0;
  const hpp = Number(r.hoursPerPerson) || 0, missing = Number(r.missingSteps) || 0;
  const pools = (Array.isArray(r.printerPools) ? r.printerPools : []).slice(0, 10).map(x => ({ name: str_(x.name, 80), products: str_(x.products, 160), hours: Number(x.hours) || 0, cap: Number(x.cap) || 0 })).filter(x => x.name && x.hours > 0);
  const res = parseResults_(r.results);
  const sentBy = str_(r.sentBy, 60), note = str_(r.note, 500), pageUrl = /^https:\/\/[a-z0-9.-]+\.github\.io\//i.test(String(r.pageUrl || '')) ? String(r.pageUrl).slice(0, 200) : '';

  const pct_ = v => v == null ? '—' : Math.round(v * 100) + '%';
  const subject = (res && res.productivity != null
      ? 'Print room, ' + label + ': yesterday ' + pct_(res.productivity) + ' of target (goal ' + res.goal + '%) · today ' + hrs_(labor) + ' labor hours'
      : 'Print room forecast, ' + label + ': ' + hrs_(labor) + ' labor hours')
    + (behind ? ' · oldest order ' + behind.days + (behind.days === 1 ? ' day' : ' days') : '');
  const daysTxt = d => d == null ? '' : d === 0 ? 'today' : d + (d === 1 ? ' day' : ' days');
  const ink = '#132029', muted = '#5a6873', line = '#d6dee5', accent = '#0b6f93', bad = '#b0281f';
  const tile = (v, l, s) => '<td style="padding:10px 14px;border-left:3px solid ' + accent + ';vertical-align:top"><div style="font:600 11px Arial,sans-serif;letter-spacing:.06em;text-transform:uppercase;color:' + muted + '">' + l + '</div><div style="font:700 26px Arial,sans-serif;color:' + ink + '">' + v + '</div><div style="font:12px Arial,sans-serif;color:' + muted + '">' + s + '</div></td>';
  const th = t => '<th style="text-align:left;padding:6px 8px;border-bottom:1px solid ' + line + ';font:600 11px Arial,sans-serif;letter-spacing:.05em;text-transform:uppercase;color:' + muted + '">' + t + '</th>';
  const thn = t => th(t).replace('text-align:left', 'text-align:right');
  const td = t => '<td style="padding:6px 8px;border-bottom:1px solid ' + line + ';font:14px Arial,sans-serif;color:' + ink + '">' + t + '</td>';
  const tdn = t => td(t).replace('font:14px', 'text-align:right;font:13px Consolas,Menlo,monospace;font-size:13px');

  let html = '<div style="max-width:640px;font-family:Arial,sans-serif;color:' + ink + '">';
  const good = '#23794a';
  const h3 = t => '<h3 style="font:600 13px Arial,sans-serif;letter-spacing:.06em;text-transform:uppercase;color:' + muted + ';margin:18px 0 6px">' + t + '</h3>';
  const h2 = t => '<h2 style="font:700 16px Arial,sans-serif;color:' + ink + ';margin:22px 0 4px;padding-top:12px;border-top:2px solid ' + ink + '">' + t + '</h2>';
  const tbl = '<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%"><tr>';
  const pctCell = v => v == null ? '—' : '<span style="font-weight:700;color:' + (v * 100 >= res.goal ? good : bad) + '">' + pct_(v) + '</span>';
  html += '<div style="background:#132a38;color:#e9f1f6;padding:14px 18px;font:700 18px Arial,sans-serif;letter-spacing:.03em;text-transform:uppercase">' + (res ? 'Print room daily report' : 'Print room forecast') + '</div>';
  html += '<p style="font:15px Arial,sans-serif;margin:16px 0 4px"><b>' + esc_(label) + '</b>' + (sentBy ? ' · sent by ' + esc_(sentBy) : '') + '</p>';
  if (note) html += '<p style="font:14px Arial,sans-serif;margin:8px 0;padding:10px 12px;background:#eef2f5;border-radius:4px">' + esc_(note).replace(/\n/g, '<br>') + '</p>';
  // today's forecast goes first, yesterday's results after it
  const top = html; html = '';
  if (res) {
    html += h2('Yesterday · ' + esc_(res.label));
    const ok = res.productivity != null && res.productivity * 100 >= res.goal;
    html += '<table role="presentation" cellspacing="0" cellpadding="0" style="margin:10px 0;border-collapse:collapse"><tr>' +
      tile(res.productivity == null ? '—' : '<span style="color:' + (ok ? good : bad) + '">' + pct_(res.productivity) + '</span>', 'Output vs target', 'goal ' + res.goal + '%' + (res.productivity == null ? ' · no hours worked entered' : ok ? ' · met' : ' · below goal')) +
      tile(res.worked ? hrs_(res.worked) : '—', 'Hours worked', 'from the timeclock') + '</tr></table>';
    if (res.productivity != null) html += '<p style="font:14px Arial,sans-serif;margin:4px 0">The work finished would take <b>' + hrs_(res.earned) + ' hours</b> at target pace, done in <b>' + hrs_(res.worked) + ' hours worked</b>.</p>';
    if (res.techs.length) {
      html += h3('Hours worked by tech') + tbl + th('Tech') + thn('Worked') + '</tr>';
      res.techs.forEach(t => { html += '<tr>' + td(esc_(t.name)) + tdn(t.worked ? hrs_(t.worked) : '—') + '</tr>'; });
      html += '</table>';
    }
    if (res.products.length) {
      const anyPlan = res.products.some(p => p.planned != null), anyOrders = res.products.some(p => p.orders != null);
      const anyStarted = res.products.some(p => p.started != null), anySS = res.products.some(p => p.ssUnits != null);
      html += h3('Started and shipped') + tbl + th('Product') + (anyPlan ? thn('Planned') : '') + (anyStarted ? thn('Started') : '') + thn('Shipped units') + (anyOrders ? thn('Orders') : '') + (anySS ? thn('ShipStation') : '') + '</tr>';
      res.products.forEach(p => { const short = p.ssUnits != null && p.ssUnits > p.finished;
        html += '<tr>' + td(esc_(p.name)) + (anyPlan ? tdn(p.planned == null ? '—' : num_(p.planned)) : '') + (anyStarted ? tdn(p.started == null ? '—' : num_(p.started)) : '') + tdn('<b>' + num_(p.finished) + '</b>') + (anyOrders ? tdn(p.orders == null ? '—' : num_(p.orders)) : '') +
          (anySS ? tdn(p.ssUnits == null ? '—' : (short ? '<b style="color:' + bad + '">' : '') + num_(p.ssUnits) + (p.ssOrders != null ? ' / ' + num_(p.ssOrders) : '') + (short ? '</b>' : '')) : '') + '</tr>'; });
      html += '</table>';
      if (anySS) html += '<p style="font:12px Arial,sans-serif;color:' + muted + ';margin:6px 0">ShipStation is units / orders with a label printed that day. Red means ShipStation shipped more than Pack &amp; ship logged.</p>';
      res.notStarted.forEach(x => { html += '<p style="font:14px Arial,sans-serif;margin:6px 0;padding:8px 10px;background:#fbefd9;color:#a86300;border-radius:4px"><b>Planned but not logged:</b> ' + num_(x.planned) + ' ' + esc_(x.name) + ' were planned, but ' + (x.started ? 'only ' + num_(x.started) : 'none') + ' were logged at ' + esc_(x.step) + '. They won\'t show in carry-over until they\'re logged.</p>'; });
    }
    if (res.carry.length) {
      const anyWait = res.carry.some(c => c.waiting);
      html += h3('Carried over') + tbl + th('Product') + thn('Open units') + (anyWait ? th('Waiting at') + thn('Hours to finish') : '') + th('Why') + '</tr>';
      res.carry.forEach(c => { html += '<tr>' + td(esc_(c.name)) + tdn('<b>' + num_(c.open) + '</b>') + (anyWait ? td(esc_(c.waiting || '—')) + tdn(c.hours ? hrs_(c.hours) : '—') : '') + td(c.note ? esc_(c.note) : '<span style="color:' + muted + '">—</span>') + '</tr>'; });
      html += '</table>';
    }
    if (res.stuck.length) {
      html += h3('Started, not shipped (2+ days)') + tbl + th('Order') + th('Product') + thn('Units') + th('Started') + thn('Days') + '</tr>';
      res.stuck.forEach(t => { html += '<tr>' + td(esc_(t.order)) + td(esc_(t.product)) + tdn(num_(t.units)) + td(esc_(t.started)) + tdn('<b style="color:' + (t.days >= 3 ? bad : '#a86300') + '">' + num_(t.days) + '</b>') + '</tr>'; });
      html += '</table>';
    }
    if (res.steps.length) {
      html += h3('Done by step') + tbl + th('Product') + th('Step') + thn('Done') + thn('Hours') + '</tr>';
      res.steps.forEach(x => { html += '<tr>' + td(esc_(x.product)) + td(esc_(x.step)) + tdn(x.units == null ? '—' : num_(x.units)) + tdn(hrs_(x.earned)) + '</tr>'; });
      html += '</table><p style="font:12px Arial,sans-serif;color:' + muted + ';margin:6px 0">Hours are what the work done takes at the Setup target rate, the same way Hours by step is worked out. Maintenance and clean-up count at the time logged.</p>';
    }
    if (res.unrated.length) html += '<p style="font:13px Arial,sans-serif;color:' + muted + ';margin:8px 0">No target yet, so not counted: ' + res.unrated.map(u => esc_(u.product) + ' · ' + esc_(u.step) + (u.units ? ' (' + num_(u.units) + ')' : '')).join(', ') + '.</p>';
  }
  const yHtml = html; html = res ? h2("Today's forecast · " + esc_(label)) : '';
  html += '<table role="presentation" cellspacing="0" cellpadding="0" style="margin:14px 0;border-collapse:collapse"><tr>' +
    tile(hrs_(labor), 'Labor hours', 'incl. overhead') +
    tile(num_(people, 1), 'People needed', hpp ? 'at ' + num_(hpp, 2).replace(/\.?0+$/, '') + ' productive hrs each' : '') +
    tile(printer ? hrs_(printer) : '—', 'Printer hours', cap ? 'of ' + hrs_(cap) + ' available' : '') + '</tr></table>';
  if (pools.length) {
    html += '<table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%;margin:4px 0 8px"><tr>' + th('Printer') + th('Prints') + thn('Hours') + thn('Available') + '</tr>';
    pools.forEach(x => { const over = !x.cap || x.hours > x.cap; html += '<tr>' + td(esc_(x.name)) + td(esc_(x.products)) + tdn(over ? '<b style="color:' + bad + '">' + hrs_(x.hours) + '</b>' : hrs_(x.hours)) + tdn(hrs_(x.cap)) + '</tr>'; });
    html += '</table>';
    pools.filter(x => !x.cap || x.hours > x.cap).forEach(x => { html += '<p style="font:14px Arial,sans-serif;color:' + bad + ';margin:4px 0">' + esc_(x.name) + ' is over capacity: ' + hrs_(x.hours) + ' hours of printing against ' + hrs_(x.cap) + ' available. That printer, not staffing, sets the pace for ' + esc_(x.products) + '.</p>'; });
  } else if (cap && printer > cap) html += '<p style="font:14px Arial,sans-serif;color:' + bad + '">Printers are over capacity for this volume. The print queue, not staffing, sets the pace.</p>';
  if (missing) html += '<p style="font:13px Arial,sans-serif;color:' + muted + '">' + missing + ' step' + (missing > 1 ? 's have' : ' has') + ' no target yet and ' + (missing > 1 ? 'are' : 'is') + ' left out of these hours.</p>';
  const ssq = r.shipStation && typeof r.shipStation === 'object' ? { orders: Number(r.shipStation.orders) || 0, units: Number(r.shipStation.units) || 0, at: str_(r.shipStation.at, 40) } : null;
  if (ssq && ssq.orders) html += '<p style="font:14px Arial,sans-serif;margin:6px 0">ShipStation' + (ssq.at ? ' at ' + esc_(ssq.at) : '') + ': <b>' + num_(ssq.orders) + ' orders</b> (' + num_(ssq.units) + ' units) awaiting shipment.</p>';
  if (behind) html += '<p style="font:14px Arial,sans-serif;margin:6px 0">Furthest behind: <b>' + esc_(behind.name) + '</b>, oldest order ' + esc_(behind.oldest) + ' (' + daysTxt(behind.days) + ' waiting).</p>';
  if (products.length) {
    const anyOld = products.some(p => p.oldest);
    html += '<h3 style="font:600 13px Arial,sans-serif;letter-spacing:.06em;text-transform:uppercase;color:' + muted + ';margin:18px 0 6px">Planned units' + (anyOld ? ' and backlog' : '') + '</h3><table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%"><tr>' + th('Product') + thn('Units') + (anyOld ? th('Oldest order') + thn('Waiting') : '') + '</tr>';
    products.forEach(p => { html += '<tr>' + td(esc_(p.name)) + tdn(p.units ? num_(p.units) : '—') + (anyOld ? td(p.oldest ? esc_(p.oldest) : '—') + tdn(p.days == null ? '—' : '<span style="font-weight:700;color:' + (p.days >= 3 ? bad : p.days >= 2 ? '#a86300' : '#23794a') + '">' + daysTxt(p.days) + '</span>') : '') + '</tr>'; });
    html += '</table>';
  }
  if (steps.length) {
    html += '<h3 style="font:600 13px Arial,sans-serif;letter-spacing:.06em;text-transform:uppercase;color:' + muted + ';margin:18px 0 6px">Hours by step</h3><table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:100%"><tr>' + th('Product') + th('Step') + thn('Units') + thn('Hours') + '</tr>';
    steps.forEach(x => { html += '<tr>' + td(esc_(x.product)) + td(esc_(x.step) + (x.printer ? ' <span style="color:' + accent + ';font-size:12px">(printer)</span>' : '')) + tdn(x.units == null ? '—' : num_(x.units)) + tdn(hrs_(x.hours)) + '</tr>'; });
    html += '</table>';
  }
  html = top + html + yHtml;
  html += '<p style="font:12px Arial,sans-serif;color:' + muted + ';margin-top:18px">Printer hours run alongside hands-on work and are not part of labor hours.' + (pageUrl ? ' <a href="' + esc_(pageUrl) + '" style="color:' + accent + '">Open the tracker</a>' : '') + '</p></div>';

  let text = 'Print room forecast, ' + label + (sentBy ? ' (sent by ' + sentBy + ')' : '') + '\n\n';
  if (note) text += note + '\n\n';
  const tTop = text; text = '';
  if (res) {
    text += 'YESTERDAY · ' + res.label + '\nOutput vs target: ' + pct_(res.productivity) + ' (goal ' + res.goal + '%)\nHours worked: ' + (res.worked ? hrs_(res.worked) : '—') + '\n';
    if (res.techs.length) text += res.techs.map(t => '  ' + t.name + ': worked ' + (t.worked ? hrs_(t.worked) : '—')).join('\n') + '\n';
    if (res.products.length) text += 'Shipped\n' + res.products.map(p => '  ' + p.name + ': ' + num_(p.finished) + ' units' + (p.orders != null ? ' in ' + num_(p.orders) + (p.orders === 1 ? ' order' : ' orders') : '') + (p.started != null ? ', ' + num_(p.started) + ' started' : '') + (p.planned != null ? ' (' + num_(p.planned) + ' planned)' : '') + (p.ssUnits != null ? ' · ShipStation ' + num_(p.ssUnits) + ' units' + (p.ssOrders != null ? ' / ' + num_(p.ssOrders) + ' orders' : '') : '')).join('\n') + '\n';
    if (res.notStarted.length) text += res.notStarted.map(x => 'PLANNED BUT NOT LOGGED: ' + num_(x.planned) + ' ' + x.name + ' planned, ' + num_(x.started) + ' logged at ' + x.step).join('\n') + '\n';
    if (res.stuck.length) text += 'Started, not shipped (2+ days)\n' + res.stuck.map(t => '  #' + t.order + ' ' + t.product + ', ' + num_(t.units) + ' units, started ' + t.started + ' (' + num_(t.days) + ' days)').join('\n') + '\n';
    if (res.carry.length) text += 'Carried over\n' + res.carry.map(c => '  ' + c.name + ': ' + num_(c.open) + ' open' + (c.waiting ? ', waiting at ' + c.waiting : '') + (c.note ? ' · ' + c.note : '')).join('\n') + '\n';
  }
  const yText = text; text = res ? 'TODAY · ' + label + '\n' : '';
  text += 'Labor hours: ' + hrs_(labor) + ' (incl. overhead)\nPeople needed: ' + num_(people, 1) + '\nPrinter hours: ' + (printer ? hrs_(printer) : '—') + (cap ? ' of ' + hrs_(cap) + ' available' : '') + '\n';
  if (pools.length) text += pools.map(x => '  ' + x.name + ' (' + x.products + '): ' + hrs_(x.hours) + ' of ' + hrs_(x.cap) + ' h' + (!x.cap || x.hours > x.cap ? ' · OVER CAPACITY' : '')).join('\n') + '\n';
  text += '\n';
  if (ssq && ssq.orders) text += 'ShipStation' + (ssq.at ? ' at ' + ssq.at : '') + ': ' + num_(ssq.orders) + ' orders (' + num_(ssq.units) + ' units) awaiting shipment\n';
  if (behind) text += 'Furthest behind: ' + behind.name + ', oldest order ' + behind.oldest + ' (' + daysTxt(behind.days) + ' waiting)\n\n';
  if (products.length) text += 'Planned units\n' + products.map(p => '  ' + p.name + ': ' + (p.units ? num_(p.units) : '—') + (p.oldest ? '  · oldest order ' + p.oldest + ' (' + daysTxt(p.days) + ')' : '')).join('\n') + '\n\n';
  if (steps.length) text += 'Hours by step\n' + steps.map(x => '  ' + x.product + ' · ' + x.step + ': ' + hrs_(x.hours) + ' h').join('\n') + '\n';

  text = tTop + text + (yText ? '\n' + yText : '');
  MailApp.sendEmail({ to: list.join(','), subject: subject, htmlBody: html, body: text, name: 'Print Room Tracker' });
  props.setProperty(dayKey, String(sentToday + 1));

  // keep a record of what went out
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let log = ss.getSheetByName('Reports');
  if (!log) { log = ss.insertSheet('Reports'); log.setFrozenRows(1); }
  if (log.getLastColumn() < REPORT_COLS.length) log.getRange(1, 1, 1, REPORT_COLS.length).setValues([REPORT_COLS]).setFontWeight('bold');
  const reportDate = /^\d{4}-\d{2}-\d{2}$/.test(String(r.date || '')) ? String(r.date) : '';
  const plan = {};
  if (r.plan && typeof r.plan === 'object') Object.keys(r.plan).slice(0, 40).forEach(k => { const n = Number(r.plan[k]); if (k.length <= 40 && isFinite(n) && n > 0) plan[k] = n; });
  // oldest order date per planned product, so work carried to the next day keeps its date
  const oldest = {};
  if (r.planOldest && typeof r.planOldest === 'object') Object.keys(r.planOldest).slice(0, 40).forEach(k => { const d = String(r.planOldest[k] || ''); if (plan[k] && /^\d{4}-\d{2}-\d{2}$/.test(d)) oldest[k] = d; });
  if (Object.keys(oldest).length) plan._oldest = oldest;
  log.appendRow([new Date(), label, period, Math.round(labor * 10) / 10, Math.round(people * 10) / 10, Math.round(printer * 10) / 10, sentBy, list.join(', '),
    reportDate, JSON.stringify(plan), res ? JSON.stringify({ date: res.label, productivity: res.productivity, earned: res.earned, worked: res.worked, logged: res.logged, techs: res.techs, shipped: res.products, carry: res.carry }) : '']);
  return { ok: true, sentTo: list.length };
}

const REPORT_COLS = ['sentAt','report','period','laborHours','peopleNeeded','printerHours','sentBy','recipients','reportDate','plan','yesterday'];

function parseResults_(x) {
  if (!x || typeof x !== 'object') return null;
  const n = v => { const k = Number(v); return isFinite(k) && k >= 0 ? k : 0; };
  const goal = Math.min(200, Math.max(1, Number(x.goal) || 95));
  const techs = (Array.isArray(x.techs) ? x.techs : []).slice(0, 30).map(t => ({ name: str_(t.name, 60), worked: n(t.worked), earned: n(t.earned), logged: n(t.logged) })).filter(t => t.name && (t.worked || t.earned || t.logged));
  const opt = v => v == null || v === '' ? null : n(v);
  const products = (Array.isArray(x.products) ? x.products : []).slice(0, 30).map(p => ({ name: str_(p.name, 60), finished: n(p.finished), planned: opt(p.planned), orders: opt(p.orders), started: opt(p.started), ssUnits: opt(p.ssUnits), ssOrders: opt(p.ssOrders) })).filter(p => p.name && (p.finished || p.planned || p.started || p.ssUnits));
  const steps = (Array.isArray(x.steps) ? x.steps : []).slice(0, 12).map(s => ({ product: str_(s.product, 60), step: str_(s.step, 80), units: s.units == null ? null : n(s.units), expected: opt(s.expected), earned: n(s.earned), hours: opt(s.hours) })).filter(s => s.earned > 0);
  const notStarted = (Array.isArray(x.notStarted) ? x.notStarted : []).slice(0, 20).map(t => ({ name: str_(t.name, 60), planned: n(t.planned), started: n(t.started), step: str_(t.step, 60) || 'the first step' })).filter(t => t.name && t.planned > 0);
  const carry = (Array.isArray(x.carry) ? x.carry : []).slice(0, 30).map(c => ({ name: str_(c.name, 60), open: n(c.open), note: str_(c.note, 200), waiting: str_(c.waiting, 160), hours: n(c.hours) })).filter(c => c.name && c.open > 0);
  const stuck = (Array.isArray(x.stuck) ? x.stuck : []).slice(0, 40).map(t => ({ product: str_(t.product, 60), order: str_(t.order, 40), started: str_(t.started, 20), days: n(t.days), units: n(t.units) })).filter(t => t.order);
  const unrated = (Array.isArray(x.unrated) ? x.unrated : []).slice(0, 12).map(s => ({ product: str_(s.product, 60), step: str_(s.step, 80), units: n(s.units) }));
  const worked = n(x.worked), earned = n(x.earned), logged = n(x.logged);
  return { label: str_(x.label, 60), goal: goal, worked: worked, earned: earned, logged: logged, productivity: worked > 0 ? earned / worked : null, techs: techs, products: products, steps: steps, unrated: unrated, carry: carry, notStarted: notStarted, stuck: stuck };
}

// The planned units from the last day report sent for a given date, so the next day's report can compare plan to actual.
function getPlan_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: true, plan: null };
  const log = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Reports');
  if (!log || log.getLastRow() < 2 || log.getLastColumn() < REPORT_COLS.length) return { ok: true, plan: null };
  const rows = log.getRange(2, 1, log.getLastRow() - 1, REPORT_COLS.length).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const d = rows[i][8] instanceof Date ? Utilities.formatDate(rows[i][8], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(rows[i][8]);
    if (rows[i][2] === 'day' && d === date) {
      try {
        const plan = JSON.parse(rows[i][9] || '{}'), oldest = plan._oldest || null; delete plan._oldest;
        return { ok: true, plan: plan, oldest: oldest, sentAt: rows[i][0] instanceof Date ? rows[i][0].getTime() : null };
      } catch (e) { return { ok: true, plan: null }; }
    }
  }
  return { ok: true, plan: null };
}

// ---------- ShipStation import ----------
// Reads orders awaiting shipment and the last few days of shipments from ShipStation (API v1, read only),
// sorts each line item into a tracker product, and keeps the result on the ShipStation tab.
// The key and secret live only in Script Properties: SHIPSTATION_KEY, SHIPSTATION_SECRET.
const SS_BASE = 'https://ssapi.shipstation.com';
const SS_SHIP_DAYS = 5;            // days of shipments kept for the shipped check
const SS_MIN_REFRESH_MS = 60000;   // a refresh from the page at most once a minute
const SS_STALE_DAYS = 45;          // awaiting orders older than this are left out (old orders never closed in ShipStation)

function ssGet_(path) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('SHIPSTATION_KEY'), secret = props.getProperty('SHIPSTATION_SECRET');
  if (!key || !secret) throw new Error('ShipStation isn\'t set up: add SHIPSTATION_KEY and SHIPSTATION_SECRET in the script\'s Project Settings → Script Properties.');
  const opts = { headers: { Authorization: 'Basic ' + Utilities.base64Encode(key.trim() + ':' + secret.trim()) }, muteHttpExceptions: true };
  for (let tries = 0; tries < 4; tries++) {
    const res = UrlFetchApp.fetch(SS_BASE + path, opts), code = res.getResponseCode();
    if (code === 429) {   // 40 requests a minute per key; wait for the window to reset
      const h = res.getHeaders(), wait = Number(h['X-Rate-Limit-Reset'] || h['x-rate-limit-reset']) || 10;
      Utilities.sleep(Math.min(60, wait + 1) * 1000); continue;
    }
    if (code === 401 || code === 403) throw new Error('ShipStation turned down the API key. Check SHIPSTATION_KEY and SHIPSTATION_SECRET in Script Properties, and that the key hasn\'t expired.');
    if (code >= 500 && tries < 3) { Utilities.sleep(2000); continue; }
    if (code >= 300) throw new Error('ShipStation answered ' + code + ' for ' + path.split('?')[0] + '.');
    return JSON.parse(res.getContentText() || 'null');
  }
  throw new Error('ShipStation is busy (rate limit). Try again in a minute.');
}

// Which product a ShipStation line item is. Returns { id, mult } or { skip: true } or null (not recognised).
function ssClassify_(sku, name, overrides) {
  const S = String(sku || '').trim(), N = String(name || '').trim();
  const o = overrides[S.toUpperCase()] || overrides['name:' + N.toLowerCase()];
  if (o === 'ignore') return { skip: true };
  const rolls = /\((\d+)\s*rolls?\)|\b(\d+)\s*-?\s*(?:rolls|pk|pack)\b/i.exec(N), mult = rolls ? Number(rolls[1] || rolls[2]) || 1 : 1;
  if (o) return { id: o, mult: mult };
  const u = S.toUpperCase(), n = N.replace(/artsy\s*canvas/ig, ' ').toLowerCase();
  if (/chlorine|muriatic|\bpool\b|\bspa\b|hot tub/.test(n)) return { skip: true };
  if (/^B\d/.test(u)) return { id: 'bows', mult: 1 };
  if (/^R\d/.test(u)) return { id: 'ribbon', mult: 1 };
  if (/^(K-)?W\d/.test(u) || /^BUN-/.test(u)) return { id: 'wrap_single', mult: mult };
  if (/\bbows?\b/.test(n)) return { id: 'bows', mult: 1 };
  if (/ribbon/.test(n)) return { id: 'ribbon', mult: 1 };
  if (/wrapping paper|gift wrap/.test(n)) return { id: 'wrap_single', mult: mult };
  if (/poster|matte/.test(n)) return { id: 'poster', mult: 1 };
  if (/canvas/.test(n)) return { id: 'canvas', mult: 1 };
  if (/decal|wallpaper|vinyl|sticker/.test(n)) return { id: 'vinyl', mult: 1 };
  return null;
}

function ssDistributor_(storeName, cfg) {
  const m = (cfg.ssStores || {})[storeName];
  if (m && typeof m === 'object') return { ignore: !!m.ignore, distributor: str_(m.distributor || storeName, 60) };
  if (/two guys/i.test(storeName)) return { ignore: true, distributor: storeName };
  const hit = (cfg.distributors || []).find(d => d && storeName.toLowerCase().indexOf(String(d).toLowerCase()) >= 0);
  return { ignore: false, distributor: hit || storeName };
}

function ymdTz_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }

function importShipStation_() {
  const cfg = getConfig_().config || {};
  const known = {}; (cfg.products || []).forEach(p => { if (!p.overhead) known[p.id] = p.name; });
  const overrides = {}; Object.keys(cfg.ssSkus || {}).forEach(k => { overrides[k.indexOf('name:') === 0 ? 'name:' + k.slice(5).toLowerCase() : k.toUpperCase()] = cfg.ssSkus[k]; });
  const stores = {};
  (ssGet_('/stores?showInactive=false') || []).forEach(s => { const d = ssDistributor_(String(s.storeName || ''), cfg); stores[s.storeId] = { id: s.storeId, name: String(s.storeName || ''), distributor: d.distributor, ignore: d.ignore, awaiting: 0 }; });
  const unmatched = {};
  const miss = (it, store, why) => { const k = (it.sku || '') + '|' + (it.name || ''); const u = unmatched[k] || (unmatched[k] = { sku: str_(it.sku, 40), name: str_(it.name, 120), store: store, qty: 0, why: why }); u.qty += Number(it.quantity) || 0; };

  // orders awaiting shipment, one store at a time so ignored stores are never read
  const awaiting = {}, lines = [], staleBefore = ymdTz_(new Date(Date.now() - SS_STALE_DAYS * 86400000));
  let totalOrders = 0, stale = 0;
  const apiTotal = Number((ssGet_('/orders?orderStatus=awaiting_shipment&pageSize=1') || {}).total) || 0;
  Object.keys(stores).forEach(id => {
    const st = stores[id]; if (st.ignore) return;
    let page = 1, pages = 1;
    do {
      const r = ssGet_('/orders?orderStatus=awaiting_shipment&storeId=' + id + '&pageSize=500&page=' + page) || {};
      pages = Number(r.pages) || 1;
      if (page === 1) st.apiAwaiting = Number(r.total) || 0;
      (r.orders || []).forEach(o => {
        const date = String(o.orderDate || '').slice(0, 10), seen = {};
        if (date && date < staleBefore) { stale++; st.stale = (st.stale || 0) + 1; return; }   // left open in ShipStation for months; not real work
        st.awaiting++;
        let counted = false;
        (o.items || []).forEach(it => {
          if (it.adjustment || !(Number(it.quantity) > 0)) return;
          const c = ssClassify_(it.sku, it.name, overrides);
          if (c && c.skip) return;
          if (!c) return miss(it, st.name, 'not recognised');
          if (!known[c.id]) return miss(it, st.name, 'no product "' + c.id + '" in Setup');
          const units = Number(it.quantity) * c.mult, a = awaiting[c.id] || (awaiting[c.id] = { orders: 0, units: 0, oldest: '', byDist: {} });
          a.units += units; a.byDist[st.distributor] = (a.byDist[st.distributor] || 0) + units;
          if (!seen[c.id]) { seen[c.id] = 1; a.orders++; }
          if (date && (!a.oldest || date < a.oldest)) a.oldest = date;
          counted = true;
          lines.push([String(o.orderNumber || ''), date, st.name, st.distributor, String(it.sku || ''), String(it.name || ''), Number(it.quantity), c.id, units]);
        });
        if (counted) totalOrders++;
      });
      page++;
    } while (page <= pages && page <= 20);
  });

  // recent shipments, one store at a time (shipments don't say which store they came from)
  const end = new Date(), start = new Date(end.getTime() - SS_SHIP_DAYS * 86400000), shipped = {};
  Object.keys(stores).forEach(id => {
    const st = stores[id]; if (st.ignore) return;
    let p = 1, ps = 1;
    do {
      const r = ssGet_('/shipments?storeId=' + id + '&shipDateStart=' + ymdTz_(start) + '&shipDateEnd=' + ymdTz_(end) + '&includeShipmentItems=true&pageSize=500&page=' + p) || {};
      ps = Number(r.pages) || 1;
      (r.shipments || []).forEach(sh => {
        if (sh.voided) return;
        const day = String(sh.shipDate || '').slice(0, 10), seen = {}, num = String(sh.orderNumber || '');
        if (!day) return;
        (sh.shipmentItems || []).forEach(it => {
          if (!(Number(it.quantity) > 0)) return;
          const c = ssClassify_(it.sku, it.name, overrides);
          if (!c || c.skip || !known[c.id]) return;
          const d = shipped[day] || (shipped[day] = {}), a = d[c.id] || (d[c.id] = { orders: 0, units: 0, ids: [], byOrder: {} });
          const u = Number(it.quantity) * c.mult;
          a.units += u;
          if (num) a.byOrder[num] = (a.byOrder[num] || 0) + u;
          if (!seen[c.id]) { seen[c.id] = 1; a.orders++; if (num && a.ids.length < 400) a.ids.push(num); }
        });
      });
      p++;
    } while (p <= ps && p <= 10);
  });

  const summary = { ok: true, fetchedAt: Date.now(), orders: totalOrders, apiTotal: apiTotal, stale: stale, staleDays: SS_STALE_DAYS, awaiting: awaiting, shipped: shipped,
    stores: Object.keys(stores).map(k => stores[k]).sort((a, b) => a.name.localeCompare(b.name)),
    unmatched: Object.keys(unmatched).map(k => unmatched[k]).sort((a, b) => b.qty - a.qty).slice(0, 40) };
  try { summary.autoPacked = withLock_(() => ssAutoPack_(shipped, cfg)); } catch (err) { summary.autoPackError = String(err && err.message || err); }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('ShipStation');
  if (!sh) sh = ss.insertSheet('ShipStation');
  sh.clearContents();
  sh.getRange('A1').setValue('Last ShipStation import (written by the script; don\'t edit)').setFontWeight('bold');
  sh.getRange('A2').setValue(JSON.stringify(summary));
  const head = ['orderNumber', 'orderDate', 'store', 'distributor', 'sku', 'name', 'quantity', 'product', 'units'];
  sh.getRange(4, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (lines.length) { sh.getRange(5, 1, lines.length, 2).setNumberFormat('@'); sh.getRange(5, 5, lines.length, 1).setNumberFormat('@'); sh.getRange(5, 1, lines.length, head.length).setValues(lines); }
  return summary;
}


// Orders ShipStation labelled on a past day that nobody logged at the finishing step (Pack & ship, Package) get one entry
// per product and day, made by "ShipStation (auto)" with no time: the units and orders count as shipped, but no one's
// time or hours change. Only days before today, from the carry-over start date, so the floor has the whole day to log.
// The entry id is fixed per day and product, so it's made once; deleting it keeps it deleted.
const SS_AUTO_NAME = 'ShipStation (auto)';
function ssAutoPack_(shipped, cfg) {
  const today = ymdTz_(new Date()), from = cfg.carryStart || today, tz = Session.getScriptTimeZone();
  const prods = {}; (cfg.products || []).forEach(p => { if (!p.overhead && p.completeStep) prods[p.id] = p; });
  const exists = {}, packed = {}, loose = {};
  allRows_().map(rowToEntry_).forEach(e => {
    if (/^ss-auto-/.test(String(e.id))) exists[e.id] = true;   // deleted ones too
    if (e.deleted) return;
    const p = prods[e.productId]; if (!p || e.stepId !== p.completeStep) return;
    let pk = null; try { pk = e.picks ? JSON.parse(e.picks) : null; } catch (err) { pk = null; }
    const nums = pk ? Object.keys(pk) : [];
    nums.forEach(n => { (packed[p.id] || (packed[p.id] = {}))[n] = true; });
    const l = loose[e.date + '|' + p.id] || (loose[e.date + '|' + p.id] = { units: 0, orders: 0 });
    l.units += Math.max(0, (Number(e.qty) || 0) - nums.reduce((a, n) => a + (Number(pk[n]) || 0), 0));   // logged by hand, not tied to an order
    l.orders += Math.max(0, (Number(e.orders) || 0) - nums.length);
  });
  const made = [];
  Object.keys(shipped).forEach(day => {
    if (day < from || day >= today) return;
    Object.keys(shipped[day]).forEach(pid => {
      const p = prods[pid], id = 'ss-auto-' + day + '-' + pid; if (!p || exists[id]) return;
      const by = shipped[day][pid].byOrder || {}, miss = Object.keys(by).filter(n => !(packed[pid] || {})[n]).sort();
      let units = miss.reduce((a, n) => a + by[n], 0), orders = miss.length;
      const l = loose[day + '|' + pid] || { units: 0, orders: 0 };
      if (!units || l.units >= units) return;                   // already covered by units logged by hand that day
      const partly = l.units > 0;
      units -= l.units; orders = Math.max(1, orders - l.orders);
      const noon = Utilities.parseDate(day + ' 12:00', tz, 'yyyy-MM-dd HH:mm').getTime();
      const stepName = ((p.steps || []).find(x => x.id === p.completeStep) || {}).name || p.completeStep;
      const picks = {}; miss.forEach(n => { picks[n] = by[n]; });
      upsert_({ id: id, date: day, start: noon, end: noon, employee: SS_AUTO_NAME, productId: pid, stepId: p.completeStep, kind: 'labor',
        qty: units, orders: orders, picks: partly ? null : picks,
        note: ('Labelled in ShipStation, not logged at ' + stepName + ': ' + miss.map(n => '#' + n).join(', ')).slice(0, 200) });
      made.push({ date: day, product: pid, units: units, orders: orders });
    });
  });
  return made;
}

function ssStatus_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ShipStation');
  if (!sh) return { ok: true, summary: null };
  let summary = null;
  try { summary = JSON.parse(sh.getRange('A2').getValue() || 'null'); } catch (e) { return { ok: true, summary: null }; }
  if (summary && sh.getLastRow() >= 5) summary.lines = ssLines_(sh);
  return { ok: true, summary: summary };
}
// order lines from the ShipStation tab: [orderNumber, orderDate, store, distributor, sku, name, quantity, product, units]
function ssLines_(sh) {
  return sh.getRange(5, 1, sh.getLastRow() - 4, 9).getValues().filter(r => r[0] !== '').map(r => {
    const d = r[1] instanceof Date ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[1]);
    return [String(r[0]), d, String(r[2]), String(r[3]), String(r[4]), String(r[5]), Number(r[6]) || 0, String(r[7]), Number(r[8]) || 0];
  });
}
function ssRefresh_() {
  const cur = ssStatus_().summary;
  if (cur && Date.now() - (Number(cur.fetchedAt) || 0) < SS_MIN_REFRESH_MS && getConfig_().configUpdatedAt < Number(cur.fetchedAt)) return { ok: true, summary: cur, cached: true };
  const lock = LockService.getDocumentLock(); lock.waitLock(60000);   // not the entries lock, so saving keeps working meanwhile
  try { importShipStation_(); } finally { lock.releaseLock(); }
  return ssStatus_();
}

const SS_FIRST_HOUR = 6, SS_LAST_HOUR = 17;   // hourly imports run from 6 AM through 5 PM, sheet time zone

/** Runs every hour once installShipStationSchedule has been run; imports only during the workday. */
function shipStationHourly() {
  const h = Number(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'H'));
  if (h < SS_FIRST_HOUR || h > SS_LAST_HOUR) return;
  const lock = LockService.getDocumentLock(); if (!lock.tryLock(30000)) return;
  try { importShipStation_(); } finally { lock.releaseLock(); }
}
function shipStationDaily() { shipStationHourly(); }   // left for the older daily trigger; it's removed when the schedule is installed again

/** Run once from the editor: imports now (approve the permissions it asks for) and schedules the import hourly, 6 AM to 5 PM. */
function installShipStationSchedule() {
  ScriptApp.getProjectTriggers().filter(t => ['shipStationDaily', 'shipStationHourly'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('shipStationHourly').timeBased().everyHours(1).create();
  const s = importShipStation_();
  Logger.log('Imported ' + s.orders + ' orders awaiting shipment from ' + s.stores.length + ' stores. Import set for every hour, ' + SS_FIRST_HOUR + ' AM to ' + (SS_LAST_HOUR - 12) + ' PM.');
}


// ---------- Hours worked from the timeclock (script version 18) ----------
// Runs the HR timesheet query against the database for one day (from = to = the day) and keeps the Print location only:
// each person's hours are the sum of their Print segments that day. Breaks have no location, so they're left out.
// Connection details live only in Script Properties: DB_HOST (port optional, or DB_PORT), DB_NAME, DB_USER, DB_PASSWORD
// (or a full DB_URL, jdbc:mysql://host:3306/database, in place of DB_HOST and DB_NAME).
const HOURS_LOCATION = 'Print';
// The v2 pipeline's RAW Hours query (names and hours only): one row per timeclock segment. A split night shift
// is counted on the day it started. :hours_from and :hours_to are bound as yyyy-MM-dd parameters.
const HOURS_SQL = [
  "SELECT COALESCE(NULLIF(TRIM(u.emp_id), ''), '-') AS `Employee ID`,",
  "       CONCAT(u.first_name, ' ', u.last_name) AS `Employee Name`,",
  "       DATE_FORMAT(COALESCE(ts.workday_start_time, ts.start_time), '%e-%b-%y') AS `Date`,",
  "       COALESCE(l.name, '-') AS `Location`,",
  "       CASE WHEN ts.break_id IS NOT NULL THEN CONCAT('Break: ', b.title) ELSE CONCAT('Position: ', p.title) END AS `Position/Break`,",
  "       DATE_FORMAT(ts.start_time, '%l:%i %p') AS `Start`,",
  "       DATE_FORMAT(ts.end_time, '%l:%i %p') AS `End`,",
  "       ROUND(TIMESTAMPDIFF(SECOND, ts.start_time, ts.end_time) / 3600, 2) AS `Duration`,",
  "       ts.start_time AS sort_start",
  "FROM mv_time_sheets ts",
  "INNER JOIN mv_users u ON u.id = ts.user_id",
  "LEFT JOIN mv_positions p ON p.id = ts.position_id",
  "LEFT JOIN mv_locations l ON l.id = p.location_id",
  "LEFT JOIN mv_breaks b ON b.id = ts.break_id",
  "LEFT JOIN mv_time_clocks tc ON tc.id = ts.time_clock_id",
  "WHERE ts.start_time >= DATE_SUB(:hours_from, INTERVAL 2 DAY)",
  "  AND ts.start_time < DATE_ADD(:hours_to, INTERVAL 3 DAY)",
  "  AND DATE(COALESCE(",
  "        (SELECT COALESCE(pc.workday_start_time, pc.start_time)",
  "         FROM mv_time_clocks pc",
  "         WHERE pc.user_id = tc.user_id AND pc.id <> tc.id",
  "           AND TIMESTAMPDIFF(HOUR, pc.start_time, pc.end_time) < 16",
  "           AND pc.end_time BETWEEN DATE_SUB(tc.start_time, INTERVAL 2 MINUTE) AND DATE_ADD(tc.start_time, INTERVAL 2 MINUTE)",
  "         ORDER BY pc.id DESC LIMIT 1),",
  "        ts.workday_start_time, ts.start_time)) BETWEEN :hours_from AND :hours_to"
].join('\n');

function hoursDb_() {
  const p = PropertiesService.getScriptProperties(), get = k => String(p.getProperty(k) || '').trim();
  const user = get('DB_USER'), pass = p.getProperty('DB_PASSWORD');
  let url = get('DB_URL');
  if (!url && get('DB_HOST') && get('DB_NAME')) {
    const host = get('DB_HOST').replace(/^jdbc:mysql:\/\//, '').replace(/\/+$/, '');
    url = 'jdbc:mysql://' + host + (/:\d+$/.test(host) ? '' : ':' + (get('DB_PORT') || '3306')) + '/' + get('DB_NAME');
  }
  const missing = [!url && 'DB_HOST and DB_NAME', !user && 'DB_USER', !pass && 'DB_PASSWORD'].filter(Boolean);
  if (missing.length) throw new Error('Hours can\'t be pulled yet: add ' + missing.join(', ') + ' in the script\'s Project Settings → Script Properties.');
  return Jdbc.getConnection(url, user, pass);
}
// rows: [name, date, location, position, duration]
function printHours_(rows, date) {
  const by = {};
  rows.forEach(r => {
    if (String(r[2] || '').trim().toLowerCase() !== HOURS_LOCATION.toLowerCase()) return;
    if (/^\s*break/i.test(String(r[3] || ''))) return;
    const name = String(r[0] || '').trim(), h = Number(r[4]);
    if (!name || !isFinite(h) || h <= 0) return;
    by[name] = (by[name] || 0) + h;
  });
  return Object.keys(by).sort().map(n => ({ name: n, hours: Math.round(by[n] * 100) / 100 }));
}
function pullHours_(date) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error('Pick a date first.');
  const conn = hoursDb_(), rows = [];
  try {
    // named parameters become ? placeholders, bound in order; the date has already been checked as yyyy-MM-dd
    const names = [], sql = HOURS_SQL.replace(/:(hours_from|hours_to)\b/g, (m, k) => { names.push(k); return '?'; });
    const st = conn.prepareStatement(sql);
    names.forEach((k, i) => st.setString(i + 1, date));
    const rs = st.executeQuery(), md = rs.getMetaData(), n = md.getColumnCount();
    const col = {}; for (let i = 1; i <= n; i++) col[String(md.getColumnLabel(i)).toLowerCase()] = i;
    const at = (label, fallback) => col[label] || fallback;
    const cName = at('employee name', 2), cDate = at('date', 3), cLoc = at('location', 4), cPos = at('position/break', 5), cDur = at('duration', 8);
    while (rs.next()) rows.push([rs.getString(cName), rs.getString(cDate), rs.getString(cLoc), rs.getString(cPos), rs.getString(cDur)]);
    rs.close(); st.close();
  } finally { conn.close(); }
  const techs = printHours_(rows, date);
  return { ok: true, date: date, techs: techs, total: Math.round(techs.reduce((a, t) => a + t.hours, 0) * 100) / 100 };
}

/** Run once from the editor after adding the DB_ properties: checks the connection and shows yesterday's Print hours. */
function testPullHours() {
  const d = new Date(Date.now() - 86400000), date = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  const r = pullHours_(date);
  Logger.log('Print hours for ' + date + ': ' + (r.techs.length ? r.techs.map(t => t.name + ' ' + t.hours).join(', ') : 'none') + '.');
}

/** Run once from the editor after pasting this version, to allow the script to send email as you. */
function authorizeEmail() { Logger.log('Emails left today: ' + MailApp.getRemainingDailyQuota()); }

/** Run once from the editor (select setup, press Run) to create the tabs and grant access. */
function setup() { entriesSheet_(); configSheet_(); }
