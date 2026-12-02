/**
 * POIMS monthly reminder emails. Settings live in remindersConfig.gs.
 *
 * Run from the Apps Script editor (Run menu):
 *   rem_preview()            builds every email for last month and logs a summary. Sends nothing.
 *   rem_sendNow()            sends now. While REM_TEST_MODE is true, everything goes to REM_TEST_RECIPIENTS.
 *   rem_installTrigger()     sends automatically on day REM_SEND_DAY of every month at REM_SEND_HOUR.
 *   rem_removeTrigger()      stops the automatic monthly send.
 *
 * What counts as pending, for trips in the previous calendar month:
 *   TD trips   : listed in the division's TDNCList1 tab (TD trips the ESD has not closed yet).
 *                "Not started" if the ESD never saved it, otherwise any blank mandatory fields.
 *   ESD trips  : rows in ESDtripData without "Yes" in column AH (Confirmation?).
 * Records are read only. This file never edits a trip.
 */

/* ---------- entry points ---------- */

function rem_preview() {
  rem_guard_();
  const run = rem_build_();
  const lines = ['Period: ' + run.label + (REM_TEST_MODE ? '  (TEST MODE)' : '')];
  run.divisions.forEach(d => lines.push(
    d.division + ': ' + d.tdItems.length + ' TD, ' + d.esdItems.length + ' ESD, ' + d.incomplete + ' incomplete' +
    (d.total ? '  -> ' + d.to.join(', ') : '  (no email)') + (d.errors.length ? '  ! ' + d.errors.join('; ') : '')));
  if (run.unmapped.length) lines.push('POI users with no division: ' + run.unmapped.join(', '));
  lines.push('Summary -> ' + REM_GM_EMAIL);
  Logger.log(lines.join('\n'));
  return lines.join('\n');
}

function rem_sendNow() {
  rem_guard_();
  return rem_send_(rem_build_());
}

/** Called by the monthly trigger. */
function rem_monthlyJob() {
  rem_guard_();
  rem_send_(rem_build_());
}

function rem_installTrigger() {
  rem_guard_();
  rem_removeTrigger();
  ScriptApp.newTrigger('rem_monthlyJob').timeBased()
    .onMonthDay(REM_SEND_DAY).atHour(REM_SEND_HOUR).inTimezone('Asia/Thimphu').create();
  Logger.log('Monthly reminder trigger installed: day ' + REM_SEND_DAY + ', ' + REM_SEND_HOUR + ':00.');
}

function rem_removeTrigger() {
  rem_guard_();
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'rem_monthlyJob')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/* ---------- guard ---------- */

// Top-level functions are reachable from the web page through google.script.run.
// Only the script owner (editor or trigger) may run these, never a portal visitor.
function rem_guard_() {
  const me = Session.getEffectiveUser().getEmail();
  const caller = Session.getActiveUser().getEmail();
  if (!me || caller !== me) throw new Error('Reminder functions can only be run by the script owner.');
}

/* ---------- collect ---------- */

function rem_build_() {
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const end = new Date(now.getFullYear(), now.getMonth(), 1);
  const label = Utilities.formatDate(start, 'Asia/Thimphu', 'MMMM yyyy');

  const users = rem_usersByDivision_();
  const divisions = Object.keys(REM_DIVISIONS).sort().map(name => {
    const d = rem_collectDivision_(name, start, end);
    d.to = rem_unique_([REM_DIVISIONS[name].office].concat(users.byDivision[name] || []));
    return d;
  });
  return { start: start, end: end, label: label, divisions: divisions, unmapped: users.unmapped };
}

function rem_collectDivision_(name, start, end) {
  const out = { division: name, tdItems: [], esdItems: [], incomplete: 0, total: 0, errors: [] };
  let ss;
  try { ss = SpreadsheetApp.openById(REM_DIVISIONS[name][REM_ENV]); }
  catch (e) { out.errors.push('cannot open sheet: ' + e.message); return out; }

  // ESD trips not closed
  const esd = rem_tripRows_(ss, 'ESDtripData', out.errors);
  esd.forEach(r => {
    const when = rem_date_(r[7]) || rem_date_(r[1]);
    if (!when || when < start || when >= end) return;
    if (String(r[33]).trim().toLowerCase() === 'yes') return;
    out.esdItems.push(rem_item_(r[0], when, r, rem_missing_(r)));
  });

  // TD trips the ESD has not closed (TDNCList1: B id, C division, D substation, E feeder, F trip time)
  const saved = {};
  rem_tripRows_(ss, 'TDtripData', out.errors).forEach(r => { saved[String(r[0]).trim()] = r; });
  const nc = ss.getSheetByName('TDNCList1');
  if (!nc) out.errors.push('no TDNCList1 tab');
  else {
    const v = nc.getDataRange().getValues();
    if (/^#/.test(String(v[0] && v[0][1]))) out.errors.push('TDNCList1 shows ' + v[0][1]);
    v.slice(1).forEach(r => {
      const id = String(r[1] || '').trim();
      if (!id || /^#/.test(id)) return;
      const when = rem_date_(r[5]);
      if (!when || when < start || when >= end) return;
      const row = saved[id];
      if (row) out.tdItems.push(rem_item_(id, when, row, rem_missing_(row)));
      else out.tdItems.push({ id: id, when: when, place: [r[3], r[4]].filter(String).join(' / '), missing: null });
    });
  }

  const all = out.tdItems.concat(out.esdItems);
  out.total = all.length;
  out.incomplete = all.filter(i => i.missing === null || i.missing.length).length;
  return out;
}

// Data rows of a trip tab. The header row is the one whose column A reads "Tripping_ID".
function rem_tripRows_(ss, tab, errors) {
  const sh = ss.getSheetByName(tab);
  if (!sh) { errors.push('no ' + tab + ' tab'); return []; }
  const v = sh.getDataRange().getValues();
  let h = 0;
  for (let i = 0; i < Math.min(5, v.length); i++) if (String(v[i][0]).trim() === 'Tripping_ID') { h = i; break; }
  return v.slice(h + 1).filter(r => String(r[0]).trim()).map(r => { while (r.length < 34) r.push(''); return r; });
}

function rem_item_(id, when, r, missing) {
  return { id: String(id).trim(), when: when, place: [r[3], r[4]].filter(String).join(' / '), missing: missing };
}

function rem_missing_(r) {
  return REM_MANDATORY.filter(f => { const x = r[f[1] - 1]; return x === '' || x === null || String(x).trim() === ''; })
                      .map(f => f[0]);
}

function rem_date_(x) {
  if (x instanceof Date && !isNaN(x)) return x;
  if (x === '' || x === null || x === undefined) return null;
  const d = new Date(x);
  return isNaN(d) ? null : d;
}

function rem_usersByDivision_() {
  const byDivision = {}, unmapped = [];
  REM_POI_USERS.forEach(u => {
    const div = rem_officeToDivision_(u[0]);
    if (!div) { unmapped.push(u[0] + ' (' + u[1] + ')'); return; }
    (byDivision[div] = byDivision[div] || []).push(u[1]);
  });
  return { byDivision: byDivision, unmapped: unmapped };
}

function rem_officeToDivision_(office) {
  const key = String(office).toLowerCase().replace(/[^a-z]/g, '').replace(/^essd|^esd/, '');
  return REM_OFFICE_TO_DIVISION[key] || null;
}

function rem_unique_(list) {
  const seen = {};
  return list.map(e => String(e || '').trim().toLowerCase())
             .filter(e => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e) && !seen[e] && (seen[e] = true));
}

/* ---------- send ---------- */

function rem_send_(run) {
  const toSend = run.divisions.filter(d => d.total > 0);
  const perEmail = REM_TEST_MODE ? REM_TEST_RECIPIENTS.length : 0;
  const needed = toSend.reduce((n, d) => n + (perEmail || d.to.length), 0) + (perEmail || 1);
  const quota = MailApp.getRemainingDailyQuota();
  if (quota < needed) {
    rem_log_(run, 'ALL', '', 0, 'NOT SENT: needs ' + needed + ' recipients, daily quota left ' + quota);
    throw new Error('Not enough email quota today (' + quota + ' left, ' + needed + ' needed).');
  }

  let sent = 0;
  toSend.forEach(d => {
    const subject = 'POIMS: ' + d.total + ' outage record' + (d.total === 1 ? '' : 's') + ' to complete for ' + run.label + ' (' + d.division + ')';
    try {
      rem_mail_(d.to, subject, rem_divisionHtml_(run, d));
      rem_log_(run, d.division, d.to.join(', '), d.total, 'sent' + (d.errors.length ? ' (warnings: ' + d.errors.join('; ') + ')' : ''));
      sent++;
    } catch (e) {
      rem_log_(run, d.division, d.to.join(', '), d.total, 'FAILED: ' + e.message);
    }
  });
  run.divisions.filter(d => d.total === 0).forEach(d =>
    rem_log_(run, d.division, '', 0, d.errors.length ? 'skipped, could not read: ' + d.errors.join('; ') : 'nothing pending, no email'));

  try {
    rem_mail_([REM_GM_EMAIL], 'POIMS: monthly outage record summary for ' + run.label, rem_summaryHtml_(run));
    rem_log_(run, 'GM summary', REM_GM_EMAIL, run.divisions.reduce((n, d) => n + d.total, 0), 'sent');
  } catch (e) {
    rem_log_(run, 'GM summary', REM_GM_EMAIL, 0, 'FAILED: ' + e.message);
  }
  const msg = (REM_TEST_MODE ? 'TEST MODE: ' : '') + sent + ' division emails and the GM summary sent for ' + run.label + '.';
  Logger.log(msg);
  return msg;
}

function rem_mail_(to, subject, html) {
  const banner = REM_TEST_MODE
    ? '<div style="background:#fff7e6;border:1px solid #f0c36d;padding:10px 12px;margin-bottom:16px;font-size:13px">' +
      '<b>Test email.</b> In live mode this would go to: ' + rem_esc_(to.join(', ')) + '</div>'
    : '';
  MailApp.sendEmail({
    to: (REM_TEST_MODE ? REM_TEST_RECIPIENTS : to).join(','),
    subject: (REM_TEST_MODE ? '[TEST] ' : '') + subject,
    htmlBody: '<div style="font-family:Segoe UI,Arial,sans-serif;color:#1f2d2b;font-size:14px;max-width:760px">' + banner + html + '</div>',
    name: REM_SENDER_NAME
  });
}

function rem_log_(run, division, to, count, status) {
  try {
    const ss = SpreadsheetApp.openById(SS_ID);
    let sh = ss.getSheetByName(REM_LOG_TAB);
    if (!sh) {
      sh = ss.insertSheet(REM_LOG_TAB);
      sh.appendRow(['Time', 'Mode', 'Period', 'Division', 'To', 'Records', 'Status']);
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date(), REM_TEST_MODE ? 'test' : 'live', run.label, division, to, count, status]);
  } catch (e) { Logger.log('Log failed: ' + e.message); }
}

/* ---------- email bodies ---------- */

function rem_divisionHtml_(run, d) {
  const portal = rem_portalUrl_();
  return '<p>Dear ESD ' + rem_esc_(d.division) + ' team,</p>' +
    '<p>The following outage records from <b>' + rem_esc_(run.label) + '</b> still need to be completed and closed in POIMS:</p>' +
    '<ul style="margin:0 0 16px;padding-left:20px">' +
      '<li><b>' + d.tdItems.length + '</b> TD tripping' + (d.tdItems.length === 1 ? '' : 's') + ' to follow up</li>' +
      '<li><b>' + d.esdItems.length + '</b> ESD tripping' + (d.esdItems.length === 1 ? '' : 's') + ' not closed</li>' +
      '<li><b>' + d.incomplete + '</b> of these have mandatory fields left blank</li>' +
    '</ul>' +
    rem_table_('TD trippings to follow up (Record Outages, then "Update TD tripping")', d.tdItems) +
    rem_table_('ESD trippings not closed (Record Outages, then "Update ESD tripping")', d.esdItems) +
    '<p>Fill in every field marked * and press <b>Close Tripping</b>. A record leaves this list once it is closed.</p>' +
    (portal ? '<p><a href="' + portal + '" style="color:#008080">Open POIMS</a></p>' : '') +
    '<p style="color:#6b7b78;font-size:12px">This is an automated monthly reminder from POIMS. It lists records from the previous month only.</p>';
}

function rem_table_(title, items) {
  if (!items.length) return '';
  const th = 'style="text-align:left;padding:6px 8px;border-bottom:2px solid #008080;font-size:12px;color:#40524f"';
  const td = 'style="padding:6px 8px;border-bottom:1px solid #e3e9e8;vertical-align:top;font-size:13px"';
  const rows = items.sort((a, b) => a.when - b.when).map(i => {
    const status = i.missing === null ? '<span style="color:#b42318">Not started</span>'
      : i.missing.length ? '<span style="color:#b54708">Missing: ' + rem_esc_(i.missing.join(', ')) + '</span>'
      : 'Complete, ready to close';
    return '<tr><td ' + td + '>' + rem_esc_(i.id) + '</td><td ' + td + '>' +
      Utilities.formatDate(i.when, 'Asia/Thimphu', 'dd MMM yyyy HH:mm') + '</td><td ' + td + '>' +
      rem_esc_(i.place) + '</td><td ' + td + '>' + status + '</td></tr>';
  }).join('');
  return '<h3 style="font-size:15px;margin:20px 0 6px;color:#00605f">' + rem_esc_(title) + '</h3>' +
    '<table style="border-collapse:collapse;width:100%"><tr><th ' + th + '>Trip ID</th><th ' + th + '>Trip time</th>' +
    '<th ' + th + '>Substation / feeder</th><th ' + th + '>Status</th></tr>' + rows + '</table>';
}

function rem_summaryHtml_(run) {
  const th = 'style="text-align:right;padding:6px 8px;border-bottom:2px solid #008080;font-size:12px;color:#40524f"';
  const td = 'style="text-align:right;padding:6px 8px;border-bottom:1px solid #e3e9e8;font-size:13px"';
  const left = ' style="text-align:left;padding:6px 8px;border-bottom:1px solid #e3e9e8;font-size:13px"';
  const t = { td: 0, esd: 0, inc: 0, all: 0 };
  const rows = run.divisions.map(d => {
    t.td += d.tdItems.length; t.esd += d.esdItems.length; t.inc += d.incomplete; t.all += d.total;
    return '<tr><td' + left + '>' + rem_esc_(d.division) + (d.errors.length ? ' *' : '') + '</td><td ' + td + '>' + d.tdItems.length +
      '</td><td ' + td + '>' + d.esdItems.length + '</td><td ' + td + '>' + d.incomplete + '</td><td ' + td + '><b>' + d.total + '</b></td></tr>';
  }).join('');
  const notes = run.divisions.filter(d => d.errors.length);
  return '<p>Dear Sir/Madam,</p>' +
    '<p>Outage records from <b>' + rem_esc_(run.label) + '</b> that the divisions have not yet completed and closed in POIMS, as of ' +
    Utilities.formatDate(new Date(), 'Asia/Thimphu', 'dd MMM yyyy') + ':</p>' +
    '<table style="border-collapse:collapse;width:100%"><tr><th style="text-align:left;padding:6px 8px;border-bottom:2px solid #008080;font-size:12px;color:#40524f">Division</th>' +
    '<th ' + th + '>TD trips to follow up</th><th ' + th + '>ESD trips not closed</th><th ' + th + '>Incomplete</th><th ' + th + '>Total pending</th></tr>' +
    rows + '<tr><td' + left + '><b>All divisions</b></td><td ' + td + '><b>' + t.td + '</b></td><td ' + td + '><b>' + t.esd +
    '</b></td><td ' + td + '><b>' + t.inc + '</b></td><td ' + td + '><b>' + t.all + '</b></td></tr></table>' +
    '<p style="font-size:13px">"Incomplete" counts records with mandatory fields left blank, including TD trips not yet started. ' +
    'Each division with pending records received its own list today.</p>' +
    (notes.length ? '<p style="font-size:12px;color:#6b7b78">* Could not be read in full: ' +
      rem_esc_(notes.map(d => d.division + ' (' + d.errors.join('; ') + ')').join(', ')) + '</p>' : '') +
    '<p style="color:#6b7b78;font-size:12px">This is an automated monthly summary from POIMS.</p>';
}

function rem_portalUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

function rem_esc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}
