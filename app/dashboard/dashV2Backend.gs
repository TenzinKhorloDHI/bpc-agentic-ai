/**
 * POIMS Dashboard v2: data source (read-only).
 * Returns trip records and monthly customer counts in a compact form. The page does the filtering and maths
 * in the browser, so changing a filter is instant.
 * Needs only the existing getSession() from Code.gs to confirm the caller is signed in.
 */
function dash2_toMs_(v) {
  if (v instanceof Date) return v.getTime();
  if (typeof v === 'number' && v > 20000) return Math.round((v - 25569) * 86400000); // sheet serial number
  return null;
}

/**
 * True if the session ID exists in the Sessions tab of the login sheet.
 * Looks in column A directly, so it works whether or not the tab has a header row.
 * (The existing getSession() finds columns by header name, and the Sessions tab in our copy has no header.)
 */
function dash2_isSignedIn_(sessionId) {
  if (!sessionId) return false;
  if (typeof SS_ID !== 'undefined') {
    const name = (typeof SESSIONS_SHEET !== 'undefined') ? SESSIONS_SHEET : 'Sessions';
    const sh = SpreadsheetApp.openById(SS_ID).getSheetByName(name);
    if (sh && sh.getLastRow() > 0) {
      const hit = sh.getRange(1, 1, sh.getLastRow(), 1).createTextFinder(String(sessionId)).matchEntireCell(true).findNext();
      if (hit) return true;
    }
  }
  return (typeof getSession === 'function') && !!getSession(sessionId);
}

function dash2_getData(sessionId) {
  if (!sessionId) throw new Error('Not signed in: the page could not find your session. Please log out and log in again.');
  if (!dash2_isSignedIn_(sessionId)) throw new Error('Not signed in: your session was not found. Please log out and log in again.');
  const ids = DASH2_SHEETS[DASH2_ENV];
  if (!ids) throw new Error('DASH2_ENV must be "dev" or "prod".');

  const ss = SpreadsheetApp.openById(ids.overall);
  const ws = ss.getSheetByName(DASH2_OVERALL_TAB);
  if (!ws) throw new Error('Tab "' + DASH2_OVERALL_TAB + '" not found.');
  const n = ws.getLastRow() - 1;
  const v = n > 0 ? ws.getRange(2, 1, n, 13).getValues() : [];
  // A id, B entry date, C division, D substation, E feeder, F trip time, G restore time, H duration,
  // I customers affected, J weather, K outage type, L main cause, M elaboration
  const trips = [];
  v.forEach(r => {
    if (!r[0]) return;
    const t = dash2_toMs_(r[5]);
    if (!t) return;
    trips.push([
      String(r[0]).trim(), t, dash2_toMs_(r[6]),
      String(r[2]).trim(), String(r[4]).trim(), String(r[3]).trim(),
      Number(r[8]) || 0,
      String(r[10] || '').trim(), String(r[11] || '').trim(), String(r[9] || '').trim()
    ]);
  });

  const cs = SpreadsheetApp.openById(ids.customers).getSheetByName(DASH2_CUSTOMER_TAB);
  if (!cs) throw new Error('Tab "' + DASH2_CUSTOMER_TAB + '" not found.');
  const cn = cs.getLastRow() - 1;
  const cv = cn > 0 ? cs.getRange(2, 1, cn, 4).getValues() : [];
  const cust = [];
  cv.forEach(r => {
    const p = dash2_toMs_(r[2]);
    const total = Number(r[3]);
    if (r[1] && p && total > 0) cust.push([String(r[1]).trim(), p, total]);
  });

  // Returned as one JSON string: google.script.run converts a single string far faster than thousands of small arrays.
  return JSON.stringify({ trips: trips, cust: cust, tz: ss.getSpreadsheetTimeZone(), generatedAt: new Date().getTime(), env: DASH2_ENV });
}
