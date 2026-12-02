/**
 * POIMS chatbot ("Ask POIMS"): every tool Claude can call, in one file. Read-only: nothing here writes to a sheet.
 *
 *   1. Loading the data           each sheet is read only when a tool needs it, and cached for CHAT_CACHE_MINUTES
 *   2. Shared helpers             trip types, date windows, divisions, customer counts, SAIFI/SAIDI maths
 *   3. Data tools (8)             small tables of figures from the Overall trip database, plus check_categories
 *   3b. Tools for other sheets (4) feeder_reliability, feeder_list, relay_and_control, outage_notifications
 *   4. Analysis tools (4)         forecast, chart, spreadsheet, document
 *   5. Tool list                  CHAT_TOOLS (the code) and CHAT_TOOL_DEFS (what Claude is told about each tool)
 *
 * Every tool is a function (D, args) -> small JSON result. D comes from chatT_ctx_: it reads the trip database the first
 * time a tool touches the trips, so a question that needs no trip figures reads nothing from it.
 *   - Results are aggregated figures, never raw sheet rows, user accounts or staff details. Exceptions: check_categories
 *     sends the Detail Remarks text of the trips it checks (cut to 300 characters), and outage_notifications sends the
 *     area and reason of published notices (cut to 150 characters; these notices are already public).
 *   - A result with a `chart` or `file` property: that part is drawn or offered as a download on the page and is NOT sent
 *     to Claude; Claude gets only the matching `chart_summary` / `file_summary`.
 *   - Bad arguments throw an Error with a plain message; chatT_run_ passes the message to Claude so it can retry.
 *
 * Definitions match Dashboard v2: sustained = not momentary; duration = restore time minus trip time;
 * fault trips = Sustained fault trip + Momentary outage; customers from CustomerMonthly at the period end.
 *
 * Only the loaders (chatS_cached_, chatS_open_, chatT_getData_, chatT_catSource_ and the chatS_* sheet readers) use Apps
 * Script services; everything else is plain JavaScript, so it can be tested offline.
 *
 * Adding a tool: write `function chatX_myTool_(D, a) { ... }` in section 4, then add it to CHAT_TOOLS and describe it
 * in CHAT_TOOL_DEFS (section 5). Top-level constants must be defined above the code that uses them at load time.
 */
const CHAT_T = { FAULT: 'Sustained fault trip', MOM: 'Momentary outage', EMG: 'Emergency shutdown outage', PLN: 'Planned shutdown outage', GRID: 'Grid failure outage' };
const CHAT_DAY = 86400000;


/* =====================================================================================================================
 * 1. LOADING THE DATA (Apps Script only)
 * ===================================================================================================================== */

/** Sheet cell -> milliseconds. Accepts a Date or a sheet serial number; anything else is null (the row is skipped). */
function chatT_toMs_(v) {
  if (v instanceof Date) return v.getTime();
  if (typeof v === 'number' && v > 20000) return Math.round((v - 25569) * CHAT_DAY);
  return null;
}

/**
 * Runs loader() and keeps its result in the script cache for CHAT_CACHE_MINUTES, under `key`.
 * The copy is split into 90 KB pieces because one cache entry holds at most 100 KB. Every sheet below goes through this,
 * so each one is read at most once per CHAT_CACHE_MINUTES, and only when a question needs it.
 */
function chatS_cached_(key, loader) {
  const cache = CacheService.getScriptCache(), k = 'chatS2_' + key, head = cache.get(k + '_n');
  if (head) {
    const keys = []; for (let i = 0; i < +head; i++) keys.push(k + '_' + i);
    const got = cache.getAll(keys);
    if (keys.every(x => got[x])) { try { return JSON.parse(keys.map(x => got[x]).join('')); } catch (e) { /* read again */ } }
  }
  const raw = loader();
  try {
    const s = JSON.stringify(raw), size = 90000, put = {};
    let i = 0; for (; i * size < s.length; i++) put[k + '_' + i] = s.slice(i * size, (i + 1) * size);
    put[k + '_n'] = String(i);
    cache.putAll(put, CHAT_CACHE_MINUTES * 60);
  } catch (e) { /* cache is a convenience only */ }
  return raw;
}
function chatS_open_(key) {
  const id = (CHAT_SHEETS[CHAT_ENV] || {})[key];
  if (!id) throw new Error('No "' + key + '" sheet set for CHAT_ENV "' + CHAT_ENV + '" in chatConfig.gs.');
  return SpreadsheetApp.openById(id);
}

/** Reads the Overall trip tab (A:M) and the CustomerMonthly tab (or the cached copy) and builds the trip data. */
function chatT_getData_() {
  return chatT_build_(chatS_cached_('overall', () => {
    const ss = chatS_open_('overall'), ws = ss.getSheetByName(CHAT_OVERALL_TAB);
    if (!ws) throw new Error('Tab "' + CHAT_OVERALL_TAB + '" not found in the overall sheet.');
    const n = ws.getLastRow() - 1, v = n > 0 ? ws.getRange(2, 1, n, 13).getValues() : [];
    const trips = [];
    v.forEach(r => {
      const t = chatT_toMs_(r[5]); if (!r[0] || !t) return;
      trips.push([String(r[0]).trim(), t, chatT_toMs_(r[6]), String(r[2]).trim(), String(r[4]).trim(), String(r[3]).trim(),
        Number(r[8]) || 0, String(r[10] || '').trim(), String(r[11] || '').trim()]);
    });
    const cs = chatS_open_('customers').getSheetByName(CHAT_CUSTOMER_TAB);
    const cn = cs.getLastRow() - 1, cv = cn > 0 ? cs.getRange(2, 1, cn, 4).getValues() : [];
    const cust = [];
    cv.forEach(r => { const p = chatT_toMs_(r[2]), tot = Number(r[3]); if (r[1] && p && tot > 0) cust.push([String(r[1]).trim(), p, tot]); });
    const tz = ss.getSpreadsheetTimeZone();
    const z = Utilities.formatDate(new Date(), tz, 'Z'); // e.g. +0600
    return { trips: trips, cust: cust, tz: tz, offMin: (z[0] === '-' ? -1 : 1) * (+z.slice(1, 3) * 60 + +z.slice(3, 5)) };
  }));
}

/**
 * The D that every tool receives. Nothing is read when it is created: the trip data (Overall + CustomerMonthly) is read
 * the first time a tool touches D.trips, D.cust, D.divisions, D.minT or D.maxT. A question that needs only, say, outage
 * notices never opens the trip database. tz/offMin fall back to Bhutan time (UTC+6, no daylight saving) until then.
 * Tests can pass a plain object with the same fields instead.
 */
function chatT_ctx_() {
  let core = null;
  const D = {}, need = () => core || (core = chatT_getData_());
  ['trips', 'cust', 'divisions', 'minT', 'maxT'].forEach(k => Object.defineProperty(D, k, { enumerable: true, get: () => need()[k] }));
  Object.defineProperty(D, 'tz', { enumerable: true, get: () => (core ? core.tz : 'Asia/Thimphu') });
  Object.defineProperty(D, 'offMin', { enumerable: true, get: () => (core ? core.offMin : 360) });
  return D;
}


/* =====================================================================================================================
 * 2. SHARED HELPERS (plain JavaScript)
 * ===================================================================================================================== */

/** Raw arrays -> trip objects with duration and a "bad duration" flag, customer counts by division, date range. */
function chatT_build_(raw) {
  const trips = raw.trips.map(r => {
    const dur = r[2] ? (r[2] - r[1]) / 36e5 : null;
    return { id: r[0], t: r[1], r: r[2], div: r[3], fdr: r[4], sub: r[5], c: r[6], type: r[7], cause: r[8], dur: dur, bad: dur !== null && (dur < 0 || dur > 720) };
  });
  const cust = {};
  raw.cust.forEach(r => { (cust[r[0]] = cust[r[0]] || []).push([r[1], r[2]]); });
  Object.keys(cust).forEach(k => cust[k].sort((a, b) => a[0] - b[0]));
  let minT = Infinity, maxT = 0; const divs = {};
  trips.forEach(x => { if (x.t < minT) minT = x.t; if (x.t > maxT) maxT = x.t; divs[x.div] = 1; });
  return { trips: trips, cust: cust, tz: raw.tz, offMin: raw.offMin || 360, minT: minT, maxT: maxT, divisions: Object.keys(divs).filter(Boolean).sort() };
}
function chatT_isMom_(x) { return x.type === CHAT_T.MOM || (x.type === '' && x.dur !== null && x.dur <= 5 / 60); }
function chatT_isPlanned_(x) { return x.type === CHAT_T.PLN; }
function chatT_isFault_(x) { return x.type === CHAT_T.FAULT || x.type === CHAT_T.MOM; }
function chatT_norm_(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ''); }
function chatT_day_(D, ms) { const d = new Date(ms + D.offMin * 60000); return d.toISOString().slice(0, 10); }
function chatT_parseDay_(D, s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '').trim()); if (!m) return null;
  return Date.UTC(+m[1], +m[2] - 1, +m[3]) - D.offMin * 60000;
}
function chatT_r_(v, d) { if (v == null || !isFinite(v)) return null; const p = Math.pow(10, d == null ? 2 : d); return Math.round(v * p) / p; }
function chatT_top_(obj) { return Object.keys(obj).sort((a, b) => obj[b] - obj[a])[0] || null; }

/** The 19 divisions, spelled as in the trip database, the customer tables and the feeder sheets. */
const CHAT_DIVISIONS = ['Bumthang', 'Chhukha', 'Dagana', 'Haa', 'Lhuentse', 'Mongar', 'Paro', 'Pema Gatshel', 'Punakha', 'Samdrup Jongkhar',
  'Samtse', 'Sarpang', 'Thimphu', 'Trashi Yangtse', 'Trashigang', 'Trongsa', 'Tsirang', 'Wangdue Phodrang', 'Zhemgang'];
/**
 * Other names for a division (town and office names, short forms) -> the division name. The ESSD lines (last two rows)
 * are the same unconfirmed mapping the reminder emails use; they let notices from an ESSD office count under its division.
 */
const CHAT_DIV_ALIASES = { phuentsholing: 'Chhukha', phuntsholing: 'Chhukha', gelephu: 'Sarpang', wangdue: 'Wangdue Phodrang', wangduephodrang: 'Wangdue Phodrang',
  tashiyangtse: 'Trashi Yangtse', trashiyangtse: 'Trashi Yangtse', pemagatshel: 'Pema Gatshel', tashigang: 'Trashigang', lhuntse: 'Lhuentse', samdrupjongkhar: 'Samdrup Jongkhar', sj: 'Samdrup Jongkhar',
  dorokha: 'Samtse', tashicholing: 'Samtse', jomotshangkha: 'Samdrup Jongkhar', samdrupcholing: 'Samdrup Jongkhar', panbang: 'Zhemgang',
  phobjikha: 'Wangdue Phodrang', tangmachu: 'Lhuentse', wamrong: 'Trashigang', gasa: 'Punakha', gedu: 'Chhukha' };
/** Free-text division (or ESD/ESSD office name) -> the division name, or '' if not recognised. Reads no sheet. */
function chatT_divOf_(name) {
  const n = chatT_norm_(String(name || '').replace(/^\s*(esd|essd)\s*[,:\-]?\s*/i, ''));
  return CHAT_DIVISIONS.filter(d => chatT_norm_(d) === n)[0] || CHAT_DIV_ALIASES[n] || '';
}
/** Free-text division -> exact division name, or null for all divisions. Unknown names throw with the valid list. */
function chatT_division_(D, name) {
  if (!name || /^all/i.test(String(name))) return null;
  const hit = chatT_divOf_(name);
  if (!hit) throw new Error('Unknown division "' + name + '". Valid divisions: ' + CHAT_DIVISIONS.join(', '));
  return hit;
}
/** {from,to} -> a date window without reading any sheet. Default: the `days` days up to `endMs` (or today). */
function chatS_window_(D, a, endMs, days) {
  a = a || {};
  let end = a.to ? chatT_parseDay_(D, a.to) : null;
  end = end == null ? (endMs || Date.now()) + 1 : end + CHAT_DAY;
  let start = a.from ? chatT_parseDay_(D, a.from) : null;
  if (start == null) start = end - (days || 90) * CHAT_DAY;
  if (start >= end) throw new Error('"from" must be before "to".');
  return { start: start, end: end };
}
/** Resolves {from,to,division} into a window and the trips in it. Defaults: the 90 days up to the last record. */
function chatT_window_(D, a) {
  a = a || {};
  let end = a.to ? chatT_parseDay_(D, a.to) : null;
  end = end == null ? D.maxT + 1 : end + CHAT_DAY;
  let start = a.from ? chatT_parseDay_(D, a.from) : null;
  if (start == null) start = end - 90 * CHAT_DAY;
  if (start >= end) throw new Error('"from" must be before "to".');
  const div = chatT_division_(D, a.division);
  const list = D.trips.filter(x => x.t >= start && x.t < end && (!div || x.div === div));
  return { start: start, end: end, div: div, list: list,
    period: { from: chatT_day_(D, start), to: chatT_day_(D, end - 1), division: div || 'All divisions' } };
}
/** Customers served: for each division, the latest CustomerMonthly figure on or before atMs (all divisions if div is null). */
function chatT_custTotal_(D, div, atMs) {
  let sum = 0;
  (div ? [div] : Object.keys(D.cust)).forEach(n => {
    const a = D.cust[n]; if (!a) return;
    let pick = a[0]; for (let i = 0; i < a.length; i++) { if (a[i][0] <= atMs) pick = a[i]; else break; }
    sum += pick[1];
  });
  return sum;
}
/** Counts and reliability indices for a list of trips. Bad durations are left out of hours. */
function chatT_calc_(list, totalCust, includePlanned) {
  const o = { trips: list.length, sustained: 0, momentary: 0, planned: 0, customer_interruptions: 0, momentary_customer_interruptions: 0, customer_hours: 0, outage_hours: 0 };
  list.forEach(x => {
    const ok = x.dur !== null && !x.bad;
    if (chatT_isMom_(x)) { o.momentary++; o.momentary_customer_interruptions += x.c; return; }
    o.sustained++;
    const pl = chatT_isPlanned_(x); if (pl) o.planned++;
    if (!pl || includePlanned) { o.customer_interruptions += x.c; if (ok) o.customer_hours += x.c * x.dur; }
    if (ok) o.outage_hours += x.dur;
  });
  o.SAIFI = totalCust ? chatT_r_(o.customer_interruptions / totalCust, 3) : null;
  o.SAIDI_hours = totalCust ? chatT_r_(o.customer_hours / totalCust, 3) : null;
  o.MAIFI = totalCust ? chatT_r_(o.momentary_customer_interruptions / totalCust, 3) : null;
  o.customer_hours = chatT_r_(o.customer_hours, 1); o.outage_hours = chatT_r_(o.outage_hours, 1);
  return o;
}


/* =====================================================================================================================
 * 3. DATA TOOLS
 * Each returns a small table plus the `period` it covers. Claude sees the whole result.
 * Row limits are 30 for Claude; the spreadsheet and document tools pass `_max` to get up to 500 (chatT_run_ strips
 * `_max` from Claude's own calls, so only those tools can lift the limit).
 * ===================================================================================================================== */

/**
 * TOOL get_data_coverage
 * Answers: what data exists? First and last trip date, record count, division names, outage types and their counts.
 * Args: none. Claude is told to call it first when "this year" or "last month" depends on the data.
 */
function chatT_coverage_(D) {
  const types = {}; D.trips.forEach(x => { types[x.type || 'Unclassified'] = (types[x.type || 'Unclassified'] || 0) + 1; });
  return { first_trip_date: chatT_day_(D, D.minT), last_trip_date: chatT_day_(D, D.maxT), records: D.trips.length,
    divisions: D.divisions, outage_types: types, timezone: D.tz,
    note: 'Default period when none is given: the 90 days up to last_trip_date. Other sheets have their own tools: feeder_reliability (customers per feeder), feeder_list (feeder master list), relay_and_control (division trip sheets), outage_notifications (published notices).' };
}

/**
 * TOOL trip_summary
 * Answers: how many trips, sustained, momentary, planned, outage hours and customer interruptions in a period,
 *          optionally grouped by division, outage type, cause, month or substation.
 * Args: from, to, division, group_by (none | division | outage_type | cause | month | substation; default none).
 * Returns: rows sorted by trips (by month in date order), groups_total and groups_shown.
 */
function chatT_tripSummary_(D, a) {
  const w = chatT_window_(D, a), by = (a && a.group_by) || 'none';
  const keyOf = { none: () => 'All', division: x => x.div, outage_type: x => x.type || 'Unclassified', cause: x => x.cause || 'Not recorded',
    month: x => chatT_day_(D, x.t).slice(0, 7), substation: x => x.sub || 'Not recorded' }[by];
  if (!keyOf) throw new Error('group_by must be one of none, division, outage_type, cause, month, substation.');
  const g = {}; w.list.forEach(x => { const k = keyOf(x); (g[k] = g[k] || []).push(x); });
  let rows = Object.keys(g).map(k => { const c = chatT_calc_(g[k], 0, true); return { group: k, trips: c.trips, sustained: c.sustained, momentary: c.momentary, planned: c.planned, outage_hours: c.outage_hours, customer_interruptions: c.customer_interruptions }; });
  rows.sort(by === 'month' ? (p, q) => (p.group < q.group ? -1 : 1) : (p, q) => q.trips - p.trips);
  const total = rows.length; rows = rows.slice(0, a && a._max ? a._max : 30);   // _max: set by the spreadsheet tool only
  return { period: w.period, group_by: by, groups_total: total, groups_shown: rows.length, rows: rows };
}

/**
 * TOOL feeder_ranking
 * Answers: which feeders performed worst? Counts fault trips only (sustained fault + momentary).
 * Args: from, to, division, metric (trips | hours | customers; default trips), limit (default 10, max 30).
 * Returns: ranked rows with sustained/momentary split, outage hours, customer interruptions and the most common cause.
 */
function chatT_feederRanking_(D, a) {
  a = a || {}; const w = chatT_window_(D, a), metric = a.metric || 'trips', limit = Math.min(Math.max(+a.limit || 10, 1), a._max || 30);
  const g = {};
  w.list.filter(chatT_isFault_).forEach(x => {
    const k = x.div + '|' + chatT_norm_(x.fdr);
    const e = g[k] || (g[k] = { feeder: x.fdr, division: x.div, substation: x.sub, trips: 0, sustained: 0, momentary: 0, outage_hours: 0, customer_interruptions: 0, causes: {} });
    e.trips++; if (chatT_isMom_(x)) e.momentary++; else e.sustained++;
    if (x.dur !== null && !x.bad) e.outage_hours += x.dur; e.customer_interruptions += x.c;
    const c = x.cause || 'Not recorded'; e.causes[c] = (e.causes[c] || 0) + 1;
  });
  const key = { trips: 'trips', hours: 'outage_hours', customers: 'customer_interruptions' }[metric];
  if (!key) throw new Error('metric must be trips, hours or customers.');
  const rows = Object.keys(g).map(k => g[k]).sort((p, q) => q[key] - p[key] || q.trips - p.trips).slice(0, limit)
    .map((e, i) => ({ rank: i + 1, feeder: e.feeder, division: e.division, substation: e.substation, trips: e.trips, sustained: e.sustained, momentary: e.momentary,
      outage_hours: chatT_r_(e.outage_hours, 1), customer_interruptions: e.customer_interruptions, most_common_cause: chatT_top_(e.causes) }));
  return { period: w.period, ranked_by: metric, counts: 'fault trips (Sustained fault trip + Momentary outage)', feeders_with_faults: Object.keys(g).length, rows: rows };
}

/**
 * TOOL reliability
 * Answers: SAIFI, SAIDI (hours) and MAIFI for a period, overall or for one division.
 * Args: from, to, division, include_planned (count planned shutdowns in SAIFI/SAIDI; default true),
 *       by_division (also a row per division, sorted by SAIDI; only when no division is given).
 * Returns: overall figures with customers served, optional by_division table, and the definitions used.
 */
function chatT_reliability_(D, a) {
  a = a || {}; const w = chatT_window_(D, a), inc = a.include_planned !== false;
  const one = (div, list) => { const tc = chatT_custTotal_(D, div, w.end - 1), c = chatT_calc_(list, tc, inc); c.customers_served = tc || null; return c; };
  const out = { period: w.period, include_planned_in_SAIFI_SAIDI: inc, overall: one(w.div, w.list),
    definitions: 'SAIFI = customer interruptions / customers served; SAIDI = customer-hours / customers served (hours); MAIFI = momentary customer interruptions / customers served. Customers from the monthly table at the period end.' };
  if (a.by_division && !w.div) {
    out.by_division = D.divisions.map(d => { const c = one(d, w.list.filter(x => x.div === d)); return { division: d, trips: c.trips, SAIFI: c.SAIFI, SAIDI_hours: c.SAIDI_hours, MAIFI: c.MAIFI, customers_served: c.customers_served }; })
      .sort((p, q) => (q.SAIDI_hours || 0) - (p.SAIDI_hours || 0));
  }
  return out;
}

/**
 * TOOL repeat_faults
 * Answers: which feeders keep tripping? Flags feeders with at least min_trips fault trips inside any window_days.
 * Args: from, to, division, window_days (default 30), min_trips (default 3), limit (default 15, max 30).
 * Returns: the busiest window per flagged feeder (count and start date), total fault trips, last trip, most common cause.
 */
function chatT_repeatFaults_(D, a) {
  a = a || {}; const w = chatT_window_(D, a), days = +a.window_days || 30, min = +a.min_trips || 3, limit = Math.min(+a.limit || 15, a._max || 30), span = days * CHAT_DAY;
  const g = {};
  w.list.filter(chatT_isFault_).forEach(x => {
    const k = x.div + '|' + chatT_norm_(x.fdr), e = g[k] || (g[k] = { feeder: x.fdr, division: x.div, t: [], causes: {} });
    e.t.push(x.t); const c = x.cause || 'Not recorded'; e.causes[c] = (e.causes[c] || 0) + 1;
  });
  const rows = [];
  Object.keys(g).forEach(k => {
    const e = g[k]; e.t.sort((p, q) => p - q);
    let best = 0, bi = 0, j = 0;
    for (let i = 0; i < e.t.length; i++) { while (e.t[i] - e.t[j] > span) j++; if (i - j + 1 > best) { best = i - j + 1; bi = j; } }
    if (best >= min) rows.push({ feeder: e.feeder, division: e.division, most_trips_within_window: best, window_starting: chatT_day_(D, e.t[bi]), total_fault_trips: e.t.length, last_trip: chatT_day_(D, e.t[e.t.length - 1]), most_common_cause: chatT_top_(e.causes) });
  });
  rows.sort((p, q) => q.most_trips_within_window - p.most_trips_within_window || q.total_fault_trips - p.total_fault_trips);
  return { period: w.period, rule: min + ' or more fault trips within any ' + days + ' days', feeders_flagged: rows.length, rows: rows.slice(0, limit) };
}

/**
 * TOOL longest_outages
 * Answers: what were the longest outages? Leaves out planned shutdowns unless asked, and records with bad durations.
 * Args: from, to, division, include_planned (default false), limit (default 10, max 30).
 * Returns: one row per outage: trip ID, date, division, substation, feeder, type, cause, duration, customers affected.
 */
function chatT_longestOutages_(D, a) {
  a = a || {}; const w = chatT_window_(D, a), limit = Math.min(+a.limit || 10, a._max || 30);
  const rows = w.list.filter(x => (a.include_planned || !chatT_isPlanned_(x)) && x.dur !== null && !x.bad)
    .sort((p, q) => q.dur - p.dur).slice(0, limit)
    .map(x => ({ trip_id: x.id, date: chatT_day_(D, x.t), division: x.div, substation: x.sub, feeder: x.fdr, outage_type: x.type || 'Unclassified', cause: x.cause, duration_hours: chatT_r_(x.dur, 2), customers_affected: x.c }));
  return { period: w.period, include_planned: !!a.include_planned, rows: rows };
}

/**
 * TOOL search_trips
 * Answers: find specific trips. Matches the text against trip ID, feeder, substation and cause (ignoring case and spaces).
 * Args: text (required), from, to, division, limit (default 15, max 30).
 * Returns: total matches and the most recent matching trips.
 */
function chatT_searchTrips_(D, a) {
  a = a || {}; const w = chatT_window_(D, a), q = chatT_norm_(a.text), limit = Math.min(+a.limit || 15, 30);
  if (!q) throw new Error('text is required.');
  const hits = w.list.filter(x => [x.id, x.fdr, x.sub, x.cause].some(s => chatT_norm_(s).indexOf(q) >= 0));
  return { period: w.period, matches: hits.length, rows: hits.sort((p, q2) => q2.t - p.t).slice(0, limit).map(x => ({ trip_id: x.id, date: chatT_day_(D, x.t), division: x.div, substation: x.sub, feeder: x.fdr, outage_type: x.type || 'Unclassified', cause: x.cause, duration_hours: chatT_r_(x.dur, 2), customers_affected: x.c })) };
}

/**
 * TOOL check_categories
 * Auto-categorisation review. Returns trips with their Detail Remarks, recorded outage type and root cause, whether
 * that pair is in the official list (cause_impact), and the list itself. Claude then judges each remark: the category
 * fits, a different listed category fits better, or nothing listed fits (Claude proposes a new root cause).
 * This is the one tool that sends free text (the remarks) to Claude; remarks are cut to 300 characters.
 */
function chatT_checkCategories_(D, a) {
  a = a || {}; const src = chatT_catSource_(D), limit = Math.max(1, Math.min(+a.limit || 25, 40));
  const byType = {}, pair = {};
  src.list.forEach(r => { (byType[r[0]] = byType[r[0]] || []).push(r[1]); pair[chatT_norm_(r[0]) + '|' + chatT_norm_(r[1])] = 1; });
  const causeTypes = {}; src.list.forEach(r => { (causeTypes[chatT_norm_(r[1])] = causeTypes[chatT_norm_(r[1])] || []).push(r[0]); });
  let list;
  const ids = Array.isArray(a.trip_ids) ? a.trip_ids.map(s => String(s).trim()).filter(Boolean) : [];
  let period;
  if (ids.length) {
    const want = {}; ids.forEach(s => { want[s.toLowerCase()] = 1; });
    list = D.trips.filter(x => want[x.id.toLowerCase()]);
    period = { trip_ids: ids.length };
  } else {
    const w = chatT_window_(D, a); list = w.list; period = w.period;
    if (a.outage_type) { const t = chatT_norm_(a.outage_type); list = list.filter(x => chatT_norm_(x.type) === t); }
    if (a.cause) { const c = chatT_norm_(a.cause); list = list.filter(x => chatT_norm_(x.cause).indexOf(c) >= 0); }
  }
  const rows = list.map(x => {
    const remarks = String(src.remarks[x.id] || '').replace(/\s+/g, ' ').trim();
    const inList = !!pair[chatT_norm_(x.type) + '|' + chatT_norm_(x.cause)];
    const other = !inList && causeTypes[chatT_norm_(x.cause)] ? causeTypes[chatT_norm_(x.cause)] : null;
    return { x: x, remarks: remarks, inList: inList, other: other };
  }).filter(r => r.remarks.length >= 5);
  const notInList = rows.filter(r => !r.inList).length;
  const pool = a.only_not_in_list ? rows.filter(r => !r.inList) : rows;
  const pick = pool.slice().sort((p, q) => (p.inList - q.inList) || (q.x.t - p.x.t)).slice(0, limit);
  return {
    period: period,
    trips_found: list.length,
    with_remarks: rows.length,
    category_not_in_list: notInList,
    remarks_reviewed: pick.length,   // the only trips Claude can judge; trips_found is just the count in the period
    coverage: 'Remarks are included for ' + pick.length + ' of ' + list.length + ' trips found' + (a.only_not_in_list ? ' (only those whose category pair is not in the official list)' : '') + '. Conclusions apply only to these ' + pick.length + '.',
    official_categories: byType,
    records: pick.map(r => ({
      trip_id: r.x.id, date: chatT_day_(D, r.x.t), division: r.x.div, feeder: r.x.fdr,
      outage_type: r.x.type || '(blank)', root_cause: r.x.cause || '(blank)',
      category_in_list: r.inList, ...(r.other ? { root_cause_listed_under: r.other } : {}),
      remarks: r.remarks.length > 300 ? r.remarks.slice(0, 299) + '…' : r.remarks
    })),
    note: pool.length > pick.length ? 'Only ' + pick.length + ' of ' + pool.length + ' matching records are shown (not-in-list first, then newest). Narrow the period or division, or set only_not_in_list, to review the rest.' : undefined
  };
}

/** The official list and the remarks text. Tests can pass D.catList ([[type, cause], …]) and D.remarks ({tripId: text}). */
function chatT_catSource_(D) {
  if (D.catList && D.remarks) return { list: D.catList, remarks: D.remarks };
  if (D._catSrc) return D._catSrc;
  const ids = CHAT_SHEETS[CHAT_ENV];
  const cs = SpreadsheetApp.openById(ids.causes).getSheetByName(CHAT_CAUSE_TAB);
  const list = cs.getRange(2, 1, Math.max(cs.getLastRow() - 1, 1), 2).getValues()
    .filter(r => String(r[0]).trim() && String(r[1]).trim()).map(r => [String(r[0]).trim(), String(r[1]).trim()]);
  const ws = SpreadsheetApp.openById(ids.overall).getSheetByName(CHAT_OVERALL_TAB), n = ws.getLastRow() - 1;
  const remarks = {};
  if (n > 0) {
    const idCol = ws.getRange(2, 1, n, 1).getValues(), remCol = ws.getRange(2, 13, n, 1).getValues();   // A: trip ID, M: Elaborate the cause
    for (let i = 0; i < n; i++) { const id = String(idCol[i][0]).trim(); if (id && remCol[i][0] !== '') remarks[id] = String(remCol[i][0]); }
  }
  D._catSrc = { list: list, remarks: remarks };
  return D._catSrc;
}


/* =====================================================================================================================
 * 3b. TOOLS FOR THE OTHER SHEETS
 * Each sheet is opened only when its tool is called, then cached for CHAT_CACHE_MINUTES (chatS_cached_).
 *   feeder_reliability    MonthlyFeederCustomerServed (customers per feeder) + Overall trips -> SAIFI/SAIDI/MAIFI per feeder
 *   feeder_list           Feeder and Tripping point Data: substations, feeders, tripping points, connected customers
 *   relay_and_control     each division's trip sheet (Both tab, IDs from DivDatabaseID): relay indication, fault control
 *   outage_notifications  Notification Database: published outage notices
 * Tests can pass the raw rows instead: D.feederCust, D.feederMaster, D.divTrips {division: rows}, D.notices.
 * ===================================================================================================================== */

/** MonthlyFeederCustomerServed -> { 'division|feeder': {div, feeder, m: [[monthMs, customers], …]} }. */
function chatS_feederCust_(D) {
  if (D._fcust) return D._fcust;
  const raw = D.feederCust || chatS_cached_('fcust', () => {
    const sh = chatS_open_('customers').getSheetByName(CHAT_FEEDER_CUST_TAB);
    if (!sh) throw new Error('Tab "' + CHAT_FEEDER_CUST_TAB + '" not found in the customer sheet.');
    const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 5).getValues() : [];   // A period, B feeder ID, C division, D feeder, E customers
    return v.map(r => [String(r[2]).trim(), String(r[3]).trim(), chatT_toMs_(r[0]), Number(r[4]) || 0]).filter(r => r[0] && r[1] && r[2] && r[3] > 0);
  });
  const g = {};
  raw.forEach(r => { const k = r[0] + '|' + chatT_norm_(r[1]); (g[k] = g[k] || { div: r[0], feeder: r[1], m: [] }).m.push([r[2], r[3]]); });
  Object.keys(g).forEach(k => g[k].m.sort((p, q) => p[0] - q[0]));
  return (D._fcust = g);
}

/**
 * TOOL feeder_reliability
 * Answers: SAIFI, SAIDI and MAIFI per feeder, using the customers on each feeder (not the division total).
 * Args: from, to, division, feeder (part of a name), sort_by (SAIDI | SAIFI | MAIFI | trips; default SAIDI),
 *       include_planned (default true), limit (default 15, max 30).
 * Returns: ranked feeders with customers, trips and indices; feeders without trips; trips that matched no feeder.
 */
function chatS_feederReliability_(D, a) {
  a = a || {};
  const w = chatT_window_(D, a), inc = a.include_planned !== false, fc = chatS_feederCust_(D);
  const sortKey = { SAIDI: 'SAIDI_hours', SAIFI: 'SAIFI', MAIFI: 'MAIFI', trips: 'trips' }[a.sort_by || 'SAIDI'];
  if (!sortKey) throw new Error('sort_by must be SAIDI, SAIFI, MAIFI or trips.');
  const limit = Math.min(Math.max(+a.limit || 15, 1), a._max || 30), q = chatT_norm_(a.feeder);
  const byKey = {}, missed = {}; let unmatched = 0;
  w.list.forEach(x => {
    const k = x.div + '|' + chatT_norm_(x.fdr);
    if (fc[k]) (byKey[k] = byKey[k] || []).push(x); else { unmatched++; missed[x.div + ': ' + x.fdr] = 1; }
  });
  const rows = []; let old = 0, latest = 0;
  Object.keys(fc).forEach(k => {
    const e = fc[k];
    if ((w.div && e.div !== w.div) || (q && chatT_norm_(e.feeder).indexOf(q) < 0)) return;
    let p = e.m[0]; for (let i = 0; i < e.m.length; i++) { if (e.m[i][0] <= w.end - 1) p = e.m[i]; else break; }
    if (p[0] < w.end - 62 * CHAT_DAY) old++; if (p[0] > latest) latest = p[0];
    const list = byKey[k] || [], c = chatT_calc_(list, p[1], inc);
    const row = { feeder: e.feeder, division: e.div, customers_on_feeder: p[1], customers_month: chatT_day_(D, p[0]).slice(0, 7), trips: c.trips, sustained: c.sustained,
      momentary: c.momentary, outage_hours: c.outage_hours, SAIFI: c.SAIFI, SAIDI_hours: c.SAIDI_hours, MAIFI: c.MAIFI };
    // A trip that affected far more customers than the feeder has means the feeder's customer figure is wrong, and its indices are inflated.
    const most = list.reduce((m, x) => Math.max(m, x.c), 0);
    if (most > p[1] * 1.5) { row.customer_figure_suspect = true; row.most_customers_in_one_trip = most; }
    rows.push(row);
  });
  if (q && !rows.length) throw new Error('No feeder in the feeder customer table matches "' + a.feeder + '"' + (w.div ? ' in ' + w.div : '') + '.');
  rows.sort((p, r) => (r[sortKey] || 0) - (p[sortKey] || 0) || r.trips - p.trips);
  const notes = [];
  if (old) notes.push(old + ' feeders use a customer figure more than 2 months older than the period end (latest month in the table: ' + chatT_day_(D, latest).slice(0, 7) + ').');
  if (unmatched) notes.push(unmatched + ' trips in the period are on feeders not in the feeder customer table, so they are left out.');
  const sus = rows.filter(r => r.customer_figure_suspect).length;
  if (sus) notes.push(sus + ' feeders are marked customer_figure_suspect: a single trip affected more customers than the table gives the feeder, so their SAIFI/SAIDI are inflated. Mention this when they appear, and do not present them as the worst feeders without that warning.');
  return { period: w.period, include_planned_in_SAIFI_SAIDI: inc, sorted_by: a.sort_by || 'SAIDI', feeders_total: rows.length,
    feeders_without_trips: rows.filter(r => !r.trips).length, rows: rows.slice(0, limit),
    trips_not_matched_to_a_feeder: unmatched, unmatched_examples: Object.keys(missed).slice(0, 5), notes: notes,
    definitions: 'Per feeder: SAIFI = customer interruptions / customers on the feeder; SAIDI = customer-hours / customers on the feeder; MAIFI = momentary customer interruptions / customers on the feeder. Customers from MonthlyFeederCustomerServed, latest month on or before the period end.' };
}

/** Feeder and Tripping point Data, every division tab -> rows [division, substation, feeder, control switch, kind, customers]. */
function chatS_feederMaster_(D) {
  if (D._fmaster) return D._fmaster;
  return (D._fmaster = D.feederMaster || chatS_cached_('fmaster', () => {
    const out = [];
    chatS_open_('feeders').getSheets().forEach(sh => {
      const div = String(sh.getName()).trim(); if (CHAT_DIVISIONS.indexOf(div) < 0) return;   // skips Dzongkhag, FC, TPC and other helper tabs
      const n = sh.getLastRow() - 1; if (n < 1) return;
      sh.getRange(2, 1, n, 6).getValues().forEach(r => {   // A division, B substation, C feeder, D control switch, E "Feeder?" (Yes = the feeder row), F customers
        const fdr = String(r[2]).trim(); if (fdr) out.push([div, String(r[1]).trim(), fdr, String(r[3]).trim(), String(r[4]).trim(), Number(r[5]) || 0]);
      });
    });
    return out;
  }));
}

/**
 * TOOL feeder_list
 * Answers: what feeders and substations does a division have, customers on a feeder, tripping points under it,
 *          and (with with_trips / only_without_trips) which feeders had no trips in a period.
 * Args: division, substation, feeder (parts of names), with_trips, only_without_trips, from, to, limit (default 30, max 30).
 * Returns: feeder rows, totals, and a per-division summary when no division is given.
 */
function chatS_feederList_(D, a) {
  a = a || {};
  const div = chatT_division_(D, a.division), sq = chatT_norm_(a.substation), fq = chatT_norm_(a.feeder), fd = {};
  chatS_feederMaster_(D).forEach(r => {
    if (div && r[0] !== div) return;
    const k = r[0] + '|' + chatT_norm_(r[2]);
    const e = fd[k] || (fd[k] = { division: r[0], substation: r[1], feeder: r[2], connected_customers: null, tripping_points: 0 });
    if (/^yes$/i.test(r[4])) e.connected_customers = r[5];
    else if (r[3] && chatT_norm_(r[3]) !== chatT_norm_(r[2])) e.tripping_points++;
  });
  let list = Object.keys(fd).map(k => fd[k]).filter(e => (!sq || chatT_norm_(e.substation).indexOf(sq) >= 0) && (!fq || chatT_norm_(e.feeder).indexOf(fq) >= 0));
  let period = null;
  if (a.with_trips || a.only_without_trips) {
    const w = chatT_window_(D, Object.assign({}, a, { division: div || '' })), n = {};
    period = w.period;
    w.list.forEach(x => { const k = x.div + '|' + chatT_norm_(x.fdr); n[k] = (n[k] || 0) + 1; });
    list.forEach(e => { e.trips = n[e.division + '|' + chatT_norm_(e.feeder)] || 0; });
    if (a.only_without_trips) list = list.filter(e => !e.trips);
  }
  list.sort((p, q) => (p.division + p.substation + p.feeder < q.division + q.substation + q.feeder ? -1 : 1));
  const out = { division: div || 'All divisions', period: period, feeders_total: list.length,
    substations_total: Object.keys(list.reduce((o, e) => { o[e.division + '|' + e.substation] = 1; return o; }, {})).length,
    rows: list.slice(0, Math.min(Math.max(+a.limit || 30, 1), a._max || 30)),
    note: 'From the feeder master list (Feeder and Tripping point Data). connected_customers is the figure on the feeder row; tripping_points counts the control switches listed under the feeder.' + (period ? ' trips counts every outage type in the period.' : '') };
  if (!div) {
    const s = {};
    list.forEach(e => { const x = s[e.division] || (s[e.division] = { division: e.division, substations: {}, feeders: 0, tripping_points: 0, connected_customers: 0 });
      x.substations[e.substation] = 1; x.feeders++; x.tripping_points += e.tripping_points; x.connected_customers += e.connected_customers || 0; });
    out.by_division = Object.keys(s).sort().map(k => Object.assign({}, s[k], { substations: Object.keys(s[k].substations).length }));
  }
  return out;
}

/** DivDatabaseID tab of the overall sheet -> { division: {id, tab} }. The same list the database download page uses. */
function chatS_divIds_() {
  return chatS_cached_('divids', () => {
    const sh = chatS_open_('overall').getSheetByName(CHAT_DIVDB_TAB);
    if (!sh) throw new Error('Tab "' + CHAT_DIVDB_TAB + '" not found in the overall sheet.');
    const out = {};
    sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 3).getValues().forEach(r => {
      const div = chatT_divOf_(r[0]), id = String(r[1]).trim();
      if (div && /^[\w-]{25,}$/.test(id)) out[div] = { id: id, tab: String(r[2]).split('!')[0].trim() || CHAT_DIV_TRIP_TAB };
    });
    return out;
  });
}
/** One division's trip sheet -> rows [id, tripMs, substation, feeder, outage type, cause, relay, fault control, confirmation, customers]. */
function chatS_divTrips_(D, div) {
  D._dtrips = D._dtrips || {};
  if (D._dtrips[div]) return D._dtrips[div];
  if (D.divTrips) return (D._dtrips[div] = D.divTrips[div] || []);
  const ref = chatS_divIds_()[div];
  if (!ref) throw new Error('no trip sheet listed in ' + CHAT_DIVDB_TAB);
  return (D._dtrips[div] = chatS_cached_('div_' + chatT_norm_(div), () => {
    const sh = SpreadsheetApp.openById(ref.id).getSheetByName(ref.tab);
    if (!sh) throw new Error('tab "' + ref.tab + '" not found');
    const n = sh.getLastRow(), out = [];
    if (n < 2) return out;
    // Columns: A ID, D substation, E feeder, G relay indication, H trip time, K customers, V outage type, W root cause, AF fault control, AH confirmation.
    sh.getRange(1, 1, n, 34).getValues().forEach(r => {
      const t = chatT_toMs_(r[7]); if (!t) return;   // header rows have no trip time
      out.push([String(r[0]).trim(), t, String(r[3]).trim(), String(r[4]).trim(), String(r[21]).trim(), String(r[22]).trim(), String(r[6]).trim(), String(r[31]).trim(), String(r[33]).trim(), Number(r[10]) || 0]);
    });
    return out;
  }));
}

/**
 * TOOL relay_and_control
 * Answers: how many trips were earth fault vs over current (relay indication), how many were under or out of ESD
 *          control, by division, feeder, substation, outage type or month. These two fields are only in the division sheets.
 * Args: from, to, division (only that division's sheet is opened; all 19 otherwise), feeder, group_by
 *       (division | feeder | substation | relay | fault_control | outage_type | month), outage_type ('fault' = sustained
 *       fault + momentary, the default; 'all'; or one type), limit (default 15, max 30).
 * Returns: rows with relay and control counts, totals, how complete the two fields are, ESD records not yet confirmed.
 */
function chatS_relayControl_(D, a) {
  a = a || {};
  const div = chatT_division_(D, a.division), by = a.group_by || (div ? 'feeder' : 'division');
  const keyOf = { division: r => r.div, feeder: r => r.fdr || 'Not recorded', substation: r => r.sub || 'Not recorded', relay: r => r.relay,
    fault_control: r => r.ctl, outage_type: r => r.type || 'Unclassified', month: r => chatT_day_(D, r.t).slice(0, 7) }[by];
  if (!keyOf) throw new Error('group_by must be one of division, feeder, substation, relay, fault_control, outage_type, month.');
  const read = [], failed = [], all = []; let maxT = 0;
  (div ? [div] : CHAT_DIVISIONS).forEach(d => {
    try {
      chatS_divTrips_(D, d).forEach(r => {
        all.push({ id: r[0], t: r[1], div: d, sub: r[2], fdr: r[3], type: r[4],
          relay: /earth/i.test(r[6]) ? 'Earth fault' : /over\s*current/i.test(r[6]) ? 'Over current' : /shut/i.test(r[6]) ? 'NA-Shutdown' : 'NA or blank',
          ctl: /under/i.test(r[7]) ? 'Under ESD control' : /out\s*of/i.test(r[7]) ? 'Out of ESD control' : 'Not recorded', conf: r[8], c: r[9] });
        if (r[1] > maxT) maxT = r[1];
      });
      read.push(d);
    } catch (e) { failed.push(d + ': ' + String(e && e.message || e)); }
  });
  if (!read.length) throw new Error('Could not read any division trip sheet. ' + failed.join('; '));
  const w = chatS_window_(D, a, maxT, 90), ot = a.outage_type || 'fault', q = chatT_norm_(a.feeder);
  const typeOk = ot === 'all' ? () => true : ot === 'fault' ? r => r.type === CHAT_T.FAULT || r.type === CHAT_T.MOM : r => chatT_norm_(r.type) === chatT_norm_(ot);
  const inWin = all.filter(r => r.t >= w.start && r.t < w.end);
  const list = inWin.filter(r => typeOk(r) && (!q || chatT_norm_(r.fdr).indexOf(q) >= 0));
  const blank = () => ({ trips: 0, earth_fault: 0, over_current: 0, relay_na_shutdown: 0, relay_na_or_blank: 0, under_esd_control: 0, out_of_esd_control: 0, control_not_recorded: 0, customers_affected: 0 });
  const add = (e, r) => { e.trips++; e.customers_affected += r.c;
    e[{ 'Earth fault': 'earth_fault', 'Over current': 'over_current', 'NA-Shutdown': 'relay_na_shutdown', 'NA or blank': 'relay_na_or_blank' }[r.relay]]++;
    e[{ 'Under ESD control': 'under_esd_control', 'Out of ESD control': 'out_of_esd_control', 'Not recorded': 'control_not_recorded' }[r.ctl]]++; };
  const g = {}, tot = blank();
  list.forEach(r => { const k = keyOf(r); const e = g[k] || (g[k] = Object.assign({ group: k }, (by === 'feeder' || by === 'substation') && !div ? { division: r.div } : {}, blank())); add(e, r); add(tot, r); });
  let rows = Object.keys(g).map(k => g[k]);
  rows.sort(by === 'month' ? (p, r) => (p.group < r.group ? -1 : 1) : (p, r) => r.trips - p.trips);
  const total = rows.length; rows = rows.slice(0, Math.min(Math.max(+a.limit || 15, 1), a._max || 30));
  const pct = (n) => (tot.trips ? Math.round(100 * n / tot.trips) : null);
  return { period: { from: chatT_day_(D, w.start), to: chatT_day_(D, w.end - 1), division: div || 'All divisions' },
    outage_types: ot === 'fault' ? 'fault trips (Sustained fault trip + Momentary outage)' : ot, group_by: by, groups_total: total, groups_shown: rows.length, rows: rows, totals: tot,
    relay_recorded_percent: pct(tot.earth_fault + tot.over_current), fault_control_recorded_percent: pct(tot.under_esd_control + tot.out_of_esd_control),
    esd_records_not_confirmed: inWin.filter(r => /\/ESD\//i.test(r.id) && !/^yes$/i.test(r.conf)).length,
    divisions_read: read.length, divisions_failed: failed,
    note: 'Read from each division\'s trip sheet (relay indication and fault control are not in the Overall database). NA-Shutdown is the relay value for shutdowns; on fault trips it usually means the relay was not recorded.' };
}

/** NotificationDB -> rows [ref no, published at, office, type, fromDayMs, toDayMs, from time, to time, area, reason, published, display status, cancel remarks]. */
function chatS_notices_(D) {
  if (D._notices) return D._notices;
  return (D._notices = D.notices || chatS_cached_('notices', () => {
    const sh = chatS_open_('notices').getSheetByName(CHAT_NOTICE_TAB);
    if (!sh) throw new Error('Tab "' + CHAT_NOTICE_TAB + '" not found in the notices sheet.');
    const n = sh.getLastRow() - 1, out = [];
    if (n < 1) return out;
    const rg = sh.getRange(2, 1, n, 16), v = rg.getValues(), dv = rg.getDisplayValues();   // display values keep times as shown, e.g. "8:00 AM"
    v.forEach((r, i) => {
      const from = chatT_toMs_(r[4]); if (!from || !String(r[2]).trim()) return;
      out.push([String(r[0]).trim(), dv[i][1], String(r[2]).trim(), String(r[3]).trim(), from, chatT_toMs_(r[5]) || from, dv[i][6], dv[i][7],
        String(r[8]).trim(), String(r[9]).trim(), String(r[12]).trim(), String(r[14]).trim(), String(r[15]).trim()]);
    });
    return out;
  }));
}

/**
 * TOOL outage_notifications
 * Answers: which outages were notified to the public (planned and other), for a period, division or text.
 * Args: from, to (notices whose outage dates overlap; default 30 days back to 30 days ahead of today), division,
 *       outage_type (e.g. Planned), text (in office, area or reason), include_cancelled (default false), limit (default 20, max 30).
 * Returns: counts by type and division, and the notices in date order.
 */
function chatS_notifications_(D, a) {
  a = a || {};
  const w = chatS_window_(D, a, Date.now() + 30 * CHAT_DAY, 60), div = chatT_division_(D, a.division), q = chatT_norm_(a.text), ot = chatT_norm_(a.outage_type);
  let cancelled = 0;
  const list = chatS_notices_(D).filter(r => {
    if (!(r[5] + CHAT_DAY > w.start && r[4] < w.end)) return false;   // notice dates overlap the window
    if (div && chatT_divOf_(r[2]) !== div) return false;
    if (ot && chatT_norm_(r[3]).indexOf(ot) < 0) return false;
    if (q && ![r[2], r[8], r[9]].some(s => chatT_norm_(s).indexOf(q) >= 0)) return false;
    if (r[12] && !a.include_cancelled) { cancelled++; return false; }
    return true;
  }).sort((p, r) => p[4] - r[4]);
  const count = f => list.reduce((o, r) => { const k = f(r); o[k] = (o[k] || 0) + 1; return o; }, {});
  const limit = Math.min(Math.max(+a.limit || 20, 1), a._max || 30);
  return { period: { from: chatT_day_(D, w.start), to: chatT_day_(D, w.end - 1), division: div || 'All divisions' },
    notices_total: list.length, cancelled_left_out: cancelled,
    by_outage_type: count(r => r[3] || 'Not recorded'), by_division: count(r => chatT_divOf_(r[2]) || r[2]),
    rows: list.slice(0, limit).map(r => ({ reference_no: r[0], office: r[2], division: chatT_divOf_(r[2]) || '', outage_type: r[3],
      from: chatT_day_(D, r[4]) + (r[6] ? ' ' + r[6] : ''), to: chatT_day_(D, r[5]) + (r[7] ? ' ' + r[7] : ''),
      affected_area: chatX_short_(r[8].replace(/\s+/g, ' '), 150), reason: chatX_short_(r[9].replace(/\s+/g, ' '), 150),
      published_at: r[1], cancelled: !!r[12] })),
    note: 'Published outage notices from the Notification Database. These are notified dates and times, not recorded trips.' };
}


/* =====================================================================================================================
 * 4. ANALYSIS TOOLS
 * Claude never supplies numbers to these tools. It names a source (a monthly series or one of the data tools) and its
 * arguments; the code here computes every figure. Charts and files go to the page; Claude gets a short summary.
 * ===================================================================================================================== */

/* ---------- 4a. Monthly series (used by forecast, chart and spreadsheet) ---------- */

/** Metrics that can be computed per month, with their label and decimal places. */
const CHATX_METRICS = {
  trips:                  { label: 'All trips',                       dp: 0 },
  fault_trips:            { label: 'Fault trips (sustained fault + momentary)', dp: 0 },
  sustained_trips:        { label: 'Sustained trips',                 dp: 0 },
  momentary_trips:        { label: 'Momentary trips',                 dp: 0 },
  planned_shutdowns:      { label: 'Planned shutdowns',               dp: 0 },
  outage_hours:           { label: 'Outage hours (sustained)',        dp: 1 },
  customer_interruptions: { label: 'Customer interruptions',          dp: 0 },
  SAIFI:                  { label: 'SAIFI (per month)',               dp: 3, perCustomer: true },
  SAIDI_hours:            { label: 'SAIDI in hours (per month)',      dp: 3, perCustomer: true }
};

function chatX_addMonths_(ym, n) {
  let y = +ym.slice(0, 4), m = +ym.slice(5, 7) - 1 + n;
  y += Math.floor(m / 12); m = ((m % 12) + 12) % 12;
  return y + '-' + String(m + 1).padStart(2, '0');
}
function chatX_month_(D, ms) { return chatT_day_(D, ms).slice(0, 7); }
function chatX_monthEnd_(D, ym) { return chatT_parseDay_(D, chatX_addMonths_(ym, 1) + '-01') - 1; }
function chatX_monthsBetween_(a, b) { const out = []; for (let m = a; m <= b; m = chatX_addMonths_(m, 1)) out.push(m); return out; }
function chatX_mean_(a) { return a.length ? a.reduce((s, v) => s + v, 0) / a.length : 0; }
function chatX_median_(a) { const s = a.slice().sort((p, q) => p - q), i = Math.floor(s.length / 2); return s.length ? (s.length % 2 ? s[i] : (s[i - 1] + s[i]) / 2) : 0; }

/** Which months of the whole database are usable: drops sparse leading months and the unfinished last month,
 *  and flags months with far fewer records than usual (likely data-entry gaps). Same for every series. */
function chatX_dbMonths_(D) {
  const counts = {};
  D.trips.forEach(x => { const k = chatX_month_(D, x.t); counts[k] = (counts[k] || 0) + 1; });
  const all = chatX_monthsBetween_(chatX_month_(D, D.minT), chatX_month_(D, D.maxT));
  const med = chatX_median_(all.map(m => counts[m] || 0).filter(v => v > 0));
  let first = all.findIndex(m => (counts[m] || 0) >= 0.2 * med);
  if (first < 0) first = 0;
  let last = all.length - 1;
  const lastDay = chatT_day_(D, D.maxT), lastYm = all[last];
  const partial = lastDay < chatT_day_(D, chatX_monthEnd_(D, lastYm) - 2 * CHAT_DAY) ? lastYm : null;
  if (partial) last--;
  const months = all.slice(first, last + 1);
  const gaps = months.filter(m => (counts[m] || 0) < 0.25 * med);
  return { months: months, partial: partial, partialUpTo: partial ? lastDay : null, dropped: all.slice(0, first), gaps: gaps, counts: counts };
}

/** Finds one feeder from free text (within a division if given). Throws if none or several match. */
function chatX_feeder_(D, text, div) {
  const q = chatT_norm_(text); if (!q) return null;
  const hits = {};
  D.trips.forEach(x => { if ((!div || x.div === div) && chatT_norm_(x.fdr).indexOf(q) >= 0) hits[x.div + '|' + chatT_norm_(x.fdr)] = { feeder: x.fdr, division: x.div }; });
  const keys = Object.keys(hits);
  if (!keys.length) throw new Error('No feeder matches "' + text + '"' + (div ? ' in ' + div : '') + '. Use search_trips to find the exact name.');
  if (keys.length > 1) throw new Error('"' + text + '" matches ' + keys.length + ' feeders: ' + keys.slice(0, 8).map(k => hits[k].feeder + ' (' + hits[k].division + ')').join('; ') + (keys.length > 8 ? '…' : '') + '. Be more specific.');
  return Object.assign({ key: keys[0] }, hits[keys[0]]);
}

/** Monthly values of one metric for all divisions, one division or one feeder. */
function chatX_series_(D, metric, div, feeder, months) {
  const byMonth = {};
  D.trips.forEach(x => {
    if (div && x.div !== div) return;
    if (feeder && x.div + '|' + chatT_norm_(x.fdr) !== feeder.key) return;
    const k = chatX_month_(D, x.t); (byMonth[k] = byMonth[k] || []).push(x);
  });
  return months.map(m => {
    const list = byMonth[m] || [];
    if (metric === 'trips') return list.length;
    if (metric === 'fault_trips') return list.filter(chatT_isFault_).length;
    if (metric === 'planned_shutdowns') return list.filter(chatT_isPlanned_).length;
    const tc = CHATX_METRICS[metric].perCustomer ? chatT_custTotal_(D, div, chatX_monthEnd_(D, m)) : 0;
    const c = chatT_calc_(list, tc, true);
    return { sustained_trips: c.sustained, momentary_trips: c.momentary, outage_hours: c.outage_hours, customer_interruptions: c.customer_interruptions,
      SAIFI: tc ? c.customer_interruptions / tc : null, SAIDI_hours: tc ? (c.customer_hours / tc) : null }[metric];
  });
}

/* ---------- 4b. Forecasting ---------- */

/** Forecasting methods: each takes the monthly history y and a horizon H, and returns H values. */
const CHATX_METHODS = {
  recent_average: { label: 'Average of the last 3 months (flat)', minLen: 3,
    run: (y, H) => { const v = chatX_mean_(y.slice(-3)); return Array(H).fill(v); } },
  damped_trend: { label: 'Damped trend (Holt)', minLen: 6,
    run: (y, H) => {
      let best = null;
      [0.1, 0.2, 0.3, 0.5, 0.7, 0.9].forEach(a => [0.05, 0.1, 0.2, 0.3].forEach(b => [0.8, 0.9, 0.98].forEach(phi => {
        let l = y[0], t = y[1] - y[0], sse = 0;
        for (let i = 1; i < y.length; i++) { const f = l + phi * t; sse += (y[i] - f) * (y[i] - f); const l2 = a * y[i] + (1 - a) * f; t = b * (l2 - l) + (1 - b) * phi * t; l = l2; }
        if (!best || sse < best.sse) best = { sse: sse, l: l, t: t, phi: phi };
      })));
      const out = []; let s = 0;
      for (let h = 1; h <= H; h++) { s += Math.pow(best.phi, h); out.push(best.l + s * best.t); }
      return out;
    } },
  seasonal_last_year: { label: 'Same month last year, scaled by the recent trend', minLen: 15,
    run: (y, H) => {
      const n = y.length, recent = y.slice(n - 3).reduce((s, v) => s + v, 0), before = y.slice(n - 15, n - 12).reduce((s, v) => s + v, 0);
      const r = before > 0 ? Math.min(2, Math.max(0.5, recent / before)) : 1;
      const out = []; for (let h = 1; h <= H; h++) out.push(y[n - 12 + ((h - 1) % 12)] * r);
      return out;
    } },
  holt_winters: { label: 'Seasonal trend (Holt-Winters, additive)', minLen: 24,
    run: (y, H) => {
      const n = y.length; let best = null;
      [0.1, 0.3, 0.5].forEach(a => [0.02, 0.1].forEach(b => [0.1, 0.3, 0.5].forEach(g => {
        let l = chatX_mean_(y.slice(0, 12)), t = (chatX_mean_(y.slice(12, 24)) - l) / 12; const s = y.slice(0, 12).map(v => v - l); let sse = 0;
        for (let i = 12; i < n; i++) {
          const f = l + t + s[i % 12]; sse += (y[i] - f) * (y[i] - f);
          const l2 = a * (y[i] - s[i % 12]) + (1 - a) * (l + t); t = b * (l2 - l) + (1 - b) * t; s[i % 12] = g * (y[i] - l2) + (1 - g) * s[i % 12]; l = l2;
        }
        if (!best || sse < best.sse) best = { sse: sse, l: l, t: t, s: s.slice() };
      })));
      const out = []; for (let h = 1; h <= H; h++) out.push(best.l + h * best.t + best.s[(n + h - 1) % 12]);
      return out;
    } }
};

/** Rolling-origin backtest: refit on the history up to each of the last k months and compare with what happened. */
function chatX_backtest_(y, H, method) {
  const k = Math.min(6, y.length - method.minLen), errs = []; let actualSum = 0;
  if (k < 2) return null;
  for (let o = y.length - k; o < y.length; o++) {
    const f = method.run(y.slice(0, o), Math.min(H, y.length - o));
    f.forEach((v, h) => { errs.push(Math.max(0, v) - y[o + h]); actualSum += y[o + h]; });
  }
  return { mae: chatX_mean_(errs.map(Math.abs)), rmse: Math.sqrt(chatX_mean_(errs.map(e => e * e))), wape: actualSum > 0 ? errs.reduce((t, e) => t + Math.abs(e), 0) / actualSum : null, tests: errs.length };   // wape: total miss / total actual
}

/**
 * TOOL forecast
 * Answers: what will a monthly figure be over the next 1-12 months? For all divisions, one division or one feeder.
 * Args: metric (see CHATX_METRICS; default trips), division, feeder, horizon_months (1-12; default 6),
 *       history_from (YYYY-MM), keep_all_months (use likely data-gap months as recorded; default false).
 * How: uses complete months only, smooths likely data gaps, backtests every method that has enough history on the
 *      last 6 months and keeps the one with the smallest average miss.
 * Returns: monthly forecast with an 80% range, the method, its typical error, methods compared, up to 24 months of
 *          history and notes. Claude sees the whole result and is told to report the range and the error.
 */
function chatX_forecast_(D, a) {
  a = a || {};
  const metric = a.metric || 'trips', spec = CHATX_METRICS[metric];
  if (!spec) throw new Error('metric must be one of ' + Object.keys(CHATX_METRICS).join(', ') + '.');
  const H = Math.min(Math.max(+a.horizon_months || 6, 1), 12);
  const div = chatT_division_(D, a.division);
  const feeder = a.feeder ? chatX_feeder_(D, a.feeder, div) : null;
  if (feeder && spec.perCustomer) throw new Error('SAIFI and SAIDI need customer numbers, which exist per division, not per feeder. Use a trip or hours metric for a feeder.');
  if (spec.perCustomer && !Object.keys(D.cust).length) throw new Error('No customer numbers available for SAIFI/SAIDI.');

  const db = chatX_dbMonths_(D);
  let months = db.months;
  if (a.history_from) {
    if (!/^\d{4}-\d{2}$/.test(String(a.history_from))) throw new Error('history_from must be YYYY-MM.');
    months = months.filter(m => m >= a.history_from);
  }
  if (months.length < 6) throw new Error('Not enough complete months to forecast (' + months.length + '; need at least 6).');
  const actual = chatX_series_(D, metric, div, feeder, months);
  if (actual.some(v => v == null)) throw new Error('Customer numbers are missing for some months, so ' + metric + ' cannot be computed.');

  // Months that look like data-entry gaps are replaced by the average of their neighbours for fitting (unless keep_all_months).
  const gapSet = a.keep_all_months ? {} : db.gaps.reduce((o, m) => (o[m] = 1, o), {});
  const y = actual.slice();
  months.forEach((m, i) => {
    if (!gapSet[m]) return;
    let p = i - 1; while (p >= 0 && gapSet[months[p]]) p--;
    let q = i + 1; while (q < months.length && gapSet[months[q]]) q++;
    const nb = [p >= 0 ? actual[p] : null, q < months.length ? actual[q] : null].filter(v => v != null);
    if (nb.length) y[i] = chatX_mean_(nb);
  });

  // Pick the method with the smallest backtest error.
  const tried = [];
  Object.keys(CHATX_METHODS).forEach(k => {
    const m = CHATX_METHODS[k]; if (y.length < m.minLen) return;
    const bt = chatX_backtest_(y, H, m); if (bt) tried.push({ key: k, label: m.label, bt: bt });
  });
  if (!tried.length) throw new Error('Not enough history to test any forecasting method.');
  tried.sort((p, q) => p.bt.mae - q.bt.mae);
  const best = tried[0], raw = CHATX_METHODS[best.key].run(y, H);
  const z = 1.2816;   // 80% band, assuming roughly normal errors; it widens with the horizon
  const r = v => chatT_r_(Math.max(0, v), spec.dp);
  const last = months[months.length - 1];
  const forecast = raw.map((v, i) => {
    const w = z * best.bt.rmse * Math.sqrt(1 + 0.15 * i);
    return { month: chatX_addMonths_(last, i + 1), forecast: r(v), low_80: r(v - w), high_80: r(v + w) };
  });

  const notes = [];
  if (db.partial) notes.push(db.partial + ' is not finished in the data (records up to ' + db.partialUpTo + '), so it is not used; the forecast starts from it.');
  if (db.dropped.length) notes.push('Months before ' + months[0] + ' have very few records and are not used.');
  const usedGaps = months.filter(m => gapSet[m]);
  if (usedGaps.length) notes.push('Possible data gaps (far fewer records than usual in the whole database): ' + usedGaps.join(', ') + '. Their values were replaced by the neighbouring months for fitting. Set keep_all_months to use them as recorded.');
  if (months.length < 24) notes.push('Only ' + months.length + ' months of history: seasonal patterns are estimated from about ' + Math.floor(months.length / 12) + ' year(s), so treat the range as approximate.');
  notes.push('A statistical projection from past monthly figures only. It does not know about weather, new lines, maintenance plans or data-entry changes.');
  if (best.bt.wape == null || best.bt.wape > 0.5) notes.push('Low reliability: in testing the forecast missed by ' + (best.bt.wape == null ? 'more than the values themselves' : 'about ' + Math.round(best.bt.wape * 100) + '% of the actual totals') + '. The monthly figures are too small or irregular to forecast well; give the range rather than the single figure.');
  if (best.key === 'recent_average') notes.push('No pattern beat a flat recent average in testing, so the forecast is flat.');

  return {
    period: { from: months[0] + '-01', to: chatT_day_(D, chatX_monthEnd_(D, last)), division: div || 'All divisions' },
    metric: metric, metric_label: spec.label, feeder: feeder ? feeder.feeder : null,
    method: best.label,
    accuracy: { typical_error: chatT_r_(best.bt.mae, spec.dp), typical_error_percent: best.bt.wape == null ? null : chatT_r_(best.bt.wape * 100, 0),
      explained: 'Average miss when the method was re-run as if standing in each of the last few months (' + best.bt.tests + ' test forecasts).' },
    methods_compared: tried.map(t => ({ method: t.label, typical_error: chatT_r_(t.bt.mae, spec.dp) })),
    history: months.map((m, i) => ({ month: m, actual: chatT_r_(actual[i], spec.dp), possible_gap: !!gapSet[m] })).slice(-24),
    forecast: forecast,
    notes: notes
  };
}

/* ---------- 4c. Charts ----------
 * Chart spec sent to the page (drawn with Chart.js):
 *   { kind: line|bar|hbar|stacked|doughnut, title, subtitle, x_label, y_label, labels[], series[{name, values[], dashed}],
 *     band {name, low[], high[]} (forecast range), notes[], dp, time (labels are months) }
 */
const CHATX_CHART_SOURCES = ['monthly_series', 'trip_summary', 'feeder_ranking', 'reliability', 'repeat_faults', 'longest_outages', 'forecast'];
const CHATX_CHART_TYPES = ['auto', 'line', 'bar', 'horizontal_bar', 'stacked_bar', 'doughnut'];

function chatX_short_(s, n) { s = String(s == null ? '' : s); return s.length > n ? s.slice(0, n - 1) + '…' : s; }
function chatX_periodText_(p) { return p ? p.division + ', ' + p.from + ' to ' + p.to : ''; }

/** Data tool by name, for the chart, spreadsheet and document tools. */
const CHATX_TABLE_TOOLS = { trip_summary: chatT_tripSummary_, feeder_ranking: chatT_feederRanking_, reliability: chatT_reliability_, repeat_faults: chatT_repeatFaults_, longest_outages: chatT_longestOutages_ };

/** Monthly trend of one metric, for one area or several divisions side by side. */
function chatX_chartMonthly_(D, a) {
  const metric = a.metric || 'trips', spec = CHATX_METRICS[metric];
  if (!spec) throw new Error('metric must be one of ' + Object.keys(CHATX_METRICS).join(', ') + '.');
  let divs = Array.isArray(a.divisions) && a.divisions.length ? a.divisions : [a.division || null];
  if (divs.length > 6) throw new Error('Compare at most 6 divisions in one chart.');
  divs = divs.map(d => chatT_division_(D, d));
  const feeder = a.feeder ? chatX_feeder_(D, a.feeder, divs[0]) : null;
  if (feeder && spec.perCustomer) throw new Error('SAIFI and SAIDI exist per division, not per feeder.');
  if (feeder && divs.length > 1) throw new Error('Use either one feeder or several divisions, not both.');
  const db = chatX_dbMonths_(D);
  const bad = v => v && !/^\d{4}-\d{2}$/.test(String(v));
  if (bad(a.from_month) || bad(a.to_month)) throw new Error('from_month and to_month must be YYYY-MM.');
  const months = db.months.filter(m => (!a.from_month || m >= a.from_month) && (!a.to_month || m <= a.to_month));
  if (!months.length) throw new Error('No complete months in that range.');
  const series = divs.map(d => ({ name: feeder ? chatX_short_(feeder.feeder, 40) : (d || 'All divisions'),
    values: chatX_series_(D, metric, d, feeder, months).map(v => chatT_r_(v, spec.dp)) }));
  const notes = [];
  const gaps = months.filter(m => db.gaps.indexOf(m) >= 0);
  if (gaps.length) notes.push('Possible data gap (far fewer records than usual): ' + gaps.join(', ') + '.');
  if (db.partial && (!a.to_month || a.to_month >= db.partial)) notes.push(db.partial + ' is left out: it is not finished in the data (records up to ' + db.partialUpTo + ').');
  const area = feeder ? feeder.division : (divs.length > 1 ? divs.join(', ') : (divs[0] || 'All divisions'));
  return { kind: months.length < 3 ? 'bar' : 'line', time: true, title: spec.label + ' by month', subtitle: area + ', ' + months[0] + ' to ' + months[months.length - 1],
    x_label: 'Month', y_label: spec.label, labels: months, series: series, notes: notes, dp: spec.dp,
    period: { from: months[0] + '-01', to: chatT_day_(D, chatX_monthEnd_(D, months[months.length - 1])), division: area } };
}

/** Bar charts from the data tools' tables. */
function chatX_chartTable_(D, src, args, a) {
  if (src === 'reliability' && !args.division) args = Object.assign({}, args, { by_division: true });
  const out = CHATX_TABLE_TOOLS[src](D, args);
  const sub = chatX_periodText_(out.period);
  const one = (title, rows, label, key, y, dp) => ({ kind: 'hbar', title: title, subtitle: sub, x_label: y, y_label: '', labels: rows.map(label),
    series: [{ name: y, values: rows.map(r => r[key]) }], notes: [], dp: dp, period: out.period });
  const allDiv = !out.period || out.period.division === 'All divisions';
  if (src === 'trip_summary') {
    if (out.group_by === 'none') throw new Error('A summary without group_by is a single figure. Set args.group_by (month, division, outage_type, cause or substation).');
    const m = a.measure || 'trips';
    const names = { trips: 'Trips', sustained: 'Sustained trips', momentary: 'Momentary trips', planned: 'Planned shutdowns', outage_hours: 'Outage hours', customer_interruptions: 'Customer interruptions' };
    const time = out.group_by === 'month', rows = out.rows;
    const by = { division: 'division', outage_type: 'outage type', cause: 'cause', substation: 'substation', month: 'month' }[out.group_by];
    if (m === 'sustained_momentary') {
      return { kind: 'stacked', time: time, title: 'Sustained and momentary trips by ' + by, subtitle: sub, x_label: time ? 'Month' : '', y_label: 'Trips',
        labels: rows.map(r => chatX_short_(r.group, 45)), series: [{ name: 'Sustained', values: rows.map(r => r.sustained) }, { name: 'Momentary', values: rows.map(r => r.momentary) }],
        notes: out.groups_total > out.groups_shown ? ['Top ' + out.groups_shown + ' of ' + out.groups_total + ' groups.'] : [], dp: 0, period: out.period };
    }
    if (!names[m]) throw new Error('measure for trip_summary must be one of ' + Object.keys(names).join(', ') + ', sustained_momentary.');
    const c = one(names[m] + ' by ' + by, rows, r => chatX_short_(r.group, 45), m, names[m], m === 'outage_hours' ? 1 : 0);
    if (time) { c.kind = rows.length < 3 ? 'bar' : 'line'; c.time = true; c.x_label = 'Month'; c.y_label = names[m]; }
    if (out.groups_total > out.groups_shown) c.notes.push('Top ' + out.groups_shown + ' of ' + out.groups_total + ' groups.');
    return c;
  }
  if (src === 'feeder_ranking') {
    const key = { trips: 'trips', hours: 'outage_hours', customers: 'customer_interruptions' }[out.ranked_by];
    const y = { trips: 'Fault trips', hours: 'Outage hours', customers: 'Customer interruptions' }[out.ranked_by];
    return one('Top ' + out.rows.length + ' feeders by ' + y.toLowerCase(), out.rows, r => chatX_short_(r.feeder, 40) + (allDiv ? ' (' + r.division + ')' : ''), key, y, key === 'outage_hours' ? 1 : 0);
  }
  if (src === 'reliability') {
    if (!out.by_division) throw new Error('Reliability for one division is a single figure. Chart all divisions, or use source monthly_series with metric SAIFI or SAIDI_hours for a trend.');
    const m = a.measure || 'SAIDI_hours';
    if (['SAIFI', 'SAIDI_hours', 'MAIFI'].indexOf(m) < 0) throw new Error('measure for reliability must be SAIFI, SAIDI_hours or MAIFI.');
    const rows = out.by_division.filter(r => r[m] != null).sort((p, q) => q[m] - p[m]);
    const c = one(m.replace('_hours', ' (hours)') + ' by division', rows, r => r.division, m, m.replace('_hours', ' (hours)'), 3);
    c.notes.push(out.include_planned_in_SAIFI_SAIDI ? 'Planned shutdowns included.' : 'Planned shutdowns excluded.');
    return c;
  }
  if (src === 'repeat_faults') {
    if (!out.rows.length) throw new Error('No feeders meet the repeat-fault rule (' + out.rule + ') in this period, so there is nothing to chart.');
    const c = one('Repeat faults: most fault trips within ' + (args.window_days || 30) + ' days', out.rows, r => chatX_short_(r.feeder, 40) + (allDiv ? ' (' + r.division + ')' : ''), 'most_trips_within_window', 'Fault trips in the window', 0);
    c.notes.push('Rule: ' + out.rule + '.');
    return c;
  }
  if (src === 'longest_outages') {
    return one('Longest outages', out.rows, r => chatX_short_(r.feeder, 32) + ' · ' + r.date, 'duration_hours', 'Duration (hours)', 2);
  }
}

/** Forecast as a line: recent actuals, the forecast (dashed) and its 80% range. */
function chatX_chartForecast_(D, args) {
  const f = chatX_forecast_(D, args), spec = CHATX_METRICS[f.metric];
  const hist = f.history, n = hist.length, labels = hist.map(h => h.month).concat(f.forecast.map(x => x.month));
  const pad = k => Array(k).fill(null);
  const actual = hist.map(h => h.actual).concat(pad(f.forecast.length));
  const fc = pad(n - 1).concat([hist[n - 1].actual]).concat(f.forecast.map(x => x.forecast));   // joins the last actual month
  const notes = ['Method: ' + f.method + '. Typical error ±' + f.accuracy.typical_error + (f.accuracy.typical_error_percent != null ? ' (' + f.accuracy.typical_error_percent + '% of actual totals)' : '') + '.']
    .concat(f.notes.filter(t => /data gap|not finished|Low reliability/.test(t)));
  return { kind: 'line', time: true, title: 'Forecast: ' + f.metric_label + (f.feeder ? ' – ' + chatX_short_(f.feeder, 40) : ''), subtitle: f.period.division + ', next ' + f.forecast.length + ' months',
    x_label: 'Month', y_label: f.metric_label, labels: labels,
    series: [{ name: 'Actual', values: actual }, { name: 'Forecast', values: fc, dashed: true }],
    band: { name: '80% range', low: pad(n).concat(f.forecast.map(x => x.low_80)), high: pad(n).concat(f.forecast.map(x => x.high_80)) },
    notes: notes, dp: spec.dp, period: f.period };
}

/** Applies Claude's chart_type, refusing choices that would mislead (e.g. a line for categories). */
function chatX_applyType_(c, t) {
  t = t || 'auto';
  if (CHATX_CHART_TYPES.indexOf(t) < 0) throw new Error('chart_type must be one of ' + CHATX_CHART_TYPES.join(', ') + '.');
  if (t === 'auto') return c;
  if (t === 'line') { if (!c.time) throw new Error('Line charts are for trends over months. Use bar or horizontal_bar for categories.'); c.kind = 'line'; }
  if (t === 'bar') c.kind = c.series.length > 1 && c.kind === 'stacked' ? 'stacked' : 'bar';
  if (t === 'horizontal_bar') { if (c.time) throw new Error('Months read best left to right: use line or bar.'); c.kind = 'hbar'; }
  if (t === 'stacked_bar') { if (c.series.length < 2) throw new Error('A stacked bar needs two or more series, e.g. trip_summary with measure sustained_momentary.'); c.kind = 'stacked'; }
  if (t === 'doughnut') {
    if (c.time || c.band || c.series.length > 1) throw new Error('Doughnut charts only suit shares of one total by category.');
    if (/SAIFI|SAIDI|MAIFI|Duration|in the window/.test(c.series[0].name)) throw new Error('These values are not parts of a whole; use horizontal_bar.');
    if (c.labels.length > 8) throw new Error('Too many categories (' + c.labels.length + ') for a doughnut; use horizontal_bar.');
    c.kind = 'doughnut';
  }
  return c;
}

/**
 * TOOL chart
 * Answers: show it as a chart. Claude names what to plot; the server computes every value.
 * Args: source (monthly_series | trip_summary | feeder_ranking | reliability | repeat_faults | longest_outages | forecast),
 *       args (that source's arguments), measure (which figure to plot), chart_type (default auto), title.
 * Returns: `chart` (the full spec, drawn under the answer; not sent to Claude) and `chart_summary`
 *          (what Claude sees: chart type, title, and the highest and lowest point of each series).
 * Also called by chat_autoChart_ in chatBackend.gs when Claude answers a trend or ranking without a chart.
 */
function chatX_chart_(D, a) {
  a = a || {};
  if (CHATX_CHART_SOURCES.indexOf(a.source) < 0) throw new Error('source must be one of ' + CHATX_CHART_SOURCES.join(', ') + '.');
  const args = a.args && typeof a.args === 'object' ? a.args : {};
  let c = a.source === 'monthly_series' ? chatX_chartMonthly_(D, args)
    : a.source === 'forecast' ? chatX_chartForecast_(D, args)
    : chatX_chartTable_(D, a.source, args, a);
  if (!c.labels.length) throw new Error('No data to chart for these arguments.');
  c = chatX_applyType_(c, a.chart_type);
  if (a.title) c.title = chatX_short_(a.title, 90);
  // What Claude gets back (the full spec goes to the page only): enough to describe the chart without repeating it.
  const summary = c.series.map(sr => {
    let hi = null, lo = null;
    sr.values.forEach((v, i) => { if (v == null) return; if (!hi || v > hi.value) hi = { label: c.labels[i], value: v }; if (!lo || v < lo.value) lo = { label: c.labels[i], value: v }; });
    return { series: sr.name, points: sr.values.filter(v => v != null).length, highest: hi, lowest: lo };
  });
  return { period: c.period, chart: c, chart_summary: { kind: c.kind, title: c.title, subtitle: c.subtitle, series: summary, notes: c.notes } };
}

/* ---------- 4d. Spreadsheets ----------
 * File spec sent to the page (built with SheetJS when the user clicks Download; nothing is written to Drive):
 *   { kind: 'xlsx', filename, sheets[{name, columns[{label, num, dp}], rows[[...]], notes[]}], about[[label, value]] }
 */
const CHATX_SHEET_SOURCES = ['trip_list', 'monthly_series', 'trip_summary', 'feeder_ranking', 'reliability', 'repeat_faults', 'longest_outages', 'forecast',
  'feeder_reliability', 'feeder_list', 'relay_and_control', 'outage_notifications'];
const CHATX_MAX_TRIP_ROWS = 5000;
const CHATX_LABELS = {
  trip_id: 'Trip ID', date: 'Date', trip_time: 'Trip time', restore_time: 'Restore time', duration_hours: 'Duration (h)', division: 'Division',
  substation: 'Substation', feeder: 'Feeder', customers_affected: 'Customers affected', outage_type: 'Outage type', cause: 'Cause',
  rank: 'Rank', trips: 'Trips', sustained: 'Sustained', momentary: 'Momentary', planned: 'Planned', outage_hours: 'Outage hours',
  customer_interruptions: 'Customer interruptions', most_common_cause: 'Most common cause', customers_served: 'Customers served',
  SAIFI: 'SAIFI', SAIDI_hours: 'SAIDI (h)', MAIFI: 'MAIFI', most_trips_within_window: 'Most fault trips in window', window_starting: 'Window starting',
  total_fault_trips: 'Total fault trips', last_trip: 'Last trip', month: 'Month', actual: 'Actual', forecast: 'Forecast', low_80: '80% low', high_80: '80% high',
  possible_gap: 'Possible data gap'
};
function chatX_label_(k) { return CHATX_LABELS[k] || (k.charAt(0).toUpperCase() + k.slice(1)).replace(/_/g, ' '); }

/** Array of objects -> columns + rows; numeric columns get a number format with the decimals they need (max 3). */
function chatX_grid_(objs, labelOf) {
  if (!objs.length) return { columns: [], rows: [] };
  const keys = Object.keys(objs[0]);
  const columns = keys.map(k => {
    const vals = objs.map(o => o[k]).filter(v => v != null && v !== '');
    const num = vals.length > 0 && vals.every(v => typeof v === 'number');
    let dp = 0;
    if (num) vals.forEach(v => { const t = String(v).split('.')[1]; if (t) dp = Math.max(dp, Math.min(3, t.length)); });
    return { label: (labelOf && labelOf[k]) || chatX_label_(k), num: num, dp: dp };
  });
  return { columns: columns, rows: objs.map(o => keys.map(k => (o[k] === undefined ? null : (typeof o[k] === 'boolean' ? (o[k] ? 'Yes' : '') : o[k])))) };
}

/** Individual trips (outage records only; no user or staff data). Max CHATX_MAX_TRIP_ROWS rows. */
function chatX_tripList_(D, a) {
  const w = chatT_window_(D, a);
  let list = w.list;
  if (a.feeder) { const q = chatT_norm_(a.feeder); list = list.filter(x => chatT_norm_(x.fdr).indexOf(q) >= 0); }
  if (a.outage_type) {
    const t = chatT_norm_(a.outage_type);
    list = list.filter(x => chatT_norm_(x.type || 'Unclassified') === t);
    if (!list.length && !D.trips.some(x => chatT_norm_(x.type || 'Unclassified') === t)) throw new Error('Unknown outage type "' + a.outage_type + '". Types: ' + Object.keys(CHAT_T).map(k => CHAT_T[k]).join(', ') + ', Unclassified.');
  }
  if (a.text) { const q = chatT_norm_(a.text); list = list.filter(x => [x.id, x.fdr, x.sub, x.cause].some(v => chatT_norm_(v).indexOf(q) >= 0)); }
  list = list.slice().sort((p, q) => p.t - q.t);
  const total = list.length, notes = [];
  if (total > CHATX_MAX_TRIP_ROWS) { notes.push('Only the first ' + CHATX_MAX_TRIP_ROWS + ' of ' + total + ' trips are included. Use a shorter period or a division for the rest.'); list = list.slice(0, CHATX_MAX_TRIP_ROWS); }
  const time = ms => { const d = new Date(ms + D.offMin * 60000).toISOString(); return d.slice(0, 10) + ' ' + d.slice(11, 16); };
  const rows = list.map(x => ({ trip_id: x.id, date: chatT_day_(D, x.t), trip_time: time(x.t), restore_time: x.r ? time(x.r) : '',
    duration_hours: x.dur !== null && !x.bad ? chatT_r_(x.dur, 2) : null, division: x.div, substation: x.sub, feeder: x.fdr,
    customers_affected: x.c, outage_type: x.type || 'Unclassified', cause: x.cause }));
  if (list.some(x => x.bad)) notes.push('Duration is left blank where the restore time is before the trip time or more than 30 days later (likely entry errors).');
  return { name: 'Trips', period: w.period, objs: rows, total: total, notes: notes };
}

/** One sheet (or one document table) from one source. Data tools are asked for up to 100 rows (max 500). */
function chatX_sheetFrom_(D, src, args) {
  args = args && typeof args === 'object' ? args : {};
  if (src === 'trip_list') return chatX_tripList_(D, args);
  if (src === 'monthly_series') {
    const c = chatX_chartMonthly_(D, args), db = chatX_dbMonths_(D);
    const objs = c.labels.map((m, i) => { const o = { month: m }; c.series.forEach(sr => { o[sr.name] = sr.values[i]; }); o.possible_gap = db.gaps.indexOf(m) >= 0; return o; });
    return { name: chatX_short_(c.title, 31), period: c.period, objs: objs, notes: c.notes };
  }
  if (src === 'forecast') {
    const f = chatX_forecast_(D, args);
    const objs = f.history.map(h => ({ month: h.month, actual: h.actual, forecast: null, low_80: null, high_80: null, possible_gap: h.possible_gap }))
      .concat(f.forecast.map(x => ({ month: x.month, actual: null, forecast: x.forecast, low_80: x.low_80, high_80: x.high_80, possible_gap: false })));
    return { name: 'Forecast', period: f.period, objs: objs, notes: ['Metric: ' + f.metric_label + (f.feeder ? ', feeder ' + f.feeder : '') + '.', 'Method: ' + f.method + '. Typical error ±' + f.accuracy.typical_error + '.'].concat(f.notes) };
  }
  const big = Object.assign({}, args, { _max: 500 });
  if (src === 'trip_summary') {
    const out = chatT_tripSummary_(D, big);
    const by = { none: 'Group', division: 'Division', outage_type: 'Outage type', cause: 'Cause', month: 'Month', substation: 'Substation' }[out.group_by];
    return { name: 'Summary by ' + by.toLowerCase(), period: out.period, objs: out.rows, labels: { group: by }, notes: out.groups_total > out.groups_shown ? ['First ' + out.groups_shown + ' of ' + out.groups_total + ' groups.'] : [] };
  }
  if (src === 'feeder_ranking') {
    const out = chatT_feederRanking_(D, Object.assign({ limit: 100 }, big));
    return { name: 'Feeder ranking', period: out.period, objs: out.rows, notes: ['Ranked by ' + out.ranked_by + '; counts ' + out.counts + '. ' + out.feeders_with_faults + ' feeders had fault trips.'] };
  }
  if (src === 'reliability') {
    const out = chatT_reliability_(D, Object.assign({}, args, args.division ? {} : { by_division: true }));
    const o = out.overall;
    const objs = [{ division: out.period.division, trips: o.trips, SAIFI: o.SAIFI, SAIDI_hours: o.SAIDI_hours, MAIFI: o.MAIFI, customers_served: o.customers_served }].concat(out.by_division || []);
    return { name: 'Reliability', period: out.period, objs: objs, notes: [out.include_planned_in_SAIFI_SAIDI ? 'Planned shutdowns included in SAIFI/SAIDI.' : 'Planned shutdowns excluded from SAIFI/SAIDI.'] };
  }
  if (src === 'repeat_faults') {
    const out = chatT_repeatFaults_(D, Object.assign({ limit: 100 }, big));
    return { name: 'Repeat faults', period: out.period, objs: out.rows, notes: ['Rule: ' + out.rule + '. ' + out.feeders_flagged + ' feeders flagged.'] };
  }
  if (src === 'longest_outages') {
    const out = chatT_longestOutages_(D, Object.assign({ limit: 100 }, big));
    return { name: 'Longest outages', period: out.period, objs: out.rows, notes: [out.include_planned ? 'Planned shutdowns included.' : 'Planned shutdowns excluded.'] };
  }
  const other = { feeder_reliability: [chatS_feederReliability_, 'Feeder reliability'], feeder_list: [chatS_feederList_, 'Feeders'],
    relay_and_control: [chatS_relayControl_, 'Relay and control'], outage_notifications: [chatS_notifications_, 'Outage notices'] }[src];
  if (other) {
    const out = other[0](D, Object.assign({ limit: 100 }, big));
    return { name: other[1], period: out.period || { from: '-', to: '-', division: out.division || 'All divisions' }, objs: out.rows,
      notes: [].concat(out.notes || [], out.note ? [out.note] : [], out.definitions ? [out.definitions] : []) };
  }
  throw new Error('source must be one of ' + CHATX_SHEET_SOURCES.join(', ') + '.');
}

/**
 * TOOL spreadsheet
 * Answers: give me an Excel file. Up to 6 sheets plus an About sheet (created date, data date, period and notes per
 * sheet, definitions).
 * Args: sheets [{source, args, name}] (sources in CHATX_SHEET_SOURCES; trip_list = individual trips, max 5,000 rows),
 *       filename. A single source/args/sheet_name is also accepted.
 * Returns: `file` (the workbook spec; becomes a Download Excel button, not sent to Claude) and `file_summary`
 *          (what Claude sees: sheet names, row counts, column names and notes).
 */
function chatX_spreadsheet_(D, a) {
  a = a || {};
  const reqs = Array.isArray(a.sheets) && a.sheets.length ? a.sheets : (a.source ? [{ source: a.source, args: a.args, name: a.sheet_name }] : []);
  if (!reqs.length) throw new Error('Give sheets: [{source, args, name}] (or source and args for a single sheet).');
  if (reqs.length > 6) throw new Error('At most 6 sheets in one workbook.');
  const used = {};
  const sheets = reqs.map((r, i) => {
    if (CHATX_SHEET_SOURCES.indexOf(r.source) < 0) throw new Error('Sheet ' + (i + 1) + ': source must be one of ' + CHATX_SHEET_SOURCES.join(', ') + '.');
    const b = chatX_sheetFrom_(D, r.source, r.args);
    if (!b.objs.length) b.notes = ['No rows for these filters.'].concat(b.notes || []);
    let name = String(r.name || b.name).replace(/[\[\]:*?\/\\]/g, ' ').trim().slice(0, 31) || ('Sheet ' + (i + 1));
    let base = name, n = 2; while (used[name.toLowerCase()]) name = base.slice(0, 28) + ' ' + (n++);
    used[name.toLowerCase()] = 1;
    const g = chatX_grid_(b.objs, b.labels);
    return { name: name, source: r.source, period: b.period, columns: g.columns, rows: g.rows, notes: b.notes || [], total: b.total };
  });
  const today = new Date(Date.now() + D.offMin * 60000).toISOString().slice(0, 10);
  const about = [['Ask POIMS export', ''], ['Created', today], ['Data up to', chatT_day_(D, D.maxT)], ['', '']];
  sheets.forEach(sh => {
    about.push(['Sheet', sh.name]);
    about.push(['Covers', sh.period ? chatX_periodText_(sh.period) : '']);
    about.push(['Rows', sh.rows.length]);
    sh.notes.forEach(t => about.push(['Note', t]));
    about.push(['', '']);
  });
  about.push(['Definitions', 'Sustained = not momentary. Duration = restore time minus trip time. Fault trips = Sustained fault trip + Momentary outage. SAIFI/SAIDI/MAIFI use customers served from the monthly customer table at the period end.']);
  const fname = String(a.filename || ('POIMS ' + sheets[0].name + ' ' + today)).replace(/[^\w .()-]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80).replace(/\.xlsx$/i, '') + '.xlsx';
  return {
    period: sheets[0].period,
    file: { kind: 'xlsx', filename: fname, sheets: sheets.map(sh => ({ name: sh.name, columns: sh.columns, rows: sh.rows, notes: sh.notes })), about: about },
    file_summary: { filename: fname, sheets: sheets.map(sh => ({ name: sh.name, rows: sh.rows.length, columns: sh.columns.map(c => c.label), covers: sh.period ? chatX_periodText_(sh.period) : '', notes: sh.notes })),
      note: 'Shown to the user as a Download Excel button under your answer, with an About sheet. Tell them what is in it; do not list the rows.' }
  };
}

/* ---------- 4e. Documents (PDF and Word) ----------
 * File spec sent to the page (built with jsPDF or docx when the user clicks Download; nothing goes to Drive):
 *   { kind: 'doc', title, subtitle, created, data_up_to, blocks[{t:'h'|'p'|'ul'|'table'|'chart', ...}], footer }
 */
const CHATX_DOC_MAX_SECTIONS = 12, CHATX_DOC_MAX_TEXT = 4000, CHATX_DOC_MAX_TABLE_ROWS = 200;

/** Claude's text -> paragraphs and bullet lists. Markdown symbols are removed (the files have their own formatting). */
function chatX_docText_(text) {
  const clean = String(text || '').slice(0, CHATX_DOC_MAX_TEXT).replace(/\r/g, '').replace(/\*\*|__|`/g, '').replace(/^#{1,6}\s*/gm, '');
  const blocks = [];
  clean.split(/\n\s*\n/).forEach(chunk => {
    const lines = chunk.split('\n').map(l => l.trim()).filter(Boolean);
    let para = [], items = [];
    const flushP = () => { if (para.length) { blocks.push({ t: 'p', text: para.join(' ') }); para = []; } };
    const flushL = () => { if (items.length) { blocks.push({ t: 'ul', items: items }); items = []; } };
    lines.forEach(l => {
      const m = /^([-*•]|\d+[.)])\s+(.*)$/.exec(l);
      if (m) { flushP(); items.push(m[2]); } else { flushL(); para.push(l); }
    });
    flushP(); flushL();
  });
  return blocks;
}

/**
 * TOOL document
 * Answers: write me a report (PDF and Word). Claude writes the title, headings and text; each section can also hold a
 * table and/or a chart named by source, computed here.
 * Args: title (required), subtitle, sections [{heading, text, table {source, args, title}, chart {same as the chart tool}}]
 *       (max 12; text max 4,000 characters; tables max 200 rows), filename.
 * Returns: `file` (the document spec; becomes Download PDF and Download Word buttons, not sent to Claude) and
 *          `file_summary` (what Claude sees: section headings, table sizes and chart summaries).
 * Every page footer says the text was drafted by AI and the tables and charts come from the POIMS database.
 */
function chatX_document_(D, a) {
  a = a || {};
  const title = String(a.title || '').trim().slice(0, 120);
  if (!title) throw new Error('title is required.');
  const secs = Array.isArray(a.sections) ? a.sections : [];
  if (!secs.length) throw new Error('Give at least one section: {heading, text, table, chart}.');
  if (secs.length > CHATX_DOC_MAX_SECTIONS) throw new Error('At most ' + CHATX_DOC_MAX_SECTIONS + ' sections.');
  const blocks = [], summary = [];
  let firstPeriod = null;
  secs.forEach((sc, i) => {
    const sum = { heading: String(sc.heading || '').slice(0, 120) };
    if (sum.heading) blocks.push({ t: 'h', text: sum.heading });
    if (sc.text) { const tb = chatX_docText_(sc.text); tb.forEach(b => blocks.push(b)); sum.paragraphs = tb.length; }
    if (sc.table) {
      if (CHATX_SHEET_SOURCES.indexOf(sc.table.source) < 0) throw new Error('Section ' + (i + 1) + ': table.source must be one of ' + CHATX_SHEET_SOURCES.join(', ') + '.');
      const b = chatX_sheetFrom_(D, sc.table.source, sc.table.args);
      const notes = (b.notes || []).slice();
      let objs = b.objs;
      if (objs.length > CHATX_DOC_MAX_TABLE_ROWS) { notes.unshift('First ' + CHATX_DOC_MAX_TABLE_ROWS + ' of ' + objs.length + ' rows. Ask for an Excel file for the full list.'); objs = objs.slice(0, CHATX_DOC_MAX_TABLE_ROWS); }
      const g = chatX_grid_(objs, b.labels);
      blocks.push({ t: 'table', title: String(sc.table.title || b.name), subtitle: b.period ? chatX_periodText_(b.period) : '', columns: g.columns, rows: g.rows, notes: notes });
      sum.table = { title: String(sc.table.title || b.name), rows: g.rows.length, columns: g.columns.map(c => c.label), notes: notes };
      firstPeriod = firstPeriod || b.period;
    }
    if (sc.chart) {
      const out = chatX_chart_(D, sc.chart);
      blocks.push({ t: 'chart', chart: out.chart });
      sum.chart = out.chart_summary;
      firstPeriod = firstPeriod || out.period;
    }
    summary.push(sum);
  });
  const today = new Date(Date.now() + D.offMin * 60000).toISOString().slice(0, 10);
  const footer = 'Ask POIMS · ' + today + ' · Text drafted by AI; tables and charts computed from the POIMS outage database (data up to ' + chatT_day_(D, D.maxT) + ').';
  const fname = String(a.filename || title).replace(/[^\w .()-]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80) || 'POIMS report';
  return {
    period: firstPeriod,
    file: { kind: 'doc', filename: fname, title: title, subtitle: String(a.subtitle || '').slice(0, 200), created: today, data_up_to: chatT_day_(D, D.maxT), blocks: blocks, footer: footer },
    file_summary: { title: title, sections: summary,
      note: 'Shown to the user as Download PDF and Download Word buttons under your answer. Tell them briefly what the document contains; do not repeat it.' }
  };
}


/* =====================================================================================================================
 * 5. TOOL LIST
 * CHAT_TOOLS: tool name -> the code above.
 * CHAT_TOOL_DEFS: what Claude is told about each tool (name, description, JSON Schema of the arguments), in the same order.
 * ===================================================================================================================== */
const CHAT_TOOLS = {
  // data tools (section 3)
  get_data_coverage: chatT_coverage_,
  trip_summary:      chatT_tripSummary_,
  feeder_ranking:    chatT_feederRanking_,
  reliability:       chatT_reliability_,
  repeat_faults:     chatT_repeatFaults_,
  longest_outages:   chatT_longestOutages_,
  search_trips:      chatT_searchTrips_,
  check_categories:  chatT_checkCategories_,
  // tools for the other sheets (section 3b)
  feeder_reliability:   chatS_feederReliability_,
  feeder_list:          chatS_feederList_,
  relay_and_control:    chatS_relayControl_,
  outage_notifications: chatS_notifications_,
  // analysis tools (section 4)
  forecast:          chatX_forecast_,
  chart:             chatX_chart_,
  spreadsheet:       chatX_spreadsheet_,
  document:          chatX_document_
};

/** Arguments shared by the data tools. */
const CHAT_P = {
  from: { type: 'string', description: 'Start date YYYY-MM-DD (inclusive). Leave out for the default period.' },
  to: { type: 'string', description: 'End date YYYY-MM-DD (inclusive). Leave out to use the last record date.' },
  division: { type: 'string', description: 'Division (Dzongkhag) name, e.g. Thimphu, Chhukha. Leave out for all divisions.' },
  limit: { type: 'integer', description: 'Rows to return (max 30).' }
};

const CHAT_TOOL_DEFS = [
  /* ----- data tools ----- */
  { name: 'get_data_coverage', description: 'Date range, record count, division names and outage types in the database. Call first when a question depends on what data exists or what "this year" or "last month" means.', parameters: { type: 'object', properties: {} } },
  { name: 'trip_summary', description: 'Counts of trips, sustained, momentary, planned, outage hours and customer interruptions, optionally grouped.', parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division,
    group_by: { type: 'string', enum: ['none', 'division', 'outage_type', 'cause', 'month', 'substation'], description: 'How to group rows. Default none.' } } } },
  { name: 'feeder_ranking', description: 'Worst-performing feeders by fault trips (sustained fault + momentary), outage hours or customer interruptions.', parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit,
    metric: { type: 'string', enum: ['trips', 'hours', 'customers'], description: 'Ranking measure. Default trips.' } } } },
  { name: 'reliability', description: 'SAIFI, SAIDI (hours) and MAIFI for a period, overall or for one division; optionally a table by division.', parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division,
    include_planned: { type: 'boolean', description: 'Count planned shutdowns in SAIFI/SAIDI. Default true.' },
    by_division: { type: 'boolean', description: 'Also return each division, sorted by SAIDI. Only when no division is given.' } } } },
  { name: 'repeat_faults', description: 'Feeders with repeated fault trips: at least min_trips within any window_days.', parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit,
    window_days: { type: 'integer', description: 'Window length in days. Default 30.' }, min_trips: { type: 'integer', description: 'Minimum trips in the window. Default 3.' } } } },
  { name: 'longest_outages', description: 'Longest outages by duration, excluding planned shutdowns unless asked.', parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit,
    include_planned: { type: 'boolean', description: 'Include planned shutdowns. Default false.' } } } },
  { name: 'search_trips', description: 'Find individual trips whose trip ID, feeder, substation or cause contains the text.', parameters: { type: 'object', properties: { text: { type: 'string', description: 'Words to search for.' }, from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit }, required: ['text'] } },
  { name: 'check_categories',
    description: 'Check whether trips are categorised correctly. Returns trips with their Detail Remarks, recorded outage type and root cause, whether that pair is in the official category list, and the official list. ' +
      'Read each remark and decide: (1) the recorded category fits; (2) a different category from official_categories fits better (give its exact outage type and root cause); or (3) nothing in the list fits (propose a new root cause of at most 8 words, in the same style as the list, under the most suitable outage type). ' +
      'Judge only from the remark text; if a remark is too vague to judge, say so. Use it when the user asks to check, review, audit or validate categories, causes or remarks, or asks for new category suggestions.',
    parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division,
      outage_type: { type: 'string', description: 'Only trips with this outage type.' },
      cause: { type: 'string', description: 'Only trips whose root cause contains this text.' },
      trip_ids: { type: 'array', items: { type: 'string' }, description: 'Check these trip IDs instead of a period.' },
      only_not_in_list: { type: 'boolean', description: 'Only trips whose outage type and root cause pair is not in the official list. Default false.' },
      limit: { type: 'integer', description: 'Records to return (default 25, max 40).' } } } },

  /* ----- tools for the other sheets ----- */
  { name: 'feeder_reliability', description: 'SAIFI, SAIDI (hours) and MAIFI per feeder, using the customers on each feeder from the monthly feeder customer table. Use for feeder-level reliability, "worst feeders by SAIDI", or the customers on a feeder.',
    parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit,
      feeder: { type: 'string', description: 'Part of a feeder name, to show only matching feeders.' },
      sort_by: { type: 'string', enum: ['SAIDI', 'SAIFI', 'MAIFI', 'trips'], description: 'Default SAIDI.' },
      include_planned: { type: 'boolean', description: 'Count planned shutdowns in SAIFI/SAIDI. Default true.' } } } },
  { name: 'feeder_list', description: 'The feeder master list: substations, feeders, connected customers and tripping points per feeder, by division. With with_trips or only_without_trips it adds trip counts for a period, e.g. to find feeders with no trips.',
    parameters: { type: 'object', properties: { division: CHAT_P.division, limit: CHAT_P.limit,
      substation: { type: 'string', description: 'Part of a substation name.' }, feeder: { type: 'string', description: 'Part of a feeder name.' },
      with_trips: { type: 'boolean', description: 'Add the number of trips per feeder in the period.' },
      only_without_trips: { type: 'boolean', description: 'Only feeders with no trips in the period.' },
      from: CHAT_P.from, to: CHAT_P.to } } },
  { name: 'relay_and_control', description: 'Relay indication (earth fault, over current) and fault control (under or out of ESD control) for trips, from the division trip sheets. Use for protection questions, earth fault vs over current, controllable vs uncontrollable outages, or ESD records not yet confirmed. ' +
      'Give a division when the question is about one: without it all 19 division sheets are read, which is slower the first time.',
    parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit,
      feeder: { type: 'string', description: 'Part of a feeder name.' },
      group_by: { type: 'string', enum: ['division', 'feeder', 'substation', 'relay', 'fault_control', 'outage_type', 'month'], description: 'Default division, or feeder when a division is given.' },
      outage_type: { type: 'string', description: '"fault" (sustained fault + momentary, the default), "all", or one outage type such as "Emergency shutdown outage".' } } } },
  { name: 'outage_notifications', description: 'Outage notices published to the public (planned and other outages): dates, times, office, affected area and reason. Use for questions about notified, announced, upcoming or scheduled outages. Default period: 30 days back to 30 days ahead of today.',
    parameters: { type: 'object', properties: { from: CHAT_P.from, to: CHAT_P.to, division: CHAT_P.division, limit: CHAT_P.limit,
      outage_type: { type: 'string', description: 'e.g. Planned.' }, text: { type: 'string', description: 'Words to find in the office, area or reason.' },
      include_cancelled: { type: 'boolean', description: 'Include cancelled notices. Default false.' } } } },

  /* ----- analysis tools ----- */
  { name: 'forecast',
    description: 'Forecast a monthly figure for the next 1-12 months (trips, fault trips, outage hours, customer interruptions, SAIFI, SAIDI) for all divisions, one division or one feeder. ' +
      'Tests several methods on recent months, uses the most accurate, and returns monthly forecasts with an 80% range, the method, its typical error, recent history and notes about data quality. ' +
      'Always report the range and the typical error with the forecast, and mention the notes that affect it.',
    parameters: { type: 'object', properties: {
      metric: { type: 'string', enum: Object.keys(CHATX_METRICS), description: 'What to forecast. Default trips. SAIFI/SAIDI are monthly values and need a division or all divisions, not a feeder.' },
      division: { type: 'string', description: 'Division (Dzongkhag) name, e.g. Thimphu, Chhukha. Leave out for all divisions.' },
      feeder: { type: 'string', description: 'Part of a feeder name, e.g. "Kabray". Must match exactly one feeder.' },
      horizon_months: { type: 'integer', description: 'Months ahead to forecast, 1-12. Default 6.' },
      history_from: { type: 'string', description: 'Only use history from this month (YYYY-MM). Leave out to use all complete months.' },
      keep_all_months: { type: 'boolean', description: 'Use months that look like data gaps as recorded. Default false.' }
    } } },
  { name: 'chart',
    description: 'Show the user a chart. You choose what to plot; the server computes every value from the database, so the chart is always accurate. ' +
      'Sources: monthly_series (trend of a metric by month, for one area, one feeder, or up to 6 divisions compared), trip_summary (needs group_by), feeder_ranking, reliability (all divisions), repeat_faults, longest_outages, forecast. ' +
      'args are the same arguments that source takes (for monthly_series: metric, division or divisions, feeder, from_month, to_month). chart_type auto picks a suitable chart: lines for trends, horizontal bars for rankings. ' +
      'The chart appears under your answer; describe the main pattern in a sentence or two instead of listing every value. Call it on your own, without being asked, for trends over 3+ months, rankings or breakdowns of 5+ items, comparisons between divisions and every forecast; not for single figures.',
    parameters: { type: 'object', properties: {
      source: { type: 'string', enum: CHATX_CHART_SOURCES, description: 'Where the figures come from.' },
      args: { type: 'object', description: 'Arguments for the source, e.g. {"metric":"SAIDI_hours","divisions":["Thimphu","Paro"]} for monthly_series, or {"group_by":"month","division":"Chhukha"} for trip_summary.' },
      measure: { type: 'string', description: 'What to plot when the source has several figures. trip_summary: trips, sustained, momentary, planned, outage_hours, customer_interruptions or sustained_momentary (stacked). reliability: SAIFI, SAIDI_hours or MAIFI.' },
      chart_type: { type: 'string', enum: CHATX_CHART_TYPES, description: 'Default auto. Doughnut only for shares of one total with up to 8 categories.' },
      title: { type: 'string', description: 'Optional title. Leave out for an automatic one.' }
    }, required: ['source'] } },
  { name: 'spreadsheet',
    description: 'Give the user an Excel file (.xlsx) to download. You choose the contents; the server computes every row from the database. Up to 6 sheets, plus an automatic About sheet (period, notes, definitions). ' +
      'Sources: trip_list (individual trip records: date, times, duration, division, substation, feeder, customers affected, outage type, cause; filters from, to, division, feeder, outage_type, text; max 5000 rows), ' +
      'monthly_series, trip_summary (needs group_by), feeder_ranking, reliability, repeat_faults, longest_outages, feeder_reliability, feeder_list, relay_and_control, outage_notifications (up to 100 rows each unless limit is given, max 500), forecast. ' +
      'args are the arguments that source takes. Use it when the user asks for Excel, a spreadsheet, a download or the full list. A Download button appears under your answer: say what the file contains; do not repeat the rows.',
    parameters: { type: 'object', properties: {
      sheets: { type: 'array', maxItems: 6, description: 'One entry per sheet.', items: { type: 'object', properties: {
        source: { type: 'string', enum: CHATX_SHEET_SOURCES },
        args: { type: 'object', description: 'Arguments for the source, e.g. {"from":"2026-10-01","to":"2026-10-31","division":"Thimphu"}.' },
        name: { type: 'string', description: 'Sheet name (max 31 characters). Optional.' }
      }, required: ['source'] } },
      filename: { type: 'string', description: 'File name without .xlsx. Optional.' }
    }, required: ['sheets'] } },
  { name: 'document',
    description: 'Give the user a report as PDF and Word downloads. You write the title, section headings and text; tables and charts are computed by the server from the sources you name (the same sources and args as spreadsheet and chart), so their figures are always correct. ' +
      'Text: plain sentences, blank line between paragraphs, "- " for bullets. Every figure you write in the text must come from a tool result in this conversation; prefer putting figures in tables and charts. ' +
      'Tables hold up to 200 rows (use spreadsheet for longer lists). Use this when the user asks for a report, a document, a PDF, a Word file or something to print or send. Buttons appear under your answer: say briefly what the document contains.',
    parameters: { type: 'object', properties: {
      title: { type: 'string', description: 'Document title, e.g. "Outage report: Thimphu, October 2026".' },
      subtitle: { type: 'string', description: 'Optional line under the title, e.g. the period and who it is for.' },
      sections: { type: 'array', maxItems: 12, description: 'In order. Each can have any of heading, text, table, chart.', items: { type: 'object', properties: {
        heading: { type: 'string' },
        text: { type: 'string', description: 'Paragraphs and "- " bullets. No markdown tables.' },
        table: { type: 'object', description: 'A table from the database.', properties: {
          source: { type: 'string', enum: CHATX_SHEET_SOURCES }, args: { type: 'object' }, title: { type: 'string' } }, required: ['source'] },
        chart: { type: 'object', description: 'A chart, same fields as the chart tool.', properties: {
          source: { type: 'string', enum: CHATX_CHART_SOURCES }, args: { type: 'object' }, measure: { type: 'string' }, chart_type: { type: 'string', enum: CHATX_CHART_TYPES }, title: { type: 'string' } }, required: ['source'] }
      } } },
      filename: { type: 'string', description: 'File name without extension. Optional.' }
    }, required: ['title', 'sections'] } }
];

/** All tool descriptions, for the request to Claude (chatBackend.gs). */
function chatT_allDefs_() { return CHAT_TOOL_DEFS; }

/** Runs one tool by name. Errors come back as {error} so Claude can read the message and try again. */
function chatT_run_(D, name, args) {
  const fn = CHAT_TOOLS[name];
  if (!fn) return { error: 'Unknown tool ' + name };
  if (args && args._max) { args = Object.assign({}, args); delete args._max; }   // only the spreadsheet tool may lift row limits
  try { return fn(D, args || {}); } catch (e) { return { error: String(e && e.message || e) }; }
}
