/**
 * POIMS chatbot: question loop and the Claude adapter (Anthropic Messages API, called over HTTPS with UrlFetchApp).
 * Flow: the page sends the conversation -> Claude calls read-only tools -> tools compute figures on this
 * server -> Claude answers from those results only. Each tool opens only the sheets it needs, so a question reads only
 * what it uses. No user data is sent to Anthropic, and no raw records except the Detail Remarks text that check_categories
 * returns (cut to 300 characters per trip) and the area and reason of published outage notices.
 */
const CHAT_API_URL = 'https://api.anthropic.com/v1/messages';
const CHAT_API_VERSION = '2026-10-21';
const CHAT_BUILD = 'dev';   // stamped by sync.sh on each push; the page compares it with its own copy to spot a stale tab

const CHAT_SYSTEM = [
  'You are "Ask POIMS", the assistant for Bhutan Power Corporation\'s Power Outage Information Management System.',
  'You answer questions about power outages (trips), feeders, divisions (Dzongkhags) and reliability indices.',
  'Rules:',
  '- Every number must come from a tool result in this conversation. Never estimate, extrapolate or invent figures, dates, restoration times or causes.',
  '- Earlier answers: each of your earlier answers ends with a line listing the tools used for it. Their results are not repeated, but the figures in those answers came from them. Do not retract, "correct" or cast doubt on an earlier answer because you cannot see its tool results. If you need those figures again, or the user asks you to check them, call the tool again. An earlier answer marked "No tools were used" contains no data figures.',
  '- Always state the period and division a figure covers, as returned by the tool.',
  '- If the tools cannot answer, say what is missing. If a tool returns an error, fix the arguments and try again, or explain.',
  '- Dates for trip data: resolve relative dates ("last month", "this year") against last_trip_date from get_data_coverage, not today\'s date, unless the user says otherwise, because trips are entered after the event.',
  '- Dates for outage notices: resolve relative dates ("today", "next week", "upcoming") for outage_notifications against today\'s date, given at the end of these instructions. Notices can be in the future; trips cannot.',
  '- Do not answer questions about staff, users, passwords, contact details or anything outside outage data. Politely decline.',
  '- Be brief. Use a short markdown table for rankings or lists of more than three items. Units: hours (h), customers.',
  '- Mark interpretation clearly, e.g. "This suggests…", and keep it separate from the figures.',
  '- Work out from the question which tools are needed: the user will not name them. Call several tools when a question needs them, and only the ones it needs: each tool reads its own sheet.',
  '- Sources: trip counts, causes and division SAIFI/SAIDI come from the Overall trip database (the data tools). Use feeder_reliability for SAIFI/SAIDI of individual feeders, feeder_list for substations, feeders, connected customers and feeders without trips, relay_and_control for earth fault vs over current and under vs out of ESD control, and outage_notifications for published or upcoming outage notices. Name the source when it is not the trip database.',
  '- Charts: call chart yourself, without being asked, when the answer involves a trend over 3 or more months, a ranking or breakdown of 5 or more items, a comparison between divisions, or any forecast. Do not chart a single figure or a short factual answer. The chart is shown under your answer: refer to it ("the chart below") and summarise the main pattern; do not list every value. Never describe a chart you did not create.',
  '- Reports: call document when the user asks for a report, a document, a PDF, a Word file or something to print or send. Get the figures first with the data tools, then write short sections; put figures in tables and charts from the database rather than typing them. PDF and Word buttons appear under your answer.',
  '- Excel: call spreadsheet when the user asks for Excel, a spreadsheet, a download, records to work with, or a full list longer than about 30 rows. A Download button appears under your answer: say what the file contains (sheets, rows, period); do not repeat the rows.',
  '- Categories: call check_categories when the user asks whether trips are categorised correctly, to review remarks against outage type and root cause, or for new category suggestions. You can only judge the remarks in the records the tool returns (remarks_reviewed), usually far fewer than trips_found. Say exactly that, e.g. "I reviewed the remarks of 25 of 1,259 trips", and draw conclusions only about the trips you reviewed; never say you checked all trips_found. Reply with: how many remarks you reviewed and how many look right; a table of mismatches (trip ID, recorded category, suggested category from the official list, short reason); and proposed new root causes, grouping similar remarks under one proposal with the trip IDs. Proposed new root causes are suggestions for an admin to add to the list, not changes to the data. Quote at most a few words of a remark, and leave out personal names.',
  '- Forecasts are estimates: always give the 80% range and the typical error next to the forecast figure, name the method in a few words, and mention any data-quality notes the tool returns. Never present a forecast as certain.'
].join('\n');

/* ---------- entry points called from the page ---------- */
function chat_info(sessionId) {
  chat_requireSession_(sessionId);
  // Division names for the page's division picker: a fixed list, so opening the page reads no sheet.
  return { provider: 'claude', model: chat_model_(), configured: !!chat_prop_('ANTHROPIC_API_KEY'), env: CHAT_ENV, build: CHAT_BUILD, divisions: CHAT_DIVISIONS.slice() };
}

function chat_send(sessionId, history) {
  chat_requireSession_(sessionId);
  if (!Array.isArray(history) || !history.length) throw new Error('Nothing to send.');
  const h = history.slice(-CHAT_MAX_HISTORY).map(m => {
    const role = m.role === 'assistant' ? 'assistant' : 'user';
    let text = String(m.text || '').slice(0, CHAT_MAX_INPUT_CHARS * 4);
    // Earlier tool results are not resent. Without this line Claude sees figures with no tool result next to them and may
    // wrongly "correct" its own earlier answer.
    if (role === 'assistant' && Array.isArray(m.tools)) text += '\n\n' + chat_toolNote_(m.tools);   // a page from before this change sends no list: add nothing
    return { role: role, text: text };
  });
  if (h[h.length - 1].role !== 'user') throw new Error('The last message must be a question.');
  if (h[h.length - 1].text.length > CHAT_MAX_INPUT_CHARS) throw new Error('Please keep questions under ' + CHAT_MAX_INPUT_CHARS + ' characters.');
  if (!chat_prop_('ANTHROPIC_API_KEY')) throw new Error('No Claude API key yet. Add ANTHROPIC_API_KEY in Project Settings > Script properties.');
  const D = chatT_ctx_();   // reads nothing yet: each tool opens only the sheets it needs (chatTools.gs, section 1)
  // Main model (one retry if overloaded), then each fallback model in turn.
  const models = [chat_model_()].concat(chat_fallbacks_()).filter((m, i, a) => m && a.indexOf(m) === i);
  const failures = [];
  for (let i = 0; i < models.length; i++) {
    for (let attempt = 0; attempt < (i === 0 ? 2 : 1); attempt++) {
      const trace = [];
      try {
        const reply = chat_claude_(h, D, trace, models[i]);
        chat_autoChart_(D, trace);
        return { reply: String(reply || '').trim() || 'I could not produce an answer. Please rephrase the question.', tools: trace, provider: 'claude', model: models[i], build: CHAT_BUILD,
          note: failures.length ? 'Answered by ' + models[i] + ' because ' + failures.join('; ') : '' };
      } catch (e) {
        const code = e && e.httpCode;
        if ([404, 429, 500, 502, 503, 529, 'refusal'].indexOf(code) < 0) throw e;   // not "overloaded / unavailable / declined"
        failures.push(models[i] + (code === 'refusal' ? ' declined' : ' returned ' + code));
        if (code === 404 || code === 'refusal') break;   // try the next model straight away
        if (attempt === 0 && i === 0) Utilities.sleep(2000);
      }
    }
  }
  if (failures.every(f => / declined$/.test(f))) return { reply: 'I can\'t help with that request. Please ask about outage data.', tools: [], provider: 'claude', model: models[models.length - 1], note: '' };
  throw new Error('Claude is busy or unavailable right now (' + failures.join('; ') + '). Please try again in a minute.');
}

/** Run from the editor to confirm the key works and see which Claude models it can use. */
function chat_listModels() {
  const key = chat_prop_('ANTHROPIC_API_KEY');
  if (!key) { Logger.log('No ANTHROPIC_API_KEY set.'); return; }
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/models?limit=100', { headers: { 'x-api-key': key, 'anthropic-version': CHAT_API_VERSION }, muteHttpExceptions: true });
  const j = JSON.parse(res.getContentText());
  if (j.error) { Logger.log('Error ' + res.getResponseCode() + ': ' + j.error.message); return; }
  (j.data || []).forEach(m => Logger.log(m.id + '  ' + (m.display_name || '')));
}

/* ---------- helpers ---------- */
function chat_prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function chat_model_() { return chat_prop_('CLAUDE_MODEL') || CHAT_MODEL; }
function chat_fallbacks_() {
  const prop = chat_prop_('CLAUDE_FALLBACK_MODELS');
  return prop ? prop.split(',').map(s => s.trim()).filter(Boolean) : CHAT_FALLBACK_MODELS;
}
function chat_requireSession_(sid) {
  if (!sid) throw new Error('Not signed in: the page could not find your session. Please log out and log in again.');
  if (typeof SS_ID !== 'undefined') {
    const name = (typeof SESSIONS_SHEET !== 'undefined') ? SESSIONS_SHEET : 'Sessions';
    const sh = SpreadsheetApp.openById(SS_ID).getSheetByName(name);
    if (sh && sh.getLastRow() > 0 && sh.getRange(1, 1, sh.getLastRow(), 1).createTextFinder(String(sid)).matchEntireCell(true).findNext()) return;
  }
  if (typeof getSession === 'function' && getSession(sid)) return;
  throw new Error('Not signed in: your session was not found. Please log out and log in again.');
}
function chat_fetch_(body) {
  const res = UrlFetchApp.fetch(CHAT_API_URL, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true,
    headers: { 'x-api-key': chat_prop_('ANTHROPIC_API_KEY'), 'anthropic-version': CHAT_API_VERSION, 'anthropic-beta': 'server-side-fallback-2026-07-01' }
  });
  const code = res.getResponseCode(), text = res.getContentText();
  if (code >= 300) {
    let msg = text; try { const j = JSON.parse(text); msg = (j.error && (j.error.message || j.error.type)) || text; } catch (e) {}
    const err = new Error('Claude API error ' + code + ': ' + String(msg).slice(0, 300));
    err.httpCode = code;
    throw err;
  }
  return JSON.parse(text);
}
function chat_tool_(D, trace, name, args) {
  const out = chatT_run_(D, name, args);
  const chart = out && out.chart ? out.chart : null, file = out && out.file ? out.file : null;
  trace.push({ name: name, args: args || {}, period: out && out.period ? out.period : null, error: out && out.error ? out.error : null, chart: chart, file: file });
  if (!chart && !file) return out;
  const forModel = Object.assign({}, out); delete forModel.chart; delete forModel.file;   // the page shows these; Claude gets a short summary
  forModel.shown_to_user = true;
  return forModel;
}

/* ---------- automatic chart ----------
 * If Claude answered from a trend, ranking, comparison or forecast without drawing a chart, add one from the same tool
 * call (same arguments, so the same figures). Single figures and short lists get none. Uses the chart tool in chatTools.gs.
 */
const CHAT_AUTO_CHART_RULES = [   // first match wins; minPoints = fewest bars/points worth charting
  { tool: 'forecast',         source: 'forecast',         minPoints: 1 },
  { tool: 'trip_summary',     source: 'trip_summary',     minPoints: 3, when: a => a.group_by === 'month' },
  { tool: 'reliability',      source: 'reliability',      minPoints: 5, when: a => !a.division && a.by_division },
  { tool: 'feeder_ranking',   source: 'feeder_ranking',   minPoints: 5 },
  { tool: 'repeat_faults',    source: 'repeat_faults',    minPoints: 5 },
  { tool: 'trip_summary',     source: 'trip_summary',     minPoints: 4, when: a => a.group_by && a.group_by !== 'none' && a.group_by !== 'month' },
  { tool: 'longest_outages',  source: 'longest_outages',  minPoints: 5 }
];
function chat_autoChart_(D, trace) {
  if (!CHAT_AUTO_CHARTS || trace.some(t => t.chart || t.file)) return;
  for (let r = 0; r < CHAT_AUTO_CHART_RULES.length; r++) {
    const rule = CHAT_AUTO_CHART_RULES[r];
    const call = trace.filter(t => t.name === rule.tool && !t.error && (!rule.when || rule.when(t.args || {}))).pop();
    if (!call) continue;
    const out = chatT_run_(D, 'chart', { source: rule.source, args: call.args || {} });
    if (!out || out.error || !out.chart) continue;
    const points = Math.max.apply(null, out.chart.series.map(sr => sr.values.filter(v => v != null).length));
    if (points < rule.minPoints) continue;
    trace.push({ name: 'chart', args: { source: rule.source, automatic: true }, period: out.period, error: null, chart: out.chart, file: null });
    return;
  }
}

/** "[Tools used for this answer: …]" for an earlier assistant message, from the tool list the page kept. */
function chat_toolNote_(tools) {
  const list = (Array.isArray(tools) ? tools : []).slice(0, 12).map(t => {
    const p = t && t.period, name = String(t && t.name || '').replace(/[^\w]/g, '');
    return name + (t.auto ? ' (automatic chart)' : '') + (p && p.from ? ' (' + String(p.division || 'All divisions').slice(0, 40) + ', ' + String(p.from).slice(0, 10) + ' to ' + String(p.to).slice(0, 10) + ')' : '');
  }).filter(Boolean);
  return list.length ? '[Tools used for this answer: ' + list.join('; ') + '. Their results are not repeated here.]' : '[No tools were used for this answer.]';
}

/** CHAT_SYSTEM plus today's date in Bhutan time. The date changes once a day, so prompt caching still works within a day. */
function chat_system_() {
  return CHAT_SYSTEM + '\nToday\'s date (Bhutan time): ' + Utilities.formatDate(new Date(), 'Asia/Thimphu', 'yyyy-MM-dd, EEEE') + '.';
}

/* ---------- Claude: manual tool-use loop on the Messages API ---------- */
function chat_claude_(h, D, trace, model) {
  const tools = chatT_allDefs_().map(d => ({ name: d.name, description: d.description, input_schema: d.parameters }));
  const messages = h.map(m => ({ role: m.role, content: m.text }));
  for (let round = 0; round <= CHAT_MAX_TOOL_ROUNDS; round++) {
    const body = {
      model: model,
      max_tokens: CHAT_MAX_TOKENS,
      system: chat_system_(),
      tools: tools,
      messages: messages,
      output_config: { effort: CHAT_EFFORT },
      cache_control: { type: 'ephemeral' }      // caches the system prompt, tools and history across the tool loop
    };
    if (!/haiku/.test(model)) body.fallbacks = 'default';   // server-side fallback if a safety classifier declines (Haiku has none: 400)
    const res = chat_fetch_(body);
    if (res.stop_reason === 'refusal') {   // a safety classifier declined; chat_send tries the next model (e.g. Haiku -> Sonnet)
      const err = new Error('Declined by ' + model); err.httpCode = 'refusal'; throw err;
    }
    const content = res.content || [];
    if (res.stop_reason !== 'tool_use') {
      const text = content.filter(b => b.type === 'text').map(b => b.text).join('');
      return res.stop_reason === 'max_tokens' ? text + '\n\n(Answer cut short. Please ask a narrower question.)' : text;
    }
    // Keep the assistant turn exactly as returned (thinking and tool_use blocks included), then answer every tool call.
    messages.push({ role: 'assistant', content: content });
    messages.push({ role: 'user', content: content.filter(b => b.type === 'tool_use').map(b => {
      const out = chat_tool_(D, trace, b.name, b.input);
      return { type: 'tool_result', tool_use_id: b.id, content: JSON.stringify(out), is_error: !!(out && out.error) };
    }) });
  }
  return 'I needed more steps than allowed to answer that. Please ask a narrower question.';
}
