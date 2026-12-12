/**
 * Earn4GNMS backend — Google Apps Script (bound to a Google Sheet)
 *  - saves / loads Investment Thesis records in the "Thesis" tab
 *  - calls the Gemini API for "Check Against Thesis"; the API key lives ONLY in Script Properties
 *
 * SETUP (about 10 minutes)
 *  1. Create a Google Sheet (e.g. "Earn4GNMS data"). Extensions > Apps Script. Delete the sample code, paste this file, Save.
 *  2. Project Settings (gear icon) > Script Properties > Add:
 *       GEMINI_API_KEY   = your key from Google AI Studio (aistudio.google.com)
 *       APP_TOKEN        = a long random password (setup() creates one for you if you skip this)
 *       GEMINI_MODEL     = optional; default is gemini-2.5-flash. Use a model name your key can access.
 *       MAX_CHECKS_PER_DAY = optional daily cap on AI checks (default 30)
 *  3. Select the function  setup  and click Run. Approve the permission prompts (Sheets + "connect to an external service").
 *     Open View > Logs: your APP_TOKEN is printed there if setup() created it.
 *  4. Deploy > New deployment > type: Web app > Execute as: Me > Who has access: Anyone > Deploy. Copy the Web app URL (ends with /exec).
 *     (Every later code change needs Deploy > Manage deployments > edit > New version.)
 *  5. In the app: Investment Thesis > "Google Sheet & AI backend" card: paste the URL and the APP_TOKEN > Save > Test connection.
 *
 * SECURITY: the web app is reachable by anyone who has the URL, so every request must carry APP_TOKEN; keep both private.
 * The Gemini key is never sent to the browser. Thesis text and position numbers sent for a check go to Google's Gemini API:
 * read Google's current terms for your key type (free-tier terms may allow Google to use submitted content) before sending real positions.
 */
var SHEET_NAME = 'Thesis';
// frontend record keys  ->  sheet columns (same order)
var KEYS = ['id', 'sy', 'why', 'val', 'rk', 'hp', 'inv', 'st', 'invP', 'tgt', 'rev', 'cat', 'ts', 'del', 'aiT', 'aiTs'];
var HEADERS = ['id', 'symbol', 'why_bought', 'valuation', 'key_risks', 'holding_period', 'invalidated_if', 'status',
  'invalidation_price', 'target_price', 'next_review', 'category', 'updated_at_ms', 'deleted', 'ai_text', 'ai_at_ms'];
var DEFAULT_MODEL = 'gemini-2.5-flash';
var MAX_FIELD = 1500;   // characters of each text field sent to Gemini
var MAX_CELL = 5000;    // characters stored per sheet cell

var SYSTEM_PROMPT = [
  'You are a personal "thesis-consistency and risk-reflection mirror" for a retail investor\'s OWN written notes.',
  'You are NOT a financial adviser and this is NOT investment, trading or SEBI-regulated advice.',
  '',
  'Do exactly these three things, using ONLY the numbers and text provided (if something is missing, say "not provided"; never invent company facts, news, financials, prices or dates):',
  '1) ALIGNMENT: say whether the current price / position (quantity, average cost, current price, P&L %, invalidation price, distance to it) and the investor\'s own "Invalidated if" conditions are consistent with their "Why bought" and "Holding period".',
  '2) VERIFY NEXT: list 2-3 concrete things for the investor to check themselves next (for example earnings trend, margins, debt, working capital, distribution per unit for an InvIT, tracking error for an ETF, or the price levels they set).',
  '3) STATUS REFLECTION: suggest one of "Intact", "Watch / Review" or "Invalidated" with 1-2 sentences of reasoning based only on the investor\'s own conditions. This reflects their notes; it is not a recommendation.',
  '',
  'Never tell the investor to buy, sell, hold, add, reduce, average, book profit or exit. Never give price targets, forecasts or return predictions.',
  'Format: plain text, about 150-200 words, with the short headings "Alignment", "Verify next", "Status reflection".',
  'Finish with exactly: Personal discipline check only - not financial advice.'
].join('\n');

/* ---------- helpers ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function fail_(m) { return out_({ ok: false, error: String(m) }); }
function model_() { return props_().getProperty('GEMINI_MODEL') || DEFAULT_MODEL; }
function str_(v, n) { v = (v === null || v === undefined) ? '' : String(v); return v.length > n ? v.substring(0, n) : v; }

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(SHEET_NAME); }
  if (sh.getLastRow() < 1) { sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]); }
  return sh;
}

function readAll_() {
  var sh = sheet_(), last = sh.getLastRow();
  if (last < 2) return [];
  var rows = sh.getRange(2, 1, last - 1, KEYS.length).getValues(), res = [];
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] === '' || rows[i][0] === null) continue;
    var o = {};
    for (var k = 0; k < KEYS.length; k++) o[KEYS[k]] = String(rows[i][k] === null ? '' : rows[i][k]);
    res.push(o);
  }
  return res;
}

function toRow_(r) {
  var row = [];
  for (var k = 0; k < KEYS.length; k++) {
    var v = r[KEYS[k]];
    if (KEYS[k] === 'del') v = (v === true || String(v).toLowerCase() === 'true') ? 'true' : 'false';
    row.push(str_(v, MAX_CELL));
  }
  return row;
}

function writeAll_(records) {
  var sh = sheet_(), last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  if (!records.length) return;
  var rows = records.map(toRow_);
  var rng = sh.getRange(2, 1, rows.length, HEADERS.length);
  rng.setNumberFormat('@');          // keep dates / numbers as plain text so Sheets does not convert them
  rng.setValues(rows);
}

function upsert_(rec) {
  if (!rec || rec.id === undefined || rec.id === '') throw new Error('Record without id');
  var sh = sheet_(), last = sh.getLastRow(), rowNo = -1;
  if (last >= 2) {
    var ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === String(rec.id)) { rowNo = i + 2; break; } }
  }
  if (rowNo < 0) rowNo = Math.max(last, 1) + 1;
  var rng = sh.getRange(rowNo, 1, 1, HEADERS.length);
  rng.setNumberFormat('@');
  rng.setValues([toRow_(rec)]);
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return out_(fn()); } finally { lock.releaseLock(); }
}

/* ---------- one-time setup ---------- */
function setup() {
  sheet_();
  var p = props_();
  if (!p.getProperty('APP_TOKEN')) {
    p.setProperty('APP_TOKEN', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
    Logger.log('APP_TOKEN created: ' + p.getProperty('APP_TOKEN'));
  } else {
    Logger.log('APP_TOKEN already set.');
  }
  Logger.log(p.getProperty('GEMINI_API_KEY') ? 'GEMINI_API_KEY is set.' : 'GEMINI_API_KEY is NOT set: add it in Project Settings > Script Properties.');
  Logger.log('Gemini model: ' + model_());
}

/* ---------- web app entry points ---------- */
function doGet(e) {
  var a = (e && e.parameter && e.parameter.action) || 'ping';
  if (a === 'ping') return out_({ ok: true, service: 'Earn4GNMS backend', time: new Date().toISOString() });
  if (a === 'load') {   // convenience only; the app itself uses POST so the token is not in the URL
    var t = props_().getProperty('APP_TOKEN');
    if (!t || e.parameter.token !== t) return fail_('Unauthorized');
    return out_({ ok: true, records: readAll_() });
  }
  return fail_('Use POST for this action');
}

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var token = props_().getProperty('APP_TOKEN');
    if (!token) return fail_('APP_TOKEN is not set in Script Properties. Run setup() once.');
    if (req.token !== token) return fail_('Unauthorized (wrong token).');
    switch (req.action) {
      case 'ping':
        return out_({ ok: true, sheet: !!sheet_(), gemini: !!props_().getProperty('GEMINI_API_KEY'), model: model_(), time: new Date().toISOString() });
      case 'load':
        return out_({ ok: true, records: readAll_() });
      case 'upsert':
        return withLock_(function () { upsert_(req.record); return { ok: true }; });
      case 'saveAll':
        if (!Array.isArray(req.records)) return fail_('records must be an array');
        return withLock_(function () { writeAll_(req.records); return { ok: true, saved: req.records.length }; });
      case 'check':
        return out_(check_(req.payload));
      default:
        return fail_('Unknown action');
    }
  } catch (err) {
    return fail_((err && err.message) || err);
  }
}

/* ---------- Gemini: "Check Against Thesis" ---------- */
function todayKey_() { return 'CHK_' + Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyyMMdd'); }

function check_(payload) {
  var p = props_();
  var key = p.getProperty('GEMINI_API_KEY');
  if (!key) return { ok: false, error: 'GEMINI_API_KEY is not set in Script Properties.' };
  if (!payload || !payload.thesis) return { ok: false, error: 'Missing thesis in request.' };

  var cap = parseInt(p.getProperty('MAX_CHECKS_PER_DAY') || '30', 10), used = parseInt(p.getProperty(todayKey_()) || '0', 10);
  if (used >= cap) return { ok: false, error: 'Daily AI-check limit reached (' + cap + '). Try again tomorrow or raise MAX_CHECKS_PER_DAY.' };

  var t = payload.thesis, pos = payload.position || null;
  var input = {
    today: str_(payload.today, 20),
    thesis: {
      symbol: str_(t.symbol, 40), status_set_by_investor: str_(t.status, 30), category: str_(t.category, 40),
      why_bought: str_(t.why, MAX_FIELD), valuation_assumptions: str_(t.valuation, MAX_FIELD), key_risks: str_(t.risks, MAX_FIELD),
      holding_period: str_(t.holdingPeriod, 200), invalidated_if: str_(t.invalidatedIf, MAX_FIELD),
      invalidation_price: t.invalidationPrice || 'not provided', target_price: t.targetPrice || 'not provided', next_review: str_(t.nextReview, 40) || 'not provided'
    },
    position: pos ? {
      quantity: pos.qty, average_cost: pos.avgCost, current_price: pos.cmp === null || pos.cmp === undefined ? 'not available' : pos.cmp,
      price_date: str_(pos.cmpDate, 20), unrealized_pnl_percent: pos.pnlPct === null || pos.pnlPct === undefined ? 'not available' : pos.pnlPct,
      distance_to_invalidation_percent: pos.distToInvalidationPct === null || pos.distToInvalidationPct === undefined ? 'not provided' : pos.distToInvalidationPct
    } : 'not currently held / not provided'
  };

  var body = {
    systemInstruction: { parts: [{ text: SYSTEM_PROMPT }] },
    contents: [{ role: 'user', parts: [{ text: 'Investor notes and position (JSON):\n' + JSON.stringify(input) }] }],
    generationConfig: { temperature: 0.3, maxOutputTokens: 900 }
  };
  var url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model_()) + ':generateContent';
  var resp = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(body),
    headers: { 'x-goog-api-key': key }, muteHttpExceptions: true
  });
  var code = resp.getResponseCode(), txt = resp.getContentText(), j;
  try { j = JSON.parse(txt); } catch (e) { j = null; }
  if (code !== 200) {
    var msg = (j && j.error && j.error.message) ? j.error.message : ('HTTP ' + code);
    return { ok: false, error: 'Gemini error: ' + msg };
  }
  var cand = j && j.candidates && j.candidates[0];
  var parts = cand && cand.content && cand.content.parts;
  var text = parts ? parts.map(function (x) { return x.text || ''; }).join('').trim() : '';
  if (!text) {
    var why = (j && j.promptFeedback && j.promptFeedback.blockReason) ? ('blocked: ' + j.promptFeedback.blockReason) : 'empty answer';
    return { ok: false, error: 'Gemini returned no text (' + why + ').' };
  }
  // light guard: the model must not give directives; flag if it slipped
  if (/\b(you should|i recommend|consider|go ahead and)\s+(buy|sell|hold|add|reduce|exit|book)\b|\b(buy more|sell now|book profit|exit the position)\b/i.test(text)) {
    text += '\n\n[Note: the wording above may read like an instruction. Treat it only as a reflection on your own notes.]';
  }
  p.setProperty(todayKey_(), String(used + 1));
  return { ok: true, text: text, model: model_(), ts: Date.now() };
}
