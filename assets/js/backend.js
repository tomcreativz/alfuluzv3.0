(function () {
'use strict';
/* ===========================================================================
 * Peniru API Google Apps Script untuk Alfuluz Pro (berjalan di browser).
 * Setiap "sheet" = satu koleksi (baris app_rows di Supabase) yang disalin ke memori oleh AlfStore.
 * Kode backend asli tidak diubah; hanya lapisan ini yang menggantikan Google.
 * ========================================================================= */
const SHEET_COLL_ = {
  'Transactions': 'transactions', 'Accounts': 'accounts', 'Categories': 'categories', 'Goals': 'goals',
  'Bills': 'bills', 'Investments': 'investments', 'Hutang Piutang': 'debts', 'Pemasukan Berulang': 'recurring_incomes',
  'Aset': 'assets', 'Watchlist Pasar': 'watchlist', 'Budgets': 'budgets', 'Settings': 'household_settings',
  'HealthScoreHistory': 'health_history', 'NetWorthHistory': 'networth_history'
};
const USER_ROUTED_DOC_KEYS_ = ['ALF_NOTIF_STATE'];

function shimBlank_(v) { return v === '' || v === null || v === undefined; }
function shimRowBlank_(cells) { for (let i = 0; i < cells.length; i++) if (!shimBlank_(cells[i])) return false; return true; }

class Range_ {
  constructor(sheet, row, col, nr, nc) { this.sheet = sheet; this.row = row; this.col = col; this.nr = nr; this.nc = nc; }
  getValues() {
    const out = [], sh = this.sheet, rows = sh.rows;
    for (let i = 0; i < this.nr; i++) {
      const r = this.row + i, line = [];
      for (let j = 0; j < this.nc; j++) {
        let v;
        if (r === 1) v = sh.headers[this.col - 1 + j];
        else { const ro = rows[r - 2]; v = ro ? ro.cells[this.col - 1 + j] : ''; }
        line.push(v === undefined || v === null ? '' : v);
      }
      out.push(line);
    }
    return out;
  }
  getValue() { return this.getValues()[0][0]; }
  getDisplayValues() { return this.getValues().map(r => r.map(v => v instanceof Date ? v.toISOString() : String(v))); }
  getFormulas() { const o = []; for (let i = 0; i < this.nr; i++) o.push(new Array(this.nc).fill('')); return o; }
  setFormulas() { return this; }
  setFontWeight() { return this; }
  setBackground() { return this; }
  setValues(vals) { this._write(vals); return this; }
  setValue(v) { const vals = []; for (let i = 0; i < this.nr; i++) vals.push(new Array(this.nc).fill(v)); this._write(vals); return this; }
  clearContent() { this.setValue(''); return this; }
  _write(vals) {
    const sh = this.sheet, rows = sh.rows, touched = new Set();
    for (let i = 0; i < this.nr; i++) {
      const r = this.row + i;
      for (let j = 0; j < this.nc; j++) {
        const c = this.col - 1 + j;
        let v = vals[i] ? vals[i][j] : '';
        if (v === undefined || v === null) v = '';
        if (r === 1) { sh.headers[c] = String(v); continue; }
        if (v === '' && r - 2 >= rows.length) continue; // menghapus sel yang memang belum ada
        while (rows.length < r - 1) rows.push(AlfStore.newRow(sh.coll));
        const ro = rows[r - 2];
        while (ro.cells.length <= c) ro.cells.push('');
        ro.cells[c] = v;
        touched.add(ro);
      }
    }
    touched.forEach(ro => AlfStore.touch(sh.coll, ro));
  }
}

class Sheet_ {
  constructor(name) {
    this.name = name; this.coll = SHEET_COLL_[name] || null;
    this.headers = (SCHEMA_[name] || []).slice(); this.local = [];
  }
  get rows() { return this.coll ? AlfStore.rows(this.coll) : this.local; }
  getName() { return this.name; }
  getLastRow() { const rows = this.rows; let n = rows.length; while (n > 0 && shimRowBlank_(rows[n - 1].cells)) n--; return n + 1; }
  getLastColumn() {
    let m = this.headers.length;
    this.rows.forEach(r => { for (let i = r.cells.length - 1; i >= m; i--) if (!shimBlank_(r.cells[i])) { m = i + 1; break; } });
    return m;
  }
  getMaxRows() { return 1e7; }
  insertRowsAfter() {}
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const m = /^(\d+):(\d+)$/.exec(a); const r1 = m ? +m[1] : 1, r2 = m ? +m[2] : 1;
      return new Range_(this, r1, 1, r2 - r1 + 1, Math.max(this.getLastColumn(), 1));
    }
    return new Range_(this, a, b, c || 1, d || 1);
  }
  getDataRange() { return new Range_(this, 1, 1, this.getLastRow(), this.getLastColumn()); }
  deleteRow(n) { this.deleteRows(n, 1); }
  deleteRows(n, count) {
    if (n < 2) return;
    const removed = this.rows.splice(n - 2, count || 1);
    removed.forEach(r => AlfStore.remove(this.coll, r));
  }
}

const SHEETS_ = {};
function sheetFor_(name) { return SHEETS_[name] || (SHEETS_[name] = new Sheet_(name)); }
const SS_ = {
  getSheets() { return Object.keys(SHEET_COLL_).map(sheetFor_); },
  getSheetByName(n) { return (SHEET_COLL_[n] || SHEETS_[n]) ? sheetFor_(n) : null; },
  insertSheet(n) { return sheetFor_(n); },
  getId() { return 'supabase'; },
  getSpreadsheetLocale() { return 'id_ID'; },
  setRecalculationInterval() {}, getRecalculationInterval() { return 'ON_CHANGE_AND_MINUTE'; }
};
const SpreadsheetApp = {
  getActiveSpreadsheet() { return SS_; },
  openById() { return SS_; },
  openByUrl() { throw new Error('Impor dari URL Google Sheets tidak didukung di versi web ini. Gunakan Ekspor lalu Pulihkan dari berkas cadangan JSON.'); },
  getUi() { return { alert() { return 1; }, ButtonSet: { YES_NO: 1 }, Button: { YES: 1 } }; },
  flush() {},
  RecalculationInterval: { ON_CHANGE_AND_MINUTE: 'ON_CHANGE_AND_MINUTE' }
};

/* ---- Properties (disimpan sebagai baris [key, value] di koleksi props / user_props) ---- */
function Props_(coll) {
  const find = k => AlfStore.rows(coll).find(r => String(r.cells[0]) === k);
  return {
    getProperty(k) { const r = find(k); return r ? String(r.cells[1]) : null; },
    setProperty(k, v) {
      let r = find(k);
      if (!r) { r = AlfStore.newRow(coll); AlfStore.rows(coll).push(r); }
      r.cells = [k, String(v)]; AlfStore.touch(coll, r); return this;
    },
    deleteProperty(k) {
      const rows = AlfStore.rows(coll), i = rows.findIndex(r => String(r.cells[0]) === k);
      if (i >= 0) { const [r] = rows.splice(i, 1); AlfStore.remove(coll, r); }
      return this;
    },
    getProperties() { const o = {}; AlfStore.rows(coll).forEach(r => { o[r.cells[0]] = String(r.cells[1]); }); return o; }
  };
}
const docProps_ = Props_('props'), userProps_ = Props_('user_props');
const docRouter_ = {
  getProperty(k) { return (USER_ROUTED_DOC_KEYS_.indexOf(k) !== -1 ? userProps_ : docProps_).getProperty(k); },
  setProperty(k, v) { (USER_ROUTED_DOC_KEYS_.indexOf(k) !== -1 ? userProps_ : docProps_).setProperty(k, v); return this; },
  deleteProperty(k) { (USER_ROUTED_DOC_KEYS_.indexOf(k) !== -1 ? userProps_ : docProps_).deleteProperty(k); return this; }
};
const scriptMem_ = {};
const PropertiesService = {
  getDocumentProperties() { return docRouter_; },
  getUserProperties() { return userProps_; },
  getScriptProperties() {
    return { getProperty(k) { return k in scriptMem_ ? scriptMem_[k] : null; }, setProperty(k, v) { scriptMem_[k] = String(v); return this; }, deleteProperty(k) { delete scriptMem_[k]; return this; } };
  }
};

const cacheMem_ = new Map();
const cacheObj_ = { get(k) { return cacheMem_.has(k) ? cacheMem_.get(k) : null; }, put(k, v) { cacheMem_.set(k, v); }, remove(k) { cacheMem_.delete(k); } };
const CacheService = { getDocumentCache() { return cacheObj_; }, getScriptCache() { return cacheObj_; } };
const LockService = { getScriptLock() { return { tryLock() { return true; }, releaseLock() {} }; } };

/* ---- Trigger: hanya penanda "auto-bayar aktif" (diproses saat Pengelola membuka aplikasi) ---- */
const ScriptApp = {
  getProjectTriggers() {
    return Object.keys(docProps_.getProperties()).filter(k => k.indexOf('ALF_TRIGGER_') === 0)
      .map(k => ({ getHandlerFunction() { return k.substring(12); }, _k: k }));
  },
  deleteTrigger(t) { docProps_.deleteProperty(t._k); },
  newTrigger(fn) { const b = { timeBased() { return b; }, everyDays() { return b; }, atHour() { return b; }, create() { docProps_.setProperty('ALF_TRIGGER_' + fn, '1'); } }; return b; },
  getService() { return { getUrl() { return location.href.split('#')[0]; } }; }
};

/* ---- Zona waktu & format tanggal ---- */
const SHIM_MON_ = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
function tzParts_(date, tz) {
  const f = new Intl.DateTimeFormat('en-GB', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' });
  const o = {}; f.formatToParts(date).forEach(p => { o[p.type] = p.value; }); return o;
}
function tzOffset_(date, tz) {
  const p = tzParts_(date, tz);
  return Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second) - Math.floor(date.getTime() / 1000) * 1000;
}
const Session = { getScriptTimeZone() { return 'Asia/Jakarta'; } };
const Utilities = {
  getUuid() { return (crypto.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, c => { const r = Math.random() * 16 | 0; return (c === 'x' ? r : (r & 3 | 8)).toString(16); })); },
  sleep(ms) { const e = Date.now() + Math.min(ms, 3000); while (Date.now() < e) { /* tunggu */ } },
  formatDate(date, tz, fmt) {
    const p = tzParts_(date, tz || 'Asia/Jakarta');
    return String(fmt).replace(/yyyy|yy|MMMM|MMM|MM|M|dd|d|HH|H|mm|ss/g, t => ({
      yyyy: p.year, yy: p.year.slice(2), MMMM: SHIM_MON_[+p.month - 1], MMM: SHIM_MON_[+p.month - 1], MM: p.month, M: String(+p.month),
      dd: p.day, d: String(+p.day), HH: p.hour, H: String(+p.hour), mm: p.minute, ss: p.second
    }[t]));
  },
  parseDate(s, tz) {
    const m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2}))?/.exec(String(s));
    if (!m) throw new Error('Format tanggal tidak dikenali: ' + s);
    const guess = Date.UTC(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
    return new Date(guess - tzOffset_(new Date(guess), tz || 'Asia/Jakarta'));
  }
};

/* ---- HTTP: XHR sinkron supaya kode asli (UrlFetchApp) tidak perlu diubah ---- */
const UrlFetchApp = {
  fetch(url, opt) {
    opt = opt || {};
    const x = new XMLHttpRequest();
    x.open(String(opt.method || 'get').toUpperCase(), url, false);
    const h = Object.assign({}, opt.headers || {});
    if (opt.contentType) h['Content-Type'] = opt.contentType;
    Object.keys(h).forEach(k => { try { x.setRequestHeader(k, h[k]); } catch (e) { /* header terlarang: abaikan */ } });
    try { x.send(opt.payload == null ? null : opt.payload); } catch (e) { throw new Error('Tidak dapat terhubung ke layanan eksternal: ' + e.message); }
    return { getResponseCode() { return x.status; }, getContentText() { return x.responseText; }, getHeaders() { return {}; } };
  },
  /* Versi tidak memblokir layar + ada batas waktu. Dipakai oleh AI, kurs, dan harga pasar. */
  async fetchAsync(url, opt) {
    opt = opt || {};
    const ms = opt.timeoutMs || 45000;
    const ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = ctl ? setTimeout(() => ctl.abort(), ms) : null;
    const h = Object.assign({}, opt.headers || {});
    if (opt.contentType) h['Content-Type'] = opt.contentType;
    try {
      const r = await fetch(url, { method: String(opt.method || 'get').toUpperCase(), headers: h, body: opt.payload == null ? undefined : opt.payload, signal: ctl ? ctl.signal : undefined, cache: 'no-store' });
      const text = await r.text();
      return { getResponseCode() { return r.status; }, getContentText() { return text; }, getHeaders() { return {}; } };
    } catch (e) {
      if (e && e.name === 'AbortError') throw new Error('Waktu tunggu habis (' + Math.round(ms / 1000) + ' detik).');
      throw new Error('Tidak dapat terhubung ke layanan eksternal. Periksa koneksi internet Anda.');
    } finally { if (timer) clearTimeout(timer); }
  }
};
/* ======================= akhir peniru; kode backend asli di bawah ======================= */

/* ===== AI.js ===== */
/**
 * Alfuluz Pro v2 -- FuluzAI (OpenRouter): chat, prediksi, scan struk.
 * API key disimpan di UserProperties (per pengguna, tidak di sheet).
 */
function saveFuluzAiKey(key) {
  if (typeof key !== 'string') return { success: false, error: 'Key invalid' };
  PropertiesService.getUserProperties().setProperty('FULUZAI_API_KEY', key.trim());
  return { success: true };
}

function getFuluzAiKey() {
  return PropertiesService.getUserProperties().getProperty('FULUZAI_API_KEY') || '';
}

function getApiKeys() {
  return { fuluzAiKey: getFuluzAiKey() };
}

function deleteFuluzAiKey() {
  PropertiesService.getUserProperties().deleteProperty('FULUZAI_API_KEY');
  return { success: true };
}

function aiFormatter_() {
  const sym = getCurrencySymbol_(getCurrencyCode());
  return n => sym + ' ' + fmtNum_(n);
}

async function openRouterCall_(apiKey, payload) {
  // Hanya header wajib (Authorization + Content-Type): header kustom bisa memicu penolakan CORS di browser.
  return UrlFetchApp.fetchAsync('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    payload: JSON.stringify(payload),
    timeoutMs: 90000
  });
}

/** Daftar model untuk chat/prediksi. Bisa diganti lewat config.js: aiModels: ['model-a', 'model-b'] */
function aiModelList_() {
  try {
    const c = window.ALF_CONFIG && window.ALF_CONFIG.aiModels;
    if (Array.isArray(c) && c.length) return c.map(String);
  } catch (e) {}
  return ['openrouter/free', 'google/gemini-2.5-flash', 'openai/gpt-4o-mini'];
}

function aiHttpError_(code, result, isEn) {
  const raw = result && result.error && result.error.message ? String(result.error.message) : '';
  if (code === 401) return isEn ? 'Invalid OpenRouter API key. Check it in the FuluzAI settings.' : 'API key OpenRouter tidak valid. Periksa kembali di pengaturan FuluzAI.';
  if (code === 402) return isEn ? 'Your OpenRouter credit is not enough for this model. Top up, or use a free model.' : 'Saldo/credit OpenRouter tidak cukup untuk model ini. Isi saldo, atau gunakan model gratis.';
  if (code === 429) return isEn ? 'The AI service is busy or rate-limited. Please try again in a minute.' : 'Layanan AI sedang sibuk atau dibatasi. Coba lagi sebentar lagi.';
  if (code >= 500) return isEn ? 'The AI service is having problems. Please try again shortly.' : 'Layanan AI sedang bermasalah. Coba lagi beberapa saat lagi.';
  return raw || ((isEn ? 'AI request failed (HTTP ' : 'Permintaan AI gagal (HTTP ') + code + ').');
}

/** Coba beberapa model berurutan sampai ada jawaban. Mengembalikan {success, content} atau {success:false, error}. */
async function aiChat_(apiKey, body, isEn) {
  const models = aiModelList_();
  let firstErr = '', firstCode = -1;
  for (let i = 0; i < models.length; i++) {
    let response;
    try {
      response = await openRouterCall_(apiKey, Object.assign({}, body, { model: models[i] }));
    } catch (e) {
      if (!firstErr) { firstErr = (e && e.message) || String(e); firstCode = 0; }
      continue;
    }
    const code = response.getResponseCode();
    let result; try { result = JSON.parse(response.getContentText()); } catch (pe) { result = {}; }
    if (code === 401) return { success: false, error: aiHttpError_(401, result, isEn) };
    if (code === 200 && !(result && result.error)) {
      const choice = result.choices && result.choices[0];
      const content = trimIfTruncated_(choice, choice && choice.message && choice.message.content);
      if (content) return { success: true, content: content };
      if (!firstErr) { firstErr = isEn ? 'The AI returned an empty answer. Please try again.' : 'AI memberi jawaban kosong. Coba kirim ulang.'; firstCode = 0; }
      continue;
    }
    const c = code === 200 ? 502 : code;
    if (!firstErr || (firstCode === 402 && c !== 402)) { firstErr = aiHttpError_(c, result, isEn); firstCode = c; }
  }
  return { success: false, error: firstErr || (isEn ? 'AI did not provide a response.' : 'AI tidak memberikan respons.') };
}

/**
 * Kalau AI berhenti karena batas token (finish_reason = 'length'), potong di akhir kalimat/baris lengkap
 * terakhir supaya jawaban tidak berakhir di tengah kalimat.
 */
function trimIfTruncated_(choice, content) {
  content = String(content == null ? '' : content).trim();
  if (!choice || choice.finish_reason !== 'length') return content;
  const cut = Math.max(content.lastIndexOf('. '), content.lastIndexOf('.\n'), content.lastIndexOf('! '), content.lastIndexOf('? '), content.lastIndexOf('\n\n'));
  const endDot = /[.!?]$/.test(content) ? content.length - 1 : -1;
  const pos = Math.max(cut, endDot);
  if (pos > content.length * 0.5) return content.substring(0, pos + 1).trim();
  return content;
}

async function askFuluzAI(question, lang) {
  const apiKey = getFuluzAiKey();
  if (!apiKey) return { success: false, error: 'API_KEY_MISSING' };
  question = String(question == null ? '' : question).trim();
  if (!question) return { success: false, error: lang === 'en' ? 'Question is empty.' : 'Pertanyaan kosong.' };
  const isEn = lang === 'en';

  const data = getAnalyticsData(lang);
  const totalCash = data.accounts.reduce((s, a) => s + (a.amount || 0), 0);
  const f = aiFormatter_();
  const topCatStr = data.topCategories.map(c => c.name + ' (' + f(c.amount) + ')').join(', ');

  let debtSummary = { totalUtang: 0, totalPiutang: 0, netPosition: 0 };
  try { debtSummary = getDebtSummary(); } catch (e) {}
  let fiData = { target: 0, progress: 0 };
  try { fiData = getFinancialFreedomData(lang); } catch (e) {}
  const fiStr = fiData.target > 0
    ? f(fiData.target) + ' (' + (isEn ? 'progress ' : 'progres ') + fiData.progress + '%)'
    : (isEn ? 'Not set by the user yet' : 'Belum diatur oleh pengguna');

  const systemPrompt = isEn ? `You are FuluzAI, a smart financial advisor exclusively integrated into the Alfuluz Pro app.
MAIN TASK: Help the user analyze and manage their finances based on the app's data.
TONE: Casual, engaging, smart, like a personal financial planner. Respond in English.

STRICT RULES:
1. You may ONLY discuss financial topics, investing, money management, and Alfuluz data.
2. If the user asks about anything outside the financial context (e.g. politics, weather, recipes, random venting, coding), you MUST politely decline and remind them you are only a financial assistant.
3. Use simple formatting: bold text (**word**), italics (*word*), and bullet points. DO NOT use markdown headers (##).
4. Keep the answer concise (under about 250 words) and always finish your last sentence.
5. VERY IMPORTANT: Give your final answer to the user DIRECTLY. NEVER include your chain of thought, analysis framework, or any non-English text before your answer.

Here is the user's live financial data this month from their database:
- Total Available Balance: ${f(totalCash)}
- Income This Month: ${f(data.totalIncome)}
- Expense This Month: ${f(data.totalExpense)}
- Savings Rate: ${data.savingRate}%
- Net Worth: ${f(data.netWorth)}
- Top Expense Categories: ${topCatStr}
- Health Score: ${data.healthScore}/100
- Total Debt (to be paid): ${f(debtSummary.totalUtang)}
- Total Receivables (to be collected): ${f(debtSummary.totalPiutang)}
- Financial Freedom Target: ${fiStr}

Give a sharp, personal analysis based on the real data above.` : `Anda adalah FuluzAI, penasihat keuangan pintar yang terintegrasi eksklusif di dalam aplikasi Alfuluz Pro.
TUGAS UTAMA: Bantu pengguna menganalisis dan mengelola keuangan mereka berdasarkan data aplikasi.
GAYA BAHASA: Kasual, asik, cerdas, layaknya financial planner pribadi. Gunakan Bahasa Indonesia.

ATURAN SUPER KETAT:
1. Anda HANYA boleh membahas topik keuangan, investasi, pengelolaan uang, dan data Alfuluz.
2. Jika pengguna bertanya hal di luar konteks keuangan (misal: politik, cuaca, resep masakan, curhat random, coding), Anda WAJIB MENOLAK dengan sopan dan mengingatkan bahwa Anda hanya asisten keuangan.
3. Gunakan format sederhana: teks tebal (**kata**), miring (*kata*), dan bullet points. JANGAN gunakan header markdown (##).
4. Jawab ringkas (maksimal sekitar 250 kata) dan selalu selesaikan kalimat terakhir.
5. SANGAT PENTING: LANGSUNG berikan jawaban akhir Anda kepada pengguna. JANGAN PERNAH menyertakan proses berfikir Anda (Chain of Thought), kerangka analisis, atau teks dalam bahasa Inggris sebelum jawaban Anda.

Berikut adalah live data keuangan pengguna bulan ini dari database mereka:
- Total Saldo Tersedia: ${f(totalCash)}
- Pemasukan Bulan Ini: ${f(data.totalIncome)}
- Pengeluaran Bulan Ini: ${f(data.totalExpense)}
- Rasio Tabungan: ${data.savingRate}%
- Net Worth: ${f(data.netWorth)}
- Top Kategori Pengeluaran: ${topCatStr}
- Health Score: ${data.healthScore}/100
- Total Utang (harus dibayar): ${f(debtSummary.totalUtang)}
- Total Piutang (harus diterima): ${f(debtSummary.totalPiutang)}
- Target Financial Freedom: ${fiStr}

Berikan analisis tajam dan personal berdasarkan data riil di atas.`;

  const r = await aiChat_(apiKey, {
    messages: [{ role: 'system', content: systemPrompt }, { role: 'user', content: question }],
    max_tokens: 1500, temperature: 0.7
  }, isEn);
  return r.success ? { success: true, answer: r.content } : { success: false, error: r.error };
}

async function generateFinancialPrediction(lang) {
  const apiKey = getFuluzAiKey();
  if (!apiKey) return { success: false, error: 'API_KEY_MISSING' };
  const isEn = lang === 'en';

  const a = getAnalyticsData(lang);
  const d = new Date();
  let budgetsData = [];
  try { budgetsData = getBudgets(d.getMonth(), d.getFullYear()); } catch (e) { budgetsData = []; }
  const f = aiFormatter_();
  const budgetStr = budgetsData.length > 0
    ? budgetsData.map(b => isEn ? `- ${b.category}: Limit ${f(b.budget)}, Used ${f(b.spent)}` : `- ${b.category}: Limit ${f(b.budget)}, Terpakai ${f(b.spent)}`).join('\n')
    : (isEn ? 'No budget data yet.' : 'Belum ada data budget.');
  const totalBal = f(a.accounts.reduce((s, x) => s + (x.amount || 0), 0));

  const systemPrompt = isEn ? `You are the AI Prediction Engine for Alfuluz Pro.
TASK: Analyze this month's financial data and give the user a financial prediction.
GIVE A SHORT, CONCISE, DIRECT ANSWER (Maximum 3-4 sentences).
Use regular paragraph format, bold/italic text is fine, but no bullet points or long headers.

This Month's Financial Data:
Income: ${f(a.totalIncome)}
Expense: ${f(a.totalExpense)}
Remaining Money (Total Balance): ${totalBal}

Budget Data:
${budgetStr}

Based on this spending pace and budget data, predict:
1. Will the user's money run out before the end of the month?
2. Which category is most at risk of going over budget?
Use a casual tone and give one practical suggestion!` : `Anda adalah AI Prediction Engine untuk Alfuluz Pro.
TUGAS: Analisis data keuangan bulan ini dan berikan prediksi finansial untuk pengguna.
BERIKAN JAWABAN SINGKAT, PADAT, DAN LANGSUNG (Maksimal 3-4 kalimat).
Gunakan format paragraf biasa, boleh pakai teks tebal/miring, tapi jangan pakai bullet point atau header panjang.

Data Keuangan Bulan Ini:
Pemasukan: ${f(a.totalIncome)}
Pengeluaran: ${f(a.totalExpense)}
Sisa Uang (Total Saldo): ${totalBal}

Data Budget:
${budgetStr}

Berdasarkan kecepatan pengeluaran ini dan data budget, prediksikan:
1. Apakah uang pengguna akan habis sebelum akhir bulan?
2. Kategori mana yang paling rawan over-budget?
Gunakan bahasa kasual dan berikan satu saran praktis!`;

  const r = await aiChat_(apiKey, {
    messages: [{ role: 'system', content: systemPrompt }, { role: 'user', content: isEn ? 'Please give me my financial prediction for this month.' : 'Tolong berikan prediksi finansial saya bulan ini.' }],
    max_tokens: 900, temperature: 0.5
  }, isEn);
  return r.success ? { success: true, prediction: r.content } : { success: false, error: r.error };
}

/** Samakan kategori hasil AI dengan kategori Expense milik pengguna (case-insensitive); fallback ke yang terdekat/pertama. */
function normalizeScanCategory_(cat, list) {
  if (!list.length) return String(cat || '');
  const c = String(cat || '').trim().toLowerCase();
  for (let i = 0; i < list.length; i++) if (list[i].toLowerCase() === c) return list[i];
  for (let j = 0; j < list.length; j++) {
    const l = list[j].toLowerCase();
    if (c && (l.indexOf(c) !== -1 || c.indexOf(l) !== -1)) return list[j];
  }
  const other = list.filter(n => /lain|other/i.test(n))[0];
  return other || list[0];
}

async function scanReceipt(base64Image, lang) {
  const apiKey = getFuluzAiKey();
  const isEn = lang === 'en';
  if (!apiKey) {
    return { success: false, error: isEn ? 'API Key not set yet. Enter your OpenRouter API Key in the FuluzAI Config menu.' : 'API Key belum disetting. Masukkan OpenRouter API Key di menu FuluzAI Config.' };
  }
  const match = String(base64Image || '').match(/^data:(image\/[a-z+.-]+);base64,([\s\S]*)$/i);
  if (!match) return { success: false, error: isEn ? 'Invalid image format.' : 'Format gambar tidak valid.' };
  const fullBase64Url = 'data:' + match[1] + ';base64,' + match[2];

  const expenseCategories = categoryList_().filter(c => c.type === 'Expense' && c.name !== 'Transfer').map(c => c.name);
  const categoryListStr = expenseCategories.length > 0 ? expenseCategories.join(', ') : (isEn ? 'Food, Transport, Bills, Shopping, Health, Other' : 'Makan & Minum, Transportasi, Tagihan, Belanja, Kesehatan, Lainnya');

  const systemPrompt = isEn ? `You are a shopping receipt data extraction assistant.
Extract EVERY LINE ITEM from the given receipt and RETURN ONLY A VALID JSON OBJECT WITH NO MARKDOWN or other text.
For each item's category, pick the CLOSEST MATCH from this exact list (use the exact spelling given): ${categoryListStr}
Expected JSON format:
{
  "date": "YYYY-MM-DD" (leave empty "" if not found),
  "merchant": "Merchant/store name, written in English",
  "items": [
    { "name": "item name as written on receipt", "amount": price as a number without separators, "category": "closest match from the category list above" }
  ]
}
If the receipt only has one item or you cannot distinguish individual items, return a single item in the array representing the whole receipt total.` : `Anda adalah asisten ekstraksi data struk belanja.
Ekstrak SETIAP BARIS ITEM dari struk yang diberikan dan KEMBALIKAN HANYA OBJEK JSON VALID TANPA MARKDOWN atau teks lainnya.
Untuk kategori setiap item, pilih yang PALING COCOK dari daftar PERSIS ini (pakai ejaan persis seperti yang diberikan): ${categoryListStr}
Format JSON yang diharapkan:
{
  "date": "YYYY-MM-DD" (jika tidak ditemukan biarkan kosong ""),
  "merchant": "Nama merchant/toko",
  "items": [
    { "name": "nama item sesuai tulisan di struk", "amount": harga sebagai angka tanpa titik/koma, "category": "kategori paling cocok dari daftar di atas" }
  ]
}
Kalau struk cuma punya 1 item atau kamu tidak bisa membedakan item individual, kembalikan 1 item saja dalam array yang mewakili total keseluruhan struk.`;

  const modelsToTry = [
    'google/gemini-2.5-flash',
    'openai/gpt-4o-mini',
    'meta-llama/llama-3.2-90b-vision-instruct'
  ];
  const errors = [];

  for (let mi = 0; mi < modelsToTry.length; mi++) {
    const model = modelsToTry[mi];
    try {
      const response = await openRouterCall_(apiKey, {
        model: model,
        messages: [{ role: 'user', content: [{ type: 'text', text: systemPrompt }, { type: 'image_url', image_url: { url: fullBase64Url } }] }],
        response_format: { type: 'json_object' },
        max_tokens: 1000
      });
      const statusCode = response.getResponseCode();
      const body = response.getContentText();
      let json;
      try { json = JSON.parse(body); } catch (pe) { json = {}; }

      if (statusCode === 200) {
        const content = json.choices && json.choices[0] && json.choices[0].message && json.choices[0].message.content;
        if (!content) {
          errors.push(model + ': empty response');
          continue;
        }
        let parsed;
        try {
          const text = String(content).replace(/```json/g, '').replace(/```/g, '').trim();
          parsed = JSON.parse(text);
        } catch (je) {
          errors.push(model + ': invalid JSON');
          continue;
        }
        const items = (Array.isArray(parsed.items) ? parsed.items : []).map(it => ({
          name: String(it && it.name || ''),
          amount: Math.abs(num_(it && it.amount)),
          category: normalizeScanCategory_(it && it.category, expenseCategories)
        })).filter(it => it.amount > 0);
        parsed.items = items;
        parsed.date = /^\d{4}-\d{2}-\d{2}$/.test(String(parsed.date || '')) ? parsed.date : '';
        parsed.merchant = String(parsed.merchant || '');
        if (items.length === 0) { errors.push(model + ': no items'); continue; }
        return { success: true, data: parsed };
      }

      const errMsg = json.error && json.error.message ? json.error.message : body;
      errors.push(model + ': ' + statusCode + ' - ' + String(errMsg).substring(0, 200));
      const low = String(errMsg).toLowerCase();
      const retryable = statusCode === 429 || statusCode === 503 || statusCode === 502 || statusCode === 504 || statusCode === 404 || statusCode === 400 || low.indexOf('overloaded') !== -1 || low.indexOf('provider') !== -1;
      if (!retryable) {
        return { success: false, error: aiHttpError_(statusCode, json, isEn) };
      }
    } catch (e) {
      errors.push(model + ' exception: ' + e.toString());
    }
  }
  return { success: false, error: (isEn ? 'All vision models failed via OpenRouter. Details: ' : 'Semua model vision gagal via OpenRouter. Detail: ') + errors.join(' | ') };
}

// ===========================================================================
// CATAT LEWAT CHAT (Quick Entry): "makan di restoran 50ribu pke seabank"
//   parseQuickEntry(text, lang)  -> AI menerjemahkan kalimat jadi daftar transaksi (BELUM disimpan)
//   saveQuickEntries(entries)    -> validasi ulang + simpan (satu kali tulis, atomik)
// Dipisah supaya klien bisa menanyakan akun yang kurang dan menyediakan tombol Batalkan.
// ===========================================================================

/** Ubah "50ribu", "1,5jt", "25k", "Rp 1.250.000", "2 juta 500 ribu" menjadi angka. Mengembalikan semua kandidat nominal di teks. */
function parseAmounts_(text) {
  const s = String(text == null ? '' : text).toLowerCase().replace(/rp\.?\s*/g, ' ');
  const out = [];
  const re = /(\d+(?:[.,]\d+)*)\s*(juta|jt|ribu|rb|k|ratus|perak)?/g;
  let m;
  while ((m = re.exec(s)) !== null) {
    let numStr = m[1], unit = m[2] || '';
    let v;
    const hasSep = /[.,]/.test(numStr);
    if (unit) {
      // dengan satuan: pemisah dianggap desimal ("1,5jt" / "1.5jt")
      v = parseFloat(numStr.replace(/\./g, '.').replace(',', '.'));
      if (/^\d+(?:\.\d{3})+$/.test(numStr)) v = parseFloat(numStr.replace(/\./g, '')); // "1.500 rb" jarang; anggap ribuan
    } else if (hasSep) {
      // tanpa satuan: "1.250.000" / "1,250,000" ribuan; "12,5" desimal
      if (/^\d{1,3}([.,]\d{3})+$/.test(numStr)) v = parseFloat(numStr.replace(/[.,]/g, ''));
      else v = parseFloat(numStr.replace(',', '.'));
    } else v = parseFloat(numStr);
    if (!isFinite(v)) continue;
    const mult = { juta: 1e6, jt: 1e6, ribu: 1e3, rb: 1e3, k: 1e3, ratus: 100, perak: 1 }[unit] || 1;
    v = Math.round(v * mult);
    // "2 juta 500 ribu": gabungkan dengan nominal berikutnya yang berunit lebih kecil
    if (out.length && unit && out[out.length - 1].unitMult > mult && out[out.length - 1].end + 1 >= m.index - 1 && out[out.length - 1].unit) {
      out[out.length - 1].value += v; out[out.length - 1].end = re.lastIndex; out[out.length - 1].unitMult = mult;
      continue;
    }
    out.push({ value: v, unit: unit, unitMult: mult, start: m.index, end: re.lastIndex });
  }
  return out.map(o => o.value).filter(v => v >= 100);
}

function qeNorm_(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }

/** Cocokkan nama dari AI/pengguna ke daftar nama (abaikan spasi/huruf besar: "sea bank" = "SeaBank"). null kalau tidak ada yang cocok. */
function qeMatchName_(wanted, names) {
  const w = qeNorm_(wanted);
  if (!w) return null;
  for (let i = 0; i < names.length; i++) if (qeNorm_(names[i]) === w) return names[i];
  let best = null;
  for (let j = 0; j < names.length; j++) {
    const n = qeNorm_(names[j]);
    if (n && (n.indexOf(w) !== -1 || w.indexOf(n) !== -1) && (!best || n.length > qeNorm_(best).length)) best = names[j];
  }
  return best;
}

/** Heuristik murah: kalimat ini terlihat seperti catatan transaksi (ada nominal, bukan pertanyaan)? */
function looksLikeEntry_(text) {
  const s = String(text || '').trim();
  if (!s || s.length > 300) return false;
  if (/\?\s*$/.test(s)) return false;
  if (/^(apa|apakah|bagaimana|gimana|kenapa|mengapa|berapa|siapa|kapan|dimana|di mana|what|how|why|when|where|who|which|can|could|should|is|are|do|does)\b/i.test(s)) return false;
  return parseAmounts_(s).length > 0;
}

function qeAccountsInfo_() {
  return getAccounts().map(a => ({ name: a.name, type: a.type, balance: a.balance, linked: !!a.isLinkedToInvestment }));
}

async function parseQuickEntry(text, lang) {
  const isEn = lang === 'en';
  text = String(text == null ? '' : text).trim();
  if (!text) return { success: false, error: isEn ? 'Text is empty.' : 'Teks kosong.' };
  const apiKey = getFuluzAiKey();
  if (!apiKey) return { success: false, error: 'API_KEY_MISSING' };

  const accounts = qeAccountsInfo_();
  const accNames = accounts.map(a => a.name);
  const cats = categoryList_().filter(c => c.name !== 'Transfer');
  const expCats = cats.filter(c => c.type === 'Expense').map(c => c.name);
  const incCats = cats.filter(c => c.type === 'Income').map(c => c.name);
  const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
  const dow = Utilities.formatDate(new Date(), tz_(), 'EEEE');

  const prompt = (isEn
    ? 'You convert a short chat message about money into structured transactions for a personal finance app. Output ONLY a JSON object, no markdown, no commentary.\n'
    : 'Anda mengubah pesan chat singkat tentang uang menjadi transaksi terstruktur untuk aplikasi keuangan pribadi. Keluarkan HANYA objek JSON, tanpa markdown dan tanpa komentar.\n')
    + `TODAY: ${today} (${dow}). Resolve relative dates (kemarin = yesterday, tadi/hari ini = today, lusa, minggu lalu, "tanggal 5") into YYYY-MM-DD.\n`
    + `ACCOUNTS (use the exact name): ${accNames.join(' | ') || '(none)'}\n`
    + `EXPENSE CATEGORIES (use the exact name): ${expCats.join(' | ') || '(none)'}\n`
    + `INCOME CATEGORIES (use the exact name): ${incCats.join(' | ') || '(none)'}\n`
    + 'AMOUNT SHORTHAND: "50ribu"/"50rb"/"50k" = 50000; "1,5jt"/"1.5 juta" = 1500000; "2jt500rb" = 2500000; "ceban" = 10000; "goceng" = 5000; "gopek" = 500; "cepek" = 100000. Amount is a plain number (no separators).\n'
    + 'RULES:\n'
    + '- One message may hold several transactions: return one entry per transaction.\n'
    + '- type: "Expense" (spent/bought/paid), "Income" (salary, received, got paid, sold), or "Transfer" (move money between two of the user\'s own accounts, e.g. "transfer ke", "tarik tunai", "top up gopay dari bca"). For Transfer fill fromAccount and toAccount instead of account/category.\n'
    + '- account: the account the money came from (Expense) or went to (Income). Match loose spellings ("sea bank" = SeaBank, "bca" = BCA). If the message names NO account, use null; never guess.\n'
    + '- category: pick the closest from the matching category list. If nothing fits, use null.\n'
    + '- notes: a short clean description (e.g. "Makan di restoran"), without the amount or account.\n'
    + '- If the message is NOT a transaction to record (a question, chit-chat, or asking for advice), return {"isTransaction": false}.\n'
    + 'JSON FORMAT: {"isTransaction": true, "entries": [{"type": "Expense|Income|Transfer", "amount": 50000, "category": "...", "account": "...", "fromAccount": null, "toAccount": null, "date": "YYYY-MM-DD", "notes": "..."}]}\n'
    + 'MESSAGE: ' + text;

  const models = ['google/gemini-2.5-flash', 'openai/gpt-4o-mini'];
  let parsed = null; const errors = [];
  for (let mi = 0; mi < models.length && !parsed; mi++) {
    try {
      const resp = await openRouterCall_(apiKey, {
        model: models[mi], messages: [{ role: 'user', content: prompt }],
        response_format: { type: 'json_object' }, max_tokens: 700, temperature: 0
      });
      const code = resp.getResponseCode();
      let json; try { json = JSON.parse(resp.getContentText()); } catch (pe) { json = {}; }
      if (code !== 200) {
        const em = json.error && json.error.message ? json.error.message : ('HTTP ' + code);
        errors.push(models[mi] + ': ' + em);
        if (code === 401 || code === 402) return { success: false, error: aiHttpError_(code, json, isEn) };
        continue;
      }
      const content = json.choices && json.choices[0] && json.choices[0].message && json.choices[0].message.content;
      const m = String(content || '').match(/\{[\s\S]*\}/);
      if (!m) { errors.push(models[mi] + ': empty'); continue; }
      try { parsed = JSON.parse(m[0]); } catch (je) { errors.push(models[mi] + ': invalid JSON'); }
    } catch (e) { errors.push(models[mi] + ': ' + e); }
  }
  if (!parsed) return { success: false, error: (isEn ? 'AI could not read that. ' : 'AI gagal memahami pesan. ') + errors.join(' | ').substring(0, 300) };
  if (parsed.isTransaction === false || !Array.isArray(parsed.entries) || parsed.entries.length === 0) return { success: true, isTransaction: false };

  // Nominal kandidat dari teks: jaga-jaga AI salah nol ("50ribu" -> 50).
  const localAmounts = parseAmounts_(text);
  const entries = [];
  const nonLiab = accounts.filter(a => LIABILITY_ACCOUNT_TYPES_.indexOf(a.type) === -1 && !a.linked);
  parsed.entries.slice(0, 10).forEach((e, idx) => {
    e = e || {};
    const type = e.type === 'Income' || e.type === 'Transfer' ? e.type : 'Expense';
    let amount = Math.round(Number(e.amount));
    if (parsed.entries.length === 1 && localAmounts.length === 1 && localAmounts[0] !== amount) amount = localAmounts[0];
    else if (parsed.entries.length > 1 && localAmounts.length === parsed.entries.length && localAmounts.indexOf(amount) === -1) amount = localAmounts[idx];
    if (!isFinite(amount) || amount <= 0) return;
    let date = String(e.date || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || !parseDateInput_(date)) date = today;
    const notes = String(e.notes == null ? '' : e.notes).trim().substring(0, 200);
    const out = { type: type, amount: amount, date: date, notes: notes, category: '', account: '', fromAccount: '', toAccount: '', problems: [] };
    if (type === 'Transfer') {
      out.fromAccount = qeMatchName_(e.fromAccount, accNames) || '';
      out.toAccount = qeMatchName_(e.toAccount, accNames) || '';
      out.category = 'Transfer';
      if (!out.fromAccount) out.problems.push('fromAccount');
      if (!out.toAccount) out.problems.push('toAccount');
      if (out.fromAccount && out.fromAccount === out.toAccount) { out.problems.push('toAccount'); out.toAccount = ''; }
    } else {
      out.account = qeMatchName_(e.account, accNames) || '';
      const list = type === 'Income' ? incCats : expCats;
      let c = qeMatchName_(e.category, list);
      if (!c && list.length) c = normalizeScanCategory_(e.category, list);
      out.category = c || '';
      if (!out.account) {
        if (nonLiab.length === 1) out.account = nonLiab[0].name; // satu-satunya akun biasa
        else out.problems.push('account');
      }
    }
    entries.push(out);
  });
  if (entries.length === 0) return { success: true, isTransaction: false };
  rememberChat_(text, 'e');
  return { success: true, isTransaction: true, entries: entries, accounts: accounts.map(a => ({ name: a.name, type: a.type })) };
}

/** Simpan hasil parseQuickEntry. Semua dicek dulu; kalau ada satu yang tidak valid, tidak ada yang tersimpan. */
function saveQuickEntries(entries) {
  try {
    if (!Array.isArray(entries) || entries.length === 0) return { success: false, error: 'Tidak ada transaksi.' };
    if (entries.length > 10) return { success: false, error: 'Maksimal 10 transaksi sekaligus.' };
    return withLock_(() => {
      const accNames = getAccounts().map(a => a.name);
      const checked = entries.map((e, i) => {
        e = e || {};
        const n = '#' + (i + 1) + ': ';
        if (e.type !== 'Income' && e.type !== 'Expense' && e.type !== 'Transfer') throw new Error(n + 'tipe tidak valid.');
        validateAmount_(e.amount);
        if (e.type === 'Transfer') {
          if (accNames.indexOf(e.fromAccount) === -1 || accNames.indexOf(e.toAccount) === -1) throw new Error(n + 'akun transfer tidak ditemukan.');
          if (e.fromAccount === e.toAccount) throw new Error(n + 'akun asal dan tujuan sama.');
        } else if (accNames.indexOf(e.account) === -1) {
          throw new Error(n + 'akun "' + (e.account || '') + '" tidak ditemukan.');
        }
        return { type: e.type, amount: Number(e.amount), date: e.date, notes: e.notes || '', category: e.category || '', account: e.account, fromAccount: e.fromAccount, toAccount: e.toAccount };
      });
      const ids = [];
      checked.forEach(d => {
        const r = addTransactionInternal_(d);
        if (r && r.ids) r.ids.forEach(x => ids.push(x)); else if (r && r.id) ids.push(r.id);
      });
      return { success: true, count: checked.length, ids: ids };
    });
  } catch (e) {
    return { success: false, error: String(e && e.message ? e.message : e).replace(/^Error:\s*/, '') };
  }
}

/** Batalkan hasil saveQuickEntries: hapus transaksi berdasar id (pasangan transfer ikut terhapus otomatis). */
function undoQuickEntries(ids) {
  return withLock_(() => {
    let n = 0;
    (Array.isArray(ids) ? ids : []).forEach(id => { const r = deleteTransaction(id); if (r && r.success) n += r.deleted || 1; });
    return { success: true, deleted: n };
  });
}

/**
 * Pintu masuk tunggal untuk kolom chat: kalimat yang terlihat seperti catatan transaksi
 * diproses sebagai Quick Entry; selain itu (atau kalau AI bilang bukan transaksi) dijawab sebagai tanya-jawab biasa.
 * Hasil: {kind:'entries', entries, accounts} | {kind:'answer', answer} | {success:false, error}
 */
async function fuluzChat(text, lang) {
  text = String(text == null ? '' : text).trim();
  if (looksLikeEntry_(text)) {
    const r = await parseQuickEntry(text, lang);
    if (!r.success) return r;
    if (r.isTransaction) return { success: true, kind: 'entries', entries: r.entries, accounts: r.accounts };
  }
  const a = await askFuluzAI(text, lang);
  if (!a.success) return a;
  rememberChat_(text, 'q');
  return { success: true, kind: 'answer', answer: a.answer };
}

// ===========================================================================
// RIWAYAT CHAT (autocomplete di kolom chat): pesan yang pernah dikirim berhasil diproses.
// Disimpan per pengguna di UserProperties (batas ~9KB per nilai => maks 40 pesan @150 karakter).
// ===========================================================================
const CHAT_HIST_KEY_ = 'ALF_CHAT_HISTORY';
const CHAT_HIST_MAX_ = 40;
const CHAT_HIST_TEXT_MAX_ = 150;

function chatHistoryList_() {
  try {
    const raw = PropertiesService.getUserProperties().getProperty(CHAT_HIST_KEY_);
    const arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr.filter(x => x && typeof x.t === 'string' && x.t) : [];
  } catch (e) { return []; }
}

function chatHistorySave_(list) {
  list = list.slice(0, CHAT_HIST_MAX_);
  while (list.length > 1 && JSON.stringify(list).length > 8500) list.pop();
  PropertiesService.getUserProperties().setProperty(CHAT_HIST_KEY_, JSON.stringify(list));
}

/** Catat satu pesan (terbaru di depan, tanpa duplikat). Tidak pernah melempar error. */
function rememberChat_(text, kind) {
  try {
    text = String(text == null ? '' : text).trim().replace(/\s+/g, ' ');
    if (!text || text.length > CHAT_HIST_TEXT_MAX_) return;
    const low = text.toLowerCase();
    const list = chatHistoryList_().filter(x => x.t.toLowerCase() !== low);
    list.unshift({ t: text, k: kind === 'e' ? 'e' : 'q' });
    chatHistorySave_(list);
  } catch (e) {}
}

function getChatHistory() {
  return chatHistoryList_().map(x => ({ text: x.t, kind: x.k === 'e' ? 'e' : 'q' }));
}

function deleteChatHistoryItem(text) {
  const low = String(text == null ? '' : text).trim().toLowerCase();
  chatHistorySave_(chatHistoryList_().filter(x => x.t.toLowerCase() !== low));
  return { success: true };
}

function clearChatHistory() {
  PropertiesService.getUserProperties().deleteProperty(CHAT_HIST_KEY_);
  return { success: true };
}
/* ===== Accounts.js ===== */
/**
 * Alfuluz Pro v2 -- Akun
 * Skema: [Account Name, Type, Balance(saldo awal), Currency, Notes, Dana Darurat, Terhubung ke Investasi]
 */

function isTrue_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

/** Saldo akun = saldo awal + total transaksi. Dihitung O(n) lewat peta, memo per eksekusi. */
const PRIMARY_ACCOUNT_KEY_ = 'PRIMARY_ACCOUNT';

/** Logo akun (data URL gambar kecil) dari kolom opsional 'Logo'; nilai yang tidak valid diabaikan. */
function logoCell_(t, r) {
  if (!t || t.optIdx < 0) return '';
  return validLogo_(r[t.optIdx]) ? String(r[t.optIdx]) : '';
}

/** Limit kartu (angka >= 0) dari kolom opsional 'Limit Kartu'; kosong / tidak valid = 0. */
function limitCell_(t, r) {
  if (!t || !t.extraIdx || t.extraIdx.limit === undefined) return 0;
  const v = Number(r[t.extraIdx.limit]);
  return isFinite(v) && v > 0 ? v : 0;
}
/** Tanggal jatuh tempo bulanan (1-31) dari kolom opsional 'Tgl Jatuh Tempo'; kosong / tidak valid = 0. */
function dueDayCell_(t, r) {
  if (!t || !t.extraIdx || t.extraIdx.dueDay === undefined) return 0;
  const v = Math.round(Number(r[t.extraIdx.dueDay]));
  return isFinite(v) && v >= 1 && v <= 31 ? v : 0;
}
/**
 * Jatuh tempo berikutnya (tengah malam lokal) untuk tanggal bulanan `dueDay`, mulai dari `today`.
 * Tanggal melebihi panjang bulan dipotong ke akhir bulan (31 -> 30/28). Hari ini masih dihitung (daysLeft 0).
 * dueDay kosong -> null (pemanggil memakai aturan lama: tanggal 1 bulan depan).
 */
function nextDueDate_(dueDay, today) {
  const d = Math.round(Number(dueDay));
  if (!isFinite(d) || d < 1 || d > 31) return null;
  const mk = (y, m) => new Date(y, m, Math.min(d, new Date(y, m + 1, 0).getDate()));
  let c = mk(today.getFullYear(), today.getMonth());
  if (c.getTime() < today.getTime()) c = mk(today.getFullYear(), today.getMonth() + 1);
  return c;
}

const LOGO_MAX_CHARS_ = 30000;
function validLogo_(v) {
  if (typeof v !== 'string') return false;
  if (v.length < 30 || v.length > LOGO_MAX_CHARS_) return false;
  return /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+\/]+=*$/.test(v);
}

function getAccounts() {
  if (MEMO_.accounts) return MEMO_.accounts.map(a => Object.assign({}, a));
  const t = table_('Accounts');
  const accounts = [];
  const index = {};
  t.rows.forEach((r, i) => {
    if (!r[0]) return;
    const acc = {
      name: r[0],
      type: r[1],
      initialBalance: num_(r[2]),
      currency: r[3] || 'IDR',
      notes: r[4] || '',
      isEmergencyFund: isTrue_(r[5]),
      isLinkedToInvestment: isTrue_(r[6]),
      excludeFromNetWorth: isTrue_(r[7]),
      logo: logoCell_(t, r),
      creditLimit: limitCell_(t, r),
      dueDay: dueDayCell_(t, r),
      isPrimary: false,
      balance: num_(r[2])
    };
    if (index[acc.name] === undefined) index[acc.name] = accounts.length; // nama duplikat: yang pertama menang (seperti versi lama)
    accounts.push(acc);
  });
  // Rekening utama (satu per buku) disimpan di Settings; dicocokkan lewat nama.
  const primaryName = getSetting(PRIMARY_ACCOUNT_KEY_);
  if (primaryName && index[primaryName] !== undefined) accounts[index[primaryName]].isPrimary = true;
  txList_().forEach(x => {
    const k = index[x.account];
    if (k === undefined) return;
    accounts[k].balance += x.type === 'Income' ? x.amount : -x.amount;
  });
  // Akun "Terhubung Investasi": saldo = jumlah Nilai Sekarang investasi terkait di Portofolio (bila ada yang cocok).
  accounts.forEach(a => {
    a.fromPortfolio = false;
    if (!a.isLinkedToInvestment) return;
    try {
      const pv = linkedPortfolioValue_(a.name);
      if (pv) { a.balance = pv.value; a.fromPortfolio = true; a.portfolioCount = pv.count; }
    } catch (e) {}
  });
  MEMO_.accounts = accounts;
  return accounts.map(a => Object.assign({}, a));
}

function accountRow_(name) {
  const t = table_('Accounts');
  for (let i = 0; i < t.rows.length; i++) { if (t.rows[i][0] === name) return i + 2; }
  return -1;
}

function addAccount(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    if (!name) return { success: false, error: 'Nama akun tidak boleh kosong.' };
    if (accountRow_(name) !== -1) return { success: false, error: 'Sudah ada akun bernama "' + name + '".' };
    const bal = Number(data.balance);
    const row = [name, data.type || 'Bank', isFinite(bal) ? bal : 0, 'IDR', data.notes || '', !!data.isEmergencyFund, !!data.isLinkedToInvestment, !!data.excludeFromNetWorth];
    if (data.logo && validLogo_(data.logo)) { const ti = table_('Accounts').optIdx; if (ti >= 8) { while (row.length < ti) row.push(''); row[ti] = data.logo; } }
    if (LIABILITY_ACCOUNT_TYPES_.indexOf(data.type) !== -1) {
      const lim = cleanLimit_(data.creditLimit), dd = cleanDueDay_(data.dueDay);
      const ex = table_('Accounts').extraIdx || {};
      while (row.length < table_('Accounts').cols) row.push('');
      if (ex.limit !== undefined && lim) row[ex.limit] = lim;
      if (ex.dueDay !== undefined && dd) row[ex.dueDay] = dd;
    }
    appendRows_('Accounts', [row]);
    MEMO_.accounts = null;
    if (data.isPrimary && LIABILITY_ACCOUNT_TYPES_.indexOf(data.type) === -1) updateSetting(PRIMARY_ACCOUNT_KEY_, name);
    return { success: true };
  });
}

function cleanLimit_(v) { const n = Number(v); return isFinite(n) && n > 0 ? Math.round(n) : 0; }
function cleanDueDay_(v) { const n = Math.round(Number(v)); return isFinite(n) && n >= 1 && n <= 31 ? n : 0; }

/** Simpan limit kartu & tanggal jatuh tempo bulanan (1-31) sebuah akun kartu kredit / paylater. Kosong / 0 = hapus. */
function setAccountCardInfo(name, creditLimit, dueDay) {
  return withLock_(() => {
    name = String(name == null ? '' : name).trim();
    const row = accountRow_(name);
    if (row === -1) return { success: false, error: 'Akun tidak ditemukan' };
    const t = table_('Accounts');
    if (LIABILITY_ACCOUNT_TYPES_.indexOf(t.rows[row - 2][1]) === -1) return { success: false, error: 'Hanya untuk akun kartu kredit / paylater.' };
    const rawLim = creditLimit == null ? '' : String(creditLimit).trim();
    const rawDay = dueDay == null ? '' : String(dueDay).trim();
    if (rawLim !== '' && !(Number(rawLim) >= 0)) return { success: false, error: 'Limit kartu tidak valid.' };
    if (rawDay !== '' && Number(rawDay) !== 0 && !cleanDueDay_(rawDay)) return { success: false, error: 'Tanggal jatuh tempo harus antara 1 sampai 31.' };
    const ex = t.extraIdx || {};
    if (ex.limit === undefined || ex.dueDay === undefined) return { success: false, error: 'Kolom limit / jatuh tempo tidak tersedia.' };
    setCell_('Accounts', row, ex.limit + 1, cleanLimit_(rawLim) || '');
    setCell_('Accounts', row, ex.dueDay + 1, cleanDueDay_(rawDay) || '');
    MEMO_.accounts = null;
    return { success: true };
  });
}

/** Jadikan satu rekening sebagai "rekening utama" (terpilih otomatis di form transaksi); name kosong = lepas. */
function setPrimaryAccount(name) {
  return withLock_(() => {
    name = String(name == null ? '' : name).trim();
    if (name) {
      const row = accountRow_(name);
      if (row === -1) return { success: false, error: 'Akun tidak ditemukan' };
      const type = table_('Accounts').rows[row - 2][1];
      if (LIABILITY_ACCOUNT_TYPES_.indexOf(type) !== -1) return { success: false, error: 'Kartu kredit / paylater tidak bisa menjadi rekening utama.' };
    }
    updateSetting(PRIMARY_ACCOUNT_KEY_, name);
    MEMO_.accounts = null;
    return { success: true };
  });
}

/** Simpan / hapus logo kustom sebuah akun. dataUrl kosong = hapus. */
function setAccountLogo(name, dataUrl) {
  return withLock_(() => {
    name = String(name == null ? '' : name).trim();
    const row = accountRow_(name);
    if (row === -1) return { success: false, error: 'Akun tidak ditemukan' };
    const t = table_('Accounts');
    if (t.optIdx < 0) return { success: false, error: 'Kolom Logo tidak tersedia' };
    const v = dataUrl == null ? '' : String(dataUrl);
    if (v !== '' && !validLogo_(v)) return { success: false, error: 'Gambar tidak valid atau terlalu besar. Gunakan PNG/JPG/WebP kecil.' };
    setCell_('Accounts', row, t.optIdx + 1, v);
    MEMO_.accounts = null;
    return { success: true };
  });
}

function toggleAccountFlag_(name, col, flag) {
  return withLock_(() => {
    const row = accountRow_(name);
    if (row === -1) return { success: false, error: 'Account not found' };
    setCell_('Accounts', row, col, !!flag);
    MEMO_.accounts = null;
    return { success: true };
  });
}
function toggleAccountLinkedToInvestment(name, flag) { return toggleAccountFlag_(name, 7, flag); }
function toggleAccountEmergencyFund(name, flag) { return toggleAccountFlag_(name, 6, flag); }
/** Akun yang diabaikan tidak ikut dalam Nilai Kekayaan (saldo & arus kasnya). */
function toggleAccountExcludeNetWorth(name, flag) { return toggleAccountFlag_(name, 8, flag); }

function renameAccount(oldName, newName) {
  return withLock_(() => {
    newName = String(newName == null ? '' : newName).trim();
    if (!newName) return { success: false, error: 'Nama akun tidak boleh kosong' };
    const row = accountRow_(oldName);
    if (row === -1) return { success: false, error: 'Akun tidak ditemukan' };
    if (oldName === newName) return { success: true };
    if (accountRow_(newName) !== -1) return { success: false, error: 'Sudah ada akun bernama "' + newName + '".' };

    const acc = table_('Accounts');
    const wasLinked = isTrue_(acc.rows[row - 2][6]);
    setCell_('Accounts', row, 1, newName);
    if (getSetting(PRIMARY_ACCOUNT_KEY_) === oldName) updateSetting(PRIMARY_ACCOUNT_KEY_, newName);

    // Sinkronkan nama di semua transaksi (kolom F) dalam SATU tulisan.
    const trx = table_('Transactions');
    let changed = false;
    const col = trx.rows.map(r => {
      if (r[5] === oldName) { changed = true; return [newName]; }
      return [r[5]];
    });
    if (changed && col.length) {
      trx.sh.getRange(2, 6, col.length, 1).setValues(col);
      invalidate_('Transactions');
    }

    // Bills auto-bayar yang memakai akun ini sebagai sumber.
    const bills = table_('Bills');
    let billChanged = false;
    const billCol = bills.rows.map(r => {
      if (r[6] === oldName) { billChanged = true; return [newName]; }
      return [r[6]];
    });
    if (billChanged && billCol.length && bills.cols >= 7) {
      bills.sh.getRange(2, 7, billCol.length, 1).setValues(billCol);
      invalidate_('Bills');
    }

    // Akun terhubung investasi: investasi bernama sama ikut diganti supaya tautan tidak putus.
    if (wasLinked) {
      const inv = table_('Investments');
      let invChanged = false;
      const invCol = inv.rows.map(r => {
        if (r[1] === oldName) { invChanged = true; return [newName]; }
        return [r[1]];
      });
      if (invChanged && invCol.length) {
        inv.sh.getRange(2, 2, invCol.length, 1).setValues(invCol);
        invalidate_('Investments');
      }
    }
    try { goalsAccountChanged_(oldName, newName); } catch (e) {}
    MEMO_.accounts = null;
    return { success: true };
  });
}

/**
 * Penyesuaian saldo (rekonsiliasi): TIDAK menimpa saldo awal (itu merusak
 * laporan bulan lalu); membuat satu transaksi selisih yang tercatat jelas.
 */
function reconcileAccountBalance(name, realBalance) {
  return withLock_(() => {
    const acc = getAccounts().find(a => a.name === name);
    if (!acc) return { success: false, error: 'Akun tidak ditemukan' };
    const target = Number(realBalance);
    if (!isFinite(target)) return { success: false, error: 'Saldo tidak valid' };

    const diff = target - acc.balance;
    if (Math.abs(diff) < 1) {
      return { success: true, diff: 0, message: 'Saldo sudah sesuai, tidak ada penyesuaian yang dibuat.' };
    }
    addTransactionInternal_({
      type: diff > 0 ? 'Income' : 'Expense',
      amount: Math.abs(diff),
      category: 'Penyesuaian Saldo',
      account: name,
      notes: 'Penyesuaian saldo agar sesuai kondisi riil saat audit'
    });
    MEMO_.accounts = null;
    return { success: true, diff: diff };
  });
}

function updateAccountBalance(name, newBalance) {
  return withLock_(() => {
    const row = accountRow_(name);
    if (row === -1) return { success: false, error: 'Account not found' };
    setCell_('Accounts', row, 3, num_(newBalance));
    MEMO_.accounts = null;
    return { success: true };
  });
}

function deleteAccount(name) {
  return withLock_(() => {
    const row = accountRow_(name);
    if (row === -1) return { success: false, error: 'Account not found' };
    deleteRow_('Accounts', row);
    try { goalsAccountChanged_(name, ''); } catch (e) {}
    MEMO_.accounts = null;
    if (getSetting(PRIMARY_ACCOUNT_KEY_) === name) updateSetting(PRIMARY_ACCOUNT_KEY_, '');
    return { success: true };
  });
}
/* ===== AnalysisReport.js ===== */
/**
 * Alfuluz Pro v2 -- Laporan Analisis (untuk Cetak / PDF)
 * Mengumpulkan SEMUA data yang dibutuhkan analis (manusia atau AI) dalam satu panggilan:
 * ringkasan siklus, tren 12 siklus, kategori vs periode lalu, pola belanja, anggaran,
 * posisi keuangan, utang, tagihan, dana darurat, target, skor kesehatan, dan transaksi lengkap.
 *
 * opts: { position: bool (default true), details: bool (default true), mask: bool (default false) }
 *   mask = true menyamarkan nama akun, nama pihak utang, dan catatan transaksi (privasi).
 *   cycles: 1..12 = rincian transaksi mencakup N siklus terakhir (ringkasan & pola tetap siklus terpilih).
 * month: 1-12 (bulan kalender yang dipetakan ke siklus, sama seperti halaman Laporan).
 */
function getAnalysisReport(month, year, lang, opts) {
  const isEn = lang === 'en';
  opts = opts || {};
  const withPosition = opts.position !== false;
  const withDetails = opts.details !== false;
  const mask = opts.mask === true;
  const nc = Math.max(1, Math.min(12, Math.floor(Number(opts.cycles)) || 1));   // cakupan rincian transaksi (siklus), 1-12
  const m = parseInt(month, 10), y = parseInt(year, 10);
  if (!(m >= 1 && m <= 12) || !(y >= 2000 && y <= 2100)) throw new Error(isEn ? 'Invalid month.' : 'Bulan tidak valid.');

  const cutoff = getCutoffDate();
  const monthNames = getMonthAbbr_(lang);
  const noCat = isEn ? '(No Category)' : '(Tanpa Kategori)';
  const noNote = isEn ? '(No Notes)' : '(Tanpa Keterangan)';
  const N = 12;                       // jumlah siklus pada tren
  const SEL = N - 1;                  // indeks siklus terpilih
  const ymd = ts => Utilities.formatDate(new Date(ts), tz_(), 'yyyy-MM-dd');
  const pct = (a, b) => (b > 0 ? (a / b) * 100 : null);
  const sum = arr => arr.reduce((s, v) => s + v, 0);
  const avg = arr => (arr.length ? sum(arr) / arr.length : 0);

  // ---- Siklus (lama -> baru), indeks SEL = terpilih -------------------------------------------
  const cycles = [];
  for (let i = N - 1; i >= 0; i--) {
    const ref = new Date(y, m - 1 - i, 15);
    const c = getBillingCycle(ref, cutoff);
    cycles.push({
      label: cycleLabel_(cutoff, ref, monthNames, isEn), s: c.start.getTime(), e: c.end.getTime(),
      income: 0, expense: 0, incN: 0, expN: 0, expCat: {}, incCat: {}
    });
  }
  const sel = cycles[SEL];
  const dayInfo = cycleDaysInfo_(sel.s, sel.e);

  // ---- Satu lewatan transaksi -----------------------------------------------------------------
  const list = txList_();
  const dowNames = isEn
    ? ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    : ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const dow = dowNames.map(n => ({ day: n, total: 0, count: 0 }));
  const weekN = Math.max(1, Math.ceil(dayInfo.total / 7));
  const weeks = [];
  for (let w = 0; w < weekN; w++) {
    const ws = sel.s + w * 7 * 86400000;
    weeks.push({ from: ymd(ws), to: ymd(Math.min(ws + 6 * 86400000, sel.e - 86400000)), expense: 0, income: 0 });
  }
  const dailyExp = {};
  const selExpenses = [], selIncomes = [], txOut = [];
  const repeat = {};                  // pengeluaran berulang (berdasarkan catatan) pada siklus terpilih
  let transferCount = 0, transferVolume = 0, uncategorized = 0, noNotes = 0, weekendExp = 0, weekdayExp = 0;

  const acctList = getAccounts();
  const acctAlias = {};
  acctList.forEach((a, i) => { acctAlias[a.name] = (isEn ? 'Account ' : 'Akun ') + (i + 1); });
  const accName = n => (mask ? (acctAlias[n] || (isEn ? 'Account ?' : 'Akun ?')) : String(n == null ? '' : n));

  list.forEach(x => {
    if (isNaN(x.ts)) return;
    let ci = -1;
    for (let k = 0; k < N; k++) if (x.ts >= cycles[k].s && x.ts < cycles[k].e) { ci = k; break; }
    if (ci < 0) return;
    const cy = cycles[ci];
    const isTransfer = x.category === 'Transfer';
    const cat = x.category || noCat;
    if (!isTransfer) {
      if (x.type === 'Income') { cy.income += x.amount; cy.incN++; cy.incCat[cat] = (cy.incCat[cat] || 0) + x.amount; }
      else { cy.expense += x.amount; cy.expN++; cy.expCat[cat] = (cy.expCat[cat] || 0) + x.amount; }
    }
    if (withDetails && ci >= SEL - nc + 1) {
      const nr = String(x.notes == null ? '' : x.notes).trim();
      txOut.push({
        date: ymd(x.ts), kind: isTransfer ? (x.type === 'Expense' ? 'TransferOut' : 'TransferIn') : x.type, amount: x.amount, category: cat,
        account: accName(x.account), notes: mask ? '' : (nr || noNote), _ts: x.ts, _row: x.row
      });
    }
    if (ci !== SEL) return;

    // ---- khusus siklus terpilih ----
    const d = new Date(x.ts);
    const noteRaw = String(x.notes == null ? '' : x.notes).trim();
    if (isTransfer) { transferCount++; if (x.type === 'Expense') transferVolume += x.amount; }
    else {
      if (!x.category) uncategorized++;
      if (!noteRaw) noNotes++;
      const wi = Math.min(weekN - 1, Math.floor((x.ts - sel.s) / (7 * 86400000)));
      if (x.type === 'Expense') {
        dow[d.getDay()].total += x.amount; dow[d.getDay()].count++;
        weeks[wi].expense += x.amount;
        const dk = ymd(x.ts); dailyExp[dk] = (dailyExp[dk] || 0) + x.amount;
        if (d.getDay() === 0 || d.getDay() === 6) weekendExp += x.amount; else weekdayExp += x.amount;
        selExpenses.push({ date: dk, category: cat, notes: noteRaw, amount: x.amount, account: x.account });
        if (noteRaw) {
          const rk = noteRaw.toLowerCase();
          const r = repeat[rk] || (repeat[rk] = { notes: noteRaw, category: cat, count: 0, total: 0 });
          r.count++; r.total += x.amount;
        }
      } else {
        weeks[wi].income += x.amount;
        selIncomes.push({ date: ymd(x.ts), category: cat, notes: noteRaw, amount: x.amount, account: x.account });
      }
    }
  });

  // ---- Ringkasan siklus ------------------------------------------------------------------------
  const prev = cycles[SEL - 1];
  const net = sel.income - sel.expense;
  const savingRate = pct(net, sel.income);
  const prevSavingRate = pct(prev.income - prev.expense, prev.income);
  const inProgress = dayInfo.elapsed > 0 && dayInfo.elapsed < dayInfo.total;
  const notStarted = dayInfo.elapsed === 0;
  const avgDailyExpense = dayInfo.elapsed > 0 ? sel.expense / dayInfo.elapsed : 0;
  const projectedExpense = inProgress ? avgDailyExpense * dayInfo.total : sel.expense;
  const base3 = cycles.slice(SEL - 3, SEL), base6 = cycles.slice(SEL - 6, SEL);
  const activeOnly = arr => arr.filter(c => c.income > 0 || c.expense > 0);
  const a3 = activeOnly(base3), a6 = activeOnly(base6);

  const summary = {
    income: sel.income, expense: sel.expense, net: net, savingRate: savingRate,
    expenseToIncome: pct(sel.expense, sel.income),
    incomeCount: sel.incN, expenseCount: sel.expN,
    avgExpensePerTx: sel.expN > 0 ? sel.expense / sel.expN : 0,
    avgIncomePerTx: sel.incN > 0 ? sel.income / sel.incN : 0,
    avgDailyExpense: avgDailyExpense, projectedExpense: projectedExpense,
    projectedNet: inProgress ? sel.income - projectedExpense : net,
    prev: {
      label: prev.label, income: prev.income, expense: prev.expense, net: prev.income - prev.expense, savingRate: prevSavingRate,
      incomeChangePct: prev.income > 0 ? ((sel.income - prev.income) / prev.income) * 100 : null,
      expenseChangePct: prev.expense > 0 ? ((sel.expense - prev.expense) / prev.expense) * 100 : null
    },
    avg3: { n: a3.length, income: avg(a3.map(c => c.income)), expense: avg(a3.map(c => c.expense)) },
    avg6: { n: a6.length, income: avg(a6.map(c => c.income)), expense: avg(a6.map(c => c.expense)) },
    transfers: { count: transferCount, volume: transferVolume }
  };
  summary.avg3.savingRate = pct(summary.avg3.income - summary.avg3.expense, summary.avg3.income);
  summary.avg6.savingRate = pct(summary.avg6.income - summary.avg6.expense, summary.avg6.income);

  // ---- Tren 12 siklus --------------------------------------------------------------------------
  const trend = cycles.map((c, i) => ({
    label: c.label, from: ymd(c.s), to: ymd(c.e - 86400000), income: c.income, expense: c.expense,
    net: c.income - c.expense, savingRate: pct(c.income - c.expense, c.income),
    incomeCount: c.incN, expenseCount: c.expN, selected: i === SEL
  }));

  // ---- Kategori pengeluaran: sekarang vs lalu vs rata-rata 3 siklus sebelumnya ------------------
  const names = {};
  cycles.slice(SEL - 3).forEach(c => Object.keys(c.expCat).forEach(k => { names[k] = true; }));
  const colorMap = getCategoryColorMap_();
  const categories = Object.keys(names).map(k => {
    const cur = sel.expCat[k] || 0, pv = prev.expCat[k] || 0;
    const b3 = base3.map(c => c.expCat[k] || 0);
    const b3avg = avg(b3);
    const own = selExpenses.filter(t => t.category === k);
    return {
      name: k, amount: cur, shareOfExpense: pct(cur, sel.expense), count: own.length,
      avgPerTx: own.length ? cur / own.length : 0, maxTx: own.reduce((mx, t) => Math.max(mx, t.amount), 0),
      prev: pv, changePct: pv > 0 ? ((cur - pv) / pv) * 100 : (cur > 0 ? null : 0), newThisCycle: pv === 0 && cur > 0,
      avg3: b3avg, vsAvg3Pct: b3avg > 0 ? ((cur - b3avg) / b3avg) * 100 : null,
      sharePrevOfIncome: null, color: colorMap[k] || ''
    };
  }).filter(c => c.amount > 0 || c.prev > 0 || c.avg3 > 0).sort((a, b) => b.amount - a.amount || b.prev - a.prev);
  categories.forEach(c => { c.shareOfIncome = pct(c.amount, sel.income); delete c.sharePrevOfIncome; });

  const incomeSources = Object.keys(sel.incCat).map(k => ({
    name: k, amount: sel.incCat[k], share: pct(sel.incCat[k], sel.income)
  })).sort((a, b) => b.amount - a.amount);

  // ---- Tren kategori: 10 kategori terbesar x 6 siklus terakhir (termasuk siklus terpilih) -------------
  const TC = 6, tcycles = cycles.slice(SEL - TC + 1);
  const tcNames = {};
  tcycles.forEach(c => Object.keys(c.expCat).forEach(k => { tcNames[k] = true; }));
  const tcRows = Object.keys(tcNames).map(k => {
    const vals = tcycles.map(c => c.expCat[k] || 0);
    return { name: k, values: vals, total: sum(vals), avg: avg(vals) };
  }).sort((a, b) => b.total - a.total);
  const catTrend = {
    labels: tcycles.map(c => c.label), selectedIndex: TC - 1,
    rows: tcRows.slice(0, 10),
    others: tcRows.length > 10 ? tcycles.map((c, i) => sum(tcRows.slice(10).map(r => r.values[i]))) : null,
    totals: tcycles.map(c => c.expense)
  };

  // ---- Pola pengeluaran ------------------------------------------------------------------------
  selExpenses.sort((a, b) => b.amount - a.amount);
  const maskTx = t => ({ date: t.date, category: t.category, amount: t.amount, notes: mask ? '' : (t.notes || noNote), account: accName(t.account) });
  const dailyVals = Object.keys(dailyExp).map(k => ({ date: k, total: dailyExp[k] })).sort((a, b) => b.total - a.total);
  const spendDays = dailyVals.length;
  const avgPerSpendDay = spendDays ? sel.expense / spendDays : 0;
  const patterns = {
    dayOfWeek: dow,
    weeks: weeks,
    weekendExpense: weekendExp, weekdayExpense: weekdayExp,
    weekendShare: pct(weekendExp, sel.expense),
    spendDays: spendDays, noSpendDays: Math.max(0, dayInfo.elapsed - spendDays),
    avgPerSpendDay: avgPerSpendDay,
    peakDays: dailyVals.slice(0, 5),
    top10Expenses: selExpenses.slice(0, 10).map(maskTx),
    top5Incomes: selIncomes.sort((a, b) => b.amount - a.amount).slice(0, 5).map(maskTx),
    largestExpenseShare: selExpenses.length ? pct(selExpenses[0].amount, sel.expense) : null,
    top10Share: pct(sum(selExpenses.slice(0, 10).map(t => t.amount)), sel.expense),
    repeated: mask ? [] : Object.keys(repeat).map(k => repeat[k]).filter(r => r.count >= 3)
      .sort((a, b) => b.total - a.total).slice(0, 8),
    smallTx: (() => {
      const th = avg(selExpenses.map(t => t.amount)) * 0.25;
      const small = selExpenses.filter(t => t.amount <= th && th > 0);
      return { threshold: th, count: small.length, total: sum(small.map(t => t.amount)) };
    })()
  };

  // ---- Anggaran siklus terpilih ----------------------------------------------------------------
  let budgets = [];
  try {
    const bRows = table_('Budgets').rows.filter(r => r[0] && num_(r[1]) > 0 && budgetActive_(r[2]));
    budgets = bRows.map(r => {
      const cat = r[0], budget = num_(r[1]), spent = sel.expCat[cat] || 0;
      return { category: cat, budget: budget, spent: spent, remaining: budget - spent, usedPct: pct(spent, budget), over: spent > budget };
    }).sort((a, b) => (b.usedPct || 0) - (a.usedPct || 0));
  } catch (e) {}

  // ---- Target tabungan -------------------------------------------------------------------------
  let goals = [];
  try {
    const now = Date.now();
    goals = getActiveGoals().map(g => {
      const dl = g.deadline ? new Date(g.deadline) : null;
      const valid = dl && !isNaN(dl.getTime());
      const monthsLeft = valid ? Math.max(0, (dl.getTime() - now) / (30.4375 * 86400000)) : null;
      const remaining = Math.max(0, g.target - g.current);
      return {
        name: g.name, target: g.target, current: g.current, progress: g.progress, remaining: remaining,
        deadline: valid ? ymd(dl.getTime()) : '', monthsLeft: monthsLeft,
        neededPerMonth: valid && monthsLeft > 0 ? remaining / monthsLeft : null,
        overdue: valid && dl.getTime() < now && remaining > 0
      };
    });
  } catch (e) {}

  // ---- Skor kesehatan --------------------------------------------------------------------------
  let health = null;
  try {
    const hd = getAnalyticsData(lang).healthDetail;
    let history = [];
    try { history = getHealthScoreHistory().slice(-12); } catch (e2) {}
    health = {
      totalScore: hd.totalScore, label: hd.label, methodology: hd.methodology, dateRange: hd.dateRange,
      pillars: hd.pillars.map(p => ({ name: p.name, dimension: p.dimension, score: p.score, maxScore: p.maxScore, description: p.description, advice: p.advice })),
      history: history
    };
  } catch (e) {}

  // ---- Posisi keuangan saat ini (snapshot hari ini) ---------------------------------------------
  let position = null;
  if (withPosition) {
    position = { asOf: ymd(Date.now()) };
    try {
      const nw = netWorthParts_();
      position.netWorth = nw.accountsBalance + nw.investments + nw.assets + nw.debtNet;
      position.parts = { accounts: nw.accountsBalance, investments: nw.investments, assets: nw.assets, debtNet: nw.debtNet };
    } catch (e) {}
    try {
      position.accounts = acctList.map(a => ({
        name: accName(a.name), type: a.type, balance: a.balance, currency: a.currency || '',
        emergencyFund: !!a.isEmergencyFund, linkedToInvestment: !!a.isLinkedToInvestment, excludedFromNetWorth: !!a.excludeFromNetWorth
      }));
    } catch (e) {}
    try {
      const inv = getInvestments();
      position.investments = (inv.investments || []).map(v => ({
        name: v.name, type: v.type, invested: v.invested, currentValue: v.currentValue, profit: v.profit, roi: v.roi, cagr: v.cagr
      }));
      position.portfolioCagr = inv.portfolioCagr;
    } catch (e) { position.investments = []; }
    try {
      position.assets = (getAssets().assets || []).map(v => ({
        name: v.name, category: v.category, purchaseValue: v.purchaseValue, currentValue: v.currentValue, changePct: v.changePct
      }));
    } catch (e) { position.assets = []; }
    try {
      const pj = {}; let pi = 0;
      position.debts = getDebts().filter(d => d.status !== 'Lunas').map(d => {
        const key = d.name; if (!pj[key]) pj[key] = (isEn ? 'Party ' : 'Pihak ') + (++pi);
        return {
          party: mask ? pj[key] : d.name, type: d.type, initial: d.initialAmount, remaining: d.remaining,
          dueDate: d.dueDate ? ymd(new Date(d.dueDate).getTime()) : '', daysLeft: d.daysLeft, status: d.status
        };
      });
      position.debtSummary = getDebtSummary();
    } catch (e) { position.debts = []; position.debtSummary = { totalUtang: 0, totalPiutang: 0, netPosition: 0 }; }
    try {
      const dayMs = 86400000, today = startOfToday_().getTime();
      position.bills = getAllBills().filter(b => String(b.id).indexOf('auto-') !== 0).map(b => ({
        name: b.name, amount: b.amount, dueDate: b.dueDate ? ymd(new Date(b.dueDate).getTime()) : '',
        daysLeft: b.daysLeft, status: b.status, frequency: b.frequency, autoPay: !!b.autoPay,
        late: b.status !== 'Paid' && b.daysLeft < 0, soon: b.status !== 'Paid' && b.daysLeft >= 0 && b.daysLeft <= 7
      }));
      position.billsMonthlyEstimate = sum(position.bills.filter(b => /month|bulan/i.test(String(b.frequency))).map(b => b.amount));
      position.billsUnpaidTotal = sum(position.bills.filter(b => b.status !== 'Paid').map(b => b.amount));
    } catch (e) { position.bills = []; }
    try {
      const ef = getEmergencyFundData();
      position.emergencyFund = {
        balance: ef.liquidBalance, avgMonthlyExpense: ef.avgMonthlyExpense, targetMonths: ef.targetMonths, targetAmount: ef.targetAmount,
        monthsCovered: ef.monthsCovered, progress: ef.progress, status: ef.statusLabel, usingFallback: !!ef.usingFallback
      };
    } catch (e) {}
    try {
      const ff = getFinancialFreedomData(lang);
      position.financialFreedom = { target: ff.target, progress: ff.progress, remaining: ff.remaining, achieved: ff.achieved, label: ff.label };
    } catch (e) {}
    try {
      const lv = getFinancialFreedomLevelData(lang);
      position.level = {
        level: lv.level, name: lv.levelName, subtitle: lv.levelSubtitle, nextLevelName: lv.nextLevelName, progressToNext: lv.progressToNext,
        checklist: (lv.checklist || []).map(c => ({ label: c.label, done: !!c.done, detail: c.detail }))
      };
    } catch (e) {}
    try {
      const nwh = getNetWorthHistory(lang);
      position.netWorthTrend = { labels: nwh.labels || [], values: nwh.netWorth || [] };
    } catch (e) {}
    // Rasio kunci
    const liquid = (position.accounts || []).filter(a => !a.linkedToInvestment && !a.excludedFromNetWorth && a.balance > 0).reduce((s, a) => s + a.balance, 0);
    const refExpense = summary.avg3.expense > 0 ? summary.avg3.expense : sel.expense;
    const refIncome = summary.avg3.income > 0 ? summary.avg3.income : sel.income;
    const debtTotal = position.debtSummary ? position.debtSummary.totalUtang : 0;
    const invTotal = position.parts ? position.parts.investments : 0;
    position.ratios = {
      liquidCash: liquid,
      monthsOfExpenseCovered: refExpense > 0 ? liquid / refExpense : null,
      debtToMonthlyIncome: refIncome > 0 ? debtTotal / refIncome : null,
      investmentShareOfNetWorth: position.netWorth > 0 ? pct(invTotal, position.netWorth) : null,
      physicalAssetShareOfNetWorth: position.netWorth > 0 && position.parts ? pct(position.parts.assets, position.netWorth) : null,
      refExpense: refExpense, refIncome: refIncome
    };
  }

  // ---- Pengamatan faktual (bukan saran) ---------------------------------------------------------
  const fmtP = v => (v == null ? '-' : (Math.round(v * 10) / 10) + '%');
  const money = v => (isEn ? 'IDR ' : 'Rp ') + Math.round(v).toLocaleString(isEn ? 'en-US' : 'id-ID');
  const obs = [];
  if (sel.income === 0 && sel.expense === 0) obs.push(isEn ? 'No income or expense recorded in this cycle.' : 'Tidak ada pemasukan maupun pengeluaran tercatat pada siklus ini.');
  else {
    if (sel.income > 0 && net < 0) obs.push(isEn ? `Expenses exceed income by ${money(-net)} (deficit).` : `Pengeluaran melebihi pemasukan sebesar ${money(-net)} (defisit).`);
    else if (sel.income > 0) obs.push(isEn ? `Income exceeds expenses by ${money(net)} (saving rate ${fmtP(savingRate)}).` : `Pemasukan melebihi pengeluaran sebesar ${money(net)} (rasio tabungan ${fmtP(savingRate)}).`);
    if (sel.income === 0 && sel.expense > 0) obs.push(isEn ? 'There is spending but no income recorded in this cycle.' : 'Ada pengeluaran tetapi belum ada pemasukan tercatat pada siklus ini.');
    if (savingRate != null && summary.avg3.savingRate != null) obs.push(isEn ? `Saving rate ${fmtP(savingRate)} vs ${fmtP(summary.avg3.savingRate)} average of the previous ${summary.avg3.n} cycle(s).` : `Rasio tabungan ${fmtP(savingRate)} dibanding rata-rata ${summary.avg3.n} siklus sebelumnya ${fmtP(summary.avg3.savingRate)}.`);
    if (inProgress) obs.push(isEn ? `Cycle is in progress (day ${dayInfo.elapsed} of ${dayInfo.total}); at the current pace expenses would reach about ${money(projectedExpense)}.` : `Siklus masih berjalan (hari ke-${dayInfo.elapsed} dari ${dayInfo.total}); dengan laju saat ini pengeluaran diperkirakan mencapai sekitar ${money(projectedExpense)}.`);
    if (notStarted) obs.push(isEn ? 'This cycle has not started yet.' : 'Siklus ini belum dimulai.');
    if (categories.length && categories[0].amount > 0) obs.push(isEn ? `Largest expense category: ${categories[0].name} (${fmtP(categories[0].shareOfExpense)} of expenses).` : `Kategori pengeluaran terbesar: ${categories[0].name} (${fmtP(categories[0].shareOfExpense)} dari pengeluaran).`);
    categories.filter(c => c.amount > 0 && c.prev > 0 && c.changePct != null && c.changePct >= 30 && (c.amount - c.prev) >= sel.expense * 0.03).slice(0, 3)
      .forEach(c => obs.push(isEn ? `${c.name} rose ${fmtP(c.changePct)} vs the previous cycle (${money(c.prev)} -> ${money(c.amount)}).` : `${c.name} naik ${fmtP(c.changePct)} dibanding siklus lalu (${money(c.prev)} -> ${money(c.amount)}).`));
    categories.filter(c => prev.expense > 0 && c.newThisCycle && c.amount >= sel.expense * 0.05).slice(0, 2)
      .forEach(c => obs.push(isEn ? `New spending category this cycle: ${c.name} (${money(c.amount)}).` : `Kategori pengeluaran baru pada siklus ini: ${c.name} (${money(c.amount)}).`));
    if (patterns.top10Share != null && selExpenses.length >= 10) obs.push(isEn ? `The 10 largest transactions make up ${fmtP(patterns.top10Share)} of expenses.` : `10 transaksi terbesar menyumbang ${fmtP(patterns.top10Share)} dari pengeluaran.`);
    if (patterns.weekendShare != null && sel.expense > 0) obs.push(isEn ? `${fmtP(patterns.weekendShare)} of spending happens on weekends.` : `${fmtP(patterns.weekendShare)} pengeluaran terjadi pada akhir pekan.`);
  }
  // Kategori yang naik beruntun (4 siklus terakhir naik terus, total naik >= 20%) dan berarti (>= 3% pengeluaran)
  catTrend.rows.forEach(r => {
    const v = r.values.slice(-4);
    if (v.length === 4 && v[0] > 0 && v[1] > v[0] && v[2] > v[1] && v[3] > v[2] && v[3] >= v[0] * 1.2 && v[3] >= sel.expense * 0.03) {
      obs.push(isEn ? `${r.name} has risen for 3 cycles in a row (${v.map(money).join(' -> ')}).` : `${r.name} naik 3 siklus berturut-turut (${v.map(money).join(' -> ')}).`);
    }
  });
  // Kategori "Lainnya" terlalu besar = rincian pengeluaran kurang jelas
  categories.filter(c => /lain|other/i.test(c.name) && sel.expense > 0 && c.shareOfExpense >= 15).forEach(c =>
    obs.push(isEn ? `The "${c.name}" category is ${fmtP(c.shareOfExpense)} of expenses, so part of the spending breakdown is unclear.` : `Kategori "${c.name}" mencapai ${fmtP(c.shareOfExpense)} dari pengeluaran, sehingga sebagian rincian pengeluaran kurang jelas.`));
  budgets.filter(b => b.over).forEach(b => obs.push(isEn ? `Budget exceeded: ${b.category} (${money(b.spent)} of ${money(b.budget)}).` : `Anggaran terlampaui: ${b.category} (${money(b.spent)} dari ${money(b.budget)}).`));
  if (position) {
    (position.bills || []).filter(b => b.late).forEach(b => obs.push(isEn ? `Overdue bill: ${b.name} (${money(b.amount)}).` : `Tagihan telat: ${b.name} (${money(b.amount)}).`));
    const soon = (position.bills || []).filter(b => b.soon);
    if (soon.length) obs.push(isEn ? `${soon.length} bill(s) due within 7 days, total ${money(sum(soon.map(b => b.amount)))}.` : `${soon.length} tagihan jatuh tempo dalam 7 hari, total ${money(sum(soon.map(b => b.amount)))}.`);
    if (position.emergencyFund && position.emergencyFund.targetAmount > 0) obs.push(isEn ? `Emergency fund covers ${position.emergencyFund.monthsCovered} month(s) of expenses (target ${position.emergencyFund.targetMonths}).` : `Dana darurat menutup ${position.emergencyFund.monthsCovered} bulan pengeluaran (target ${position.emergencyFund.targetMonths} bulan).`);
    if (position.ratios && position.ratios.debtToMonthlyIncome != null && position.ratios.debtToMonthlyIncome > 0) {
      const dm = position.ratios.debtToMonthlyIncome.toFixed(2);
      obs.push(isEn ? `Outstanding debt equals ${dm}x average monthly income.` : `Utang berjalan setara ${dm}x rata-rata pendapatan bulanan.`);
    }
  }
  goals.filter(g => g.overdue).forEach(g => obs.push(isEn ? `Goal past deadline: ${g.name} (${g.progress}% reached).` : `Target melewati tenggat: ${g.name} (tercapai ${g.progress}%).`));

  // ---- Catatan kualitas data --------------------------------------------------------------------
  const active = cycles.filter(c => c.income > 0 || c.expense > 0).length;
  const dataNotes = {
    cyclesWithData: active, cyclesTotal: N, uncategorized: uncategorized, withoutNotes: noNotes,
    transferCount: transferCount, historyShort: active < 3, masked: mask
  };

  // ---- Transaksi lengkap (terbaru dulu) ---------------------------------------------------------
  const CAP = 1500;
  txOut.sort((a, b) => b._ts - a._ts || b._row - a._row);
  const txTruncated = txOut.length > CAP;
  const transactions = txOut.slice(0, CAP).map(t => { delete t._ts; delete t._row; return t; });

  return {
    meta: {
      lang: isEn ? 'en' : 'id', currency: getCurrencyCode(), generatedAt: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm'),
      timezone: tz_(), cutoff: cutoff, periodLabel: sel.label, from: ymd(sel.s), to: ymd(sel.e - 86400000),
      daysTotal: dayInfo.total, daysElapsed: dayInfo.elapsed, inProgress: inProgress, notStarted: notStarted,
      month: m, year: y, options: { position: withPosition, details: withDetails, mask: mask, cycles: nc },
      txTotal: txOut.length, txTruncated: txTruncated, detailCycles: nc, detailFrom: ymd(cycles[SEL - nc + 1].s)
    },
    summary: summary, trend: trend, categories: categories, categoryTrend: catTrend, incomeSources: incomeSources, patterns: patterns,
    budgets: budgets, goals: goals, health: health, position: position, observations: obs, dataNotes: dataNotes,
    transactions: transactions
  };
}


// ---------------------------------------------------------------------------
// "Analisis pakai AI" (tombol di header): salin ringkasan + petunjuk untuk AI ke clipboard.
// Memakai laporan analisis yang sama dengan Cetak / PDF, dengan siklus berjalan sebagai siklus terpilih.
// ---------------------------------------------------------------------------

/** Bulan/tahun (kalender) yang dipetakan ke SIKLUS YANG SEDANG BERJALAN, sesuai aturan getAnalysisReport. */
function aiCurrentCycleRef_() {
  const cutoff = getCutoffDate();
  const today = new Date();
  const cur = getBillingCycle(today, cutoff).start.getTime();
  for (const d of [0, -1, 1]) {
    const ref = new Date(today.getFullYear(), today.getMonth() + d, 15);
    if (getBillingCycle(ref, cutoff).start.getTime() === cur) return { month: ref.getMonth() + 1, year: ref.getFullYear(), cutoff: cutoff };
  }
  return { month: today.getMonth() + 1, year: today.getFullYear(), cutoff: cutoff };
}

/** Teks keterangan periode untuk 1 / 3 / 6 siklus penuh + siklus yang sedang berjalan. */
function getAiAnalysisInfo(lang) {
  const isEn = lang === 'en';
  const cur = aiCurrentCycleRef_();
  const names = isEn
    ? ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    : ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const ref = k => new Date(cur.year, cur.month - 1 - k, 15);
  const nm = d => names[d.getMonth()];
  const label = (n) => {
    const to = ref(1), from = ref(n);
    if (n === 1) return nm(to) + ' ' + to.getFullYear();
    return from.getFullYear() === to.getFullYear()
      ? nm(from) + ' – ' + nm(to) + ' ' + to.getFullYear()
      : nm(from) + ' ' + from.getFullYear() + ' – ' + nm(to) + ' ' + to.getFullYear();
  };
  const running = names[cur.month - 1];
  const tail = isEn ? ', plus the running ' + running : ', plus ' + running + ' yang lagi berjalan';
  const cyc = cur.cutoff === 1 ? '' : (isEn ? ' · cycle starts on day ' + cur.cutoff : ' · siklus mulai tgl ' + cur.cutoff);
  const hints = {};
  [1, 3, 6].forEach(n => { hints[n] = label(n) + tail + cyc; });
  return { month: cur.month, year: cur.year, hints: hints };
}

/**
 * Teks ringkasan untuk ditempel ke aplikasi AI (ChatGPT / Gemini / Claude): pembuka berisi pertanyaan,
 * lalu angka per bulan, per kategori, kekayaan, skor kesehatan, dan goal.
 * n = jumlah siklus PENUH (1/3/6), ditambah siklus yang sedang berjalan.
 * scope: 'summary' (tanpa daftar transaksi) atau 'full' (dengan daftar transaksi di bagian bawah).
 */
function getAiAnalysisText(lang, n, scope) {
  const isEn = lang === 'en';
  const nFull = [1, 3, 6].indexOf(Number(n)) >= 0 ? Number(n) : 1;
  const withTx = scope === 'full';
  const cur = aiCurrentCycleRef_();
  const cutoff = cur.cutoff;
  const names = isEn
    ? ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
    : ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
  const abbr = getMonthAbbr_(lang);
  const code = getCurrencyCode();
  const cname = code === 'IDR' ? (isEn ? 'Rupiah' : 'Rupiah') : code;
  const grp = v => String(Math.round(Math.abs(v))).replace(/\B(?=(\d{3})+(?!\d))/g, isEn ? ',' : '.');
  const money = v => (v < 0 ? '-' : '') + (code === 'IDR' ? 'Rp' : code + ' ') + grp(v);
  const pct = (a, b) => (b > 0 ? Math.round(a / b * 100) : 0);
  const shortDate = d => d.getDate() + ' ' + abbr[d.getMonth()] + ' ' + d.getFullYear();

  // ---- Siklus: indeks 0 = berjalan, 1..nFull = penuh (terbaru -> lama) ----
  const cycles = [];
  for (let k = 0; k <= nFull; k++) {
    const ref = new Date(cur.year, cur.month - 1 - k, 15);
    const c = getBillingCycle(ref, cutoff);
    cycles.push({ ref: ref, s: c.start.getTime(), e: c.end.getTime(), income: 0, expense: 0, n: 0, expCat: {}, incCat: {} });
  }
  const noCat = isEn ? '(No Category)' : '(Tanpa Kategori)';
  txList_().forEach(x => {
    if (isNaN(x.ts) || x.category === 'Transfer') return;
    const cy = cycles.find(c => x.ts >= c.s && x.ts < c.e);
    if (!cy) return;
    const cat = x.category || noCat;
    cy.n++;
    if (x.type === 'Income') { cy.income += x.amount; cy.incCat[cat] = (cy.incCat[cat] || 0) + x.amount; }
    else { cy.expense += x.amount; cy.expCat[cat] = (cy.expCat[cat] || 0) + x.amount; }
  });
  // Siklus penuh yang sudah punya data (lama -> baru); siklus kosong di awal riwayat dibuang agar tidak dikira "Rp0 beneran".
  let full = cycles.slice(1).reverse();
  while (full.length && !full[0].n) full.shift();
  const running = cycles[0];

  const label = c => names[c.ref.getMonth()] + ' ' + c.ref.getFullYear();
  const rng = c => cutoff === 1 ? '' : ' (' + shortDate(new Date(c.s)) + ' – ' + shortDate(new Date(c.e - 86400000)) + ')';
  const today = new Date();
  const runNote = cutoff === 1
    ? (isEn ? 'running month, up to the ' + today.getDate() + 'th' : 'bulan berjalan, sampai tanggal ' + today.getDate())
    : (isEn ? 'running cycle, up to ' : 'siklus berjalan, sampai ') + shortDate(today);

  const r = getAnalysisReport(cur.month, cur.year, lang, { position: true, details: withTx, mask: false, cycles: nFull + 1 });
  const L = [];

  // ---- Pembuka (pertanyaan) ----
  if (isEn) {
    L.push('Hi, here is a summary of my finance records from the Alfuluz Pro app (all amounts in ' + cname + '). Please:');
    L.push('1. Find the spending that leaks the most or keeps rising.');
    L.push('2. Give me 3 suggestions I can act on next month.');
    L.push('Explain in a casual, easy-to-follow way. If anything is unclear, just ask me.');
  } else {
    L.push('Halo, ini ringkasan catatan keuanganku dari aplikasi Alfuluz Pro (semua angka dalam ' + cname + '). Tolong:');
    L.push('1. Cari pengeluaran yang paling bocor atau terus naik.');
    L.push('2. Kasih 3 saran yang bisa langsung aku lakuin bulan depan.');
    L.push('Jelasin pakai bahasa santai yang gampang dipahami. Kalau ada yang kurang jelas, tanya balik aja.');
  }
  L.push('');
  L.push(isEn ? '== PERSONAL FINANCES ==' : '== KEUANGAN PRIBADI ==');
  L.push(isEn ? 'Per month (income / expenses / left over):' : 'Per bulan (pemasukan / pengeluaran / sisa):');
  full.concat([running]).forEach(c => {
    const tag = c === running ? ' (' + runNote + ')' : rng(c);
    L.push('- ' + label(c) + tag + ': ' + money(c.income) + ' / ' + money(c.expense) + ' / ' + money(c.income - c.expense));
  });

  // ---- Kategori (siklus penuh; bila belum ada, pakai siklus berjalan) ----
  const base = full.length ? full : [running];
  const lbl = full.length ? (full.length === 1 ? (isEn ? 'last full month' : '1 bulan lengkap terakhir') : (isEn ? 'last ' + full.length + ' full months, total' : full.length + ' bulan lengkap terakhir, total')) : (isEn ? 'running month so far' : 'bulan berjalan sejauh ini');
  const section = (title, key, totalKey) => {
    const tot = {}, per = {};
    base.forEach((c, i) => Object.keys(c[key]).forEach(k => { tot[k] = (tot[k] || 0) + c[key][k]; (per[k] = per[k] || new Array(base.length).fill(0))[i] = c[key][k]; }));
    const sum = base.reduce((s, c) => s + c[totalKey], 0);
    const rows = Object.keys(tot).sort((a, b) => tot[b] - tot[a]);
    if (!rows.length) return;
    L.push('');
    L.push(title + ', ' + lbl + ':');
    const MAX = 12;
    rows.slice(0, MAX).forEach(k => {
      const trend = base.length > 1 ? (isEn ? ' | per month: ' : ' | per bulan: ') + per[k].map(v => grp(v)).join(' → ') : '';
      L.push('- ' + k + ': ' + money(tot[k]) + ' (' + pct(tot[k], sum) + '%)' + trend);
    });
    if (rows.length > MAX) { const rest = rows.slice(MAX).reduce((s, k) => s + tot[k], 0); L.push('- ' + (isEn ? 'Other (' + (rows.length - MAX) + ' more categories)' : 'Lainnya (' + (rows.length - MAX) + ' kategori lagi)') + ': ' + money(rest) + ' (' + pct(rest, sum) + '%)'); }
  };
  section(isEn ? 'Expenses by category' : 'Pengeluaran per kategori', 'expCat', 'expense');
  section(isEn ? 'Income by category' : 'Pemasukan per kategori', 'incCat', 'income');

  // ---- Kekayaan, kesehatan, goal ----
  const P = r.position;
  if (P) {
    const assets = (P.parts.accounts || 0) + (P.parts.investments || 0) + (P.parts.assets || 0);
    const ds = P.debtSummary || { totalUtang: 0, totalPiutang: 0 };
    L.push('');
    L.push((isEn ? 'Net worth now: ' : 'Kekayaan bersih sekarang: ') + money(P.netWorth) + ' (' + (isEn ? 'assets ' : 'aset ') + money(assets) + ', ' + (isEn ? 'debts ' : 'utang ') + money(ds.totalUtang) + ', ' + (isEn ? 'receivables ' : 'piutang ') + money(ds.totalPiutang) + ')');
  }
  if (r.health && r.health.totalScore != null) L.push((isEn ? 'Financial health score in the app: ' : 'Skor kesehatan keuangan di aplikasi: ') + r.health.totalScore + '/100, ' + (isEn ? 'level "' : 'level "') + r.health.label + '"');
  if (r.goals && r.goals.length) {
    L.push('');
    L.push(isEn ? 'Savings goals:' : 'Goal tabungan:');
    r.goals.forEach(g => {
      let due = '';
      const m = String(g.deadline || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (m) due = ', ' + (isEn ? 'deadline ' : 'tenggat ') + Number(m[3]) + ' ' + abbr[Number(m[2]) - 1] + ' ' + m[1];
      L.push('- ' + g.name + ': ' + (isEn ? 'saved ' : 'terkumpul ') + money(g.current) + (isEn ? ' of ' : ' dari ') + money(g.target) + due);
    });
  }
  L.push('');
  L.push(isEn
    ? 'Note: this is a summary from my own records, not an official report. ' + (withTx ? 'The transaction list (with notes) follows below.' : 'Per-transaction notes are not included.')
    : 'Catatan: ini ringkasan dari catatanku sendiri, bukan laporan resmi. ' + (withTx ? 'Daftar transaksi (beserta catatannya) ikut di bagian bawah.' : 'Catatan per transaksi nggak aku ikutkan.'));

  // ---- Daftar transaksi (opsional) ----
  if (withTx) {
    const kind = { Income: isEn ? 'Income' : 'Pemasukan', Expense: isEn ? 'Expense' : 'Pengeluaran', TransferOut: isEn ? 'Transfer out' : 'Transfer keluar', TransferIn: isEn ? 'Transfer in' : 'Transfer masuk' };
    const skipNote = isEn ? '(No Notes)' : '(Tanpa Keterangan)';
    L.push('');
    L.push((isEn ? '== TRANSACTIONS (' + r.meta.txTotal + ' in total, newest first' : '== DAFTAR TRANSAKSI (' + r.meta.txTotal + ' transaksi, terbaru dulu') + (r.meta.txTruncated ? (isEn ? '; only the newest ' + r.transactions.length + ' shown' : '; hanya ' + r.transactions.length + ' terbaru yang ditampilkan') : '') + ') ==');
    L.push(isEn ? 'Date | Type | Category | Amount | Account | Notes' : 'Tanggal | Jenis | Kategori | Jumlah | Akun | Catatan');
    r.transactions.forEach(t => L.push([t.date, kind[t.kind] || t.kind, t.category, money(t.amount), t.account, t.notes === skipNote ? '' : t.notes].join(' | ')));
  }
  return L.join('\n') + '\n';
}
/* ===== Assets.js ===== */
/**
 * Alfuluz Pro v2 -- Aset fisik (kendaraan, properti, elektronik, dll)
 * Sheet 'Aset': [Nama, Kategori, Tanggal Beli, Nilai Beli, Nilai Sekarang, Notes]
 */

// Estimasi laju penyusutan/kenaikan nilai per tahun (kasar, bukan angka pasti).
const ASSET_ANNUAL_RATE_ = {
  'Kendaraan': -0.10,
  'Properti': 0.03,
  'Elektronik': -0.20,
  'Perhiasan': 0.02,
  'Furnitur': -0.08,
  'Lainnya': 0
};
const ASSET_MIN_VALUE_RATIO_ = 0.05;

function calculateAutoAssetValue_(category, purchaseValue, purchaseDate) {
  if (!purchaseValue || purchaseValue <= 0) return null;
  const rate = ASSET_ANNUAL_RATE_[category];
  if (rate === undefined) return null;
  const d = purchaseDate instanceof Date ? purchaseDate : new Date(purchaseDate);
  if (isNaN(d.getTime())) return null;
  const years = Math.max(0, (new Date() - d) / (1000 * 60 * 60 * 24 * 365.25));
  let v = purchaseValue * Math.pow(1 + rate, years);
  const floor = purchaseValue * ASSET_MIN_VALUE_RATIO_;
  if (v < floor) v = floor;
  return Math.round(v);
}

function getAssets() {
  try {
    const t = table_('Aset');
    const integrationEnabled = settingBool_('INCLUDE_ASSETS', true);
    const assets = [];
    t.rows.forEach((row, i) => {
      if (!row[0]) return;
      const purchaseValue = num_(row[3]);
      const currentValue = num_(row[4]);
      const change = currentValue - purchaseValue;
      const pd = toDate_(row[2]);
      assets.push({
        id: row[6],
        name: row[0],
        category: row[1],
        purchaseDate: !isNaN(pd.getTime()) ? pd.toISOString() : '',
        purchaseValue: purchaseValue,
        currentValue: currentValue,
        change: change,
        changePct: purchaseValue > 0 ? (change / purchaseValue) * 100 : 0,
        suggestedValue: calculateAutoAssetValue_(row[1], purchaseValue, pd),
        notes: row[5] || ''
      });
    });
    const totalPurchaseValue = assets.reduce((s, a) => s + a.purchaseValue, 0);
    const totalCurrentValue = assets.reduce((s, a) => s + a.currentValue, 0);
    return {
      assets: assets,
      totalPurchaseValue: totalPurchaseValue,
      totalCurrentValue: totalCurrentValue,
      totalChange: totalCurrentValue - totalPurchaseValue,
      integrationEnabled: integrationEnabled
    };
  } catch (e) {
    return { assets: [], totalPurchaseValue: 0, totalCurrentValue: 0, totalChange: 0, integrationEnabled: true, error: 'ERROR: ' + e.message };
  }
}

function toggleAssetIntegration(enabled) {
  updateSetting('INCLUDE_ASSETS', enabled);
  return { success: true };
}

function addAsset(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    if (!name) return { success: false, error: 'Nama aset tidak boleh kosong.' };
    const purchaseValue = Number(data.purchaseValue) || 0;
    const purchaseDate = parseDateInput_(data.purchaseDate) || new Date();

    let currentValue;
    if (data.currentValue !== undefined && data.currentValue !== '' && data.currentValue !== null) {
      currentValue = Number(data.currentValue);
    } else {
      const auto = calculateAutoAssetValue_(data.category, purchaseValue, purchaseDate);
      currentValue = auto !== null ? auto : purchaseValue;
    }
    appendRows_('Aset', [[name, data.category, purchaseDate, purchaseValue, currentValue, data.notes || '']]);
    return { success: true };
  });
}

function validAssetRow_(id) {
  return rowForId_('Aset', id);
}

function recalculateAssetValue(id) {
  return withLock_(() => {
    const row = validAssetRow_(id);
    if (row === -1) return { success: false, error: 'Aset tidak ditemukan' };
    const r = table_('Aset').rows[row - 2];
    const auto = calculateAutoAssetValue_(r[1], num_(r[3]), r[2]);
    if (auto === null) return { success: false, error: 'Kategori ini belum punya estimasi otomatis.' };
    setCell_('Aset', row, 5, auto);
    return { success: true, newValue: auto };
  });
}

function updateAssetValue(id, newValue) {
  return withLock_(() => {
    const row = validAssetRow_(id);
    if (row === -1) return { success: false, error: 'Aset tidak ditemukan' };
    const num = Number(newValue);
    if (isNaN(num) || num < 0) return { success: false, error: 'Nilai tidak valid.' };
    setCell_('Aset', row, 5, num);
    return { success: true };
  });
}

function deleteAsset(id) {
  return withLock_(() => {
    const row = validAssetRow_(id);
    if (row === -1) return { success: false };
    deleteRow_('Aset', row);
    return { success: true };
  });
}

/* ===== Backup.js ===== */
/**
 * Alfuluz Pro v2 -- Cadangan data.
 * exportAllData(): seluruh isi sheet dalam satu objek JSON (diunduh oleh frontend).
 * restoreFromBackup(json): memulihkan dari berkas itu (MENIMPA data saat ini).
 * Kunci API AI disimpan di UserProperties, bukan di sheet, jadi tidak ikut dicadangkan.
 */
const BACKUP_SHEETS_ = ['Transactions', 'Accounts', 'Categories', 'Goals', 'Bills', 'Investments',
  'Hutang Piutang', 'Pemasukan Berulang', 'Aset', 'Budgets', 'Settings', 'HealthScoreHistory', 'NetWorthHistory'];
const BACKUP_REQUIRED_ = ['Transactions', 'Accounts', 'Categories'];

function backupEncode_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : { __d: v.getTime() };
  if (v === null || v === undefined) return '';
  return v;
}
function backupDecode_(v) {
  if (v && typeof v === 'object' && typeof v.__d === 'number') return new Date(v.__d);
  return v === null || v === undefined ? '' : v;
}

function exportAllData() {
  setupDatabase();
  const out = { app: 'alfuluz-pro', version: APP_VERSION_, exportedAt: new Date().toISOString(), counts: {}, sheets: {} };
  BACKUP_SHEETS_.forEach(function (name) {
    const t = table_(name);
    const rows = t.rows
      .filter(function (r) { return r.some(function (v) { return v !== '' && v !== null && v !== undefined; }); })
      .map(function (r) { return r.map(backupEncode_); });
    out.sheets[name] = { headers: t.headers.slice(), rows: rows };
    out.counts[name] = rows.length;
  });
  // Watchlist Pasar: hanya simbol/label/tipe (harga diambil ulang dari internet).
  try {
    const ws = ensureMarketWatchlistSheet_();
    const last = ws.getLastRow();
    const wr = last > 1 ? ws.getRange(2, 1, last - 1, 3).getValues().filter(function (r) { return r[0]; }) : [];
    out.sheets['Watchlist Pasar'] = { headers: ['Symbol', 'Label', 'Type'], rows: wr };
    out.counts['Watchlist Pasar'] = wr.length;
  } catch (e) {}
  return out;
}

function restoreFromBackup(payload) {
  let data = payload;
  if (typeof payload === 'string') {
    try { data = JSON.parse(payload); } catch (e) { return { success: false, error: 'Berkas bukan JSON yang valid.' }; }
  }
  if (!data || data.app !== 'alfuluz-pro' || !data.sheets || typeof data.sheets !== 'object') {
    return { success: false, error: 'Berkas ini bukan cadangan Alfuluz Pro.' };
  }
  for (let i = 0; i < BACKUP_REQUIRED_.length; i++) {
    const s = data.sheets[BACKUP_REQUIRED_[i]];
    if (!s || !Array.isArray(s.headers) || !Array.isArray(s.rows)) {
      return { success: false, error: 'Cadangan tidak lengkap: sheet ' + BACKUP_REQUIRED_[i] + ' tidak ada.' };
    }
  }

  setupDatabase();
  const counts = {};
  try {
    withLock_(function () {
      BACKUP_SHEETS_.forEach(function (name) {
        const src = data.sheets[name];
        if (!src || !Array.isArray(src.headers) || !Array.isArray(src.rows)) return;
        const t = table_(name);
        const idx = {};
        src.headers.forEach(function (h, i) { const k = String(h).trim().toLowerCase(); if (k && idx[k] === undefined) idx[k] = i; });
        const out = src.rows.map(function (row) {
          return t.headers.map(function (h) {
            const k = String(h).trim().toLowerCase();
            return idx[k] === undefined ? '' : backupDecode_(row[idx[k]]);
          });
        });
        const sh = t.sh;
        if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(1, sh.getLastColumn())).clearContent();
        if (out.length) {
          if (sh.getMaxRows() < out.length + 1) sh.insertRowsAfter(sh.getMaxRows(), out.length + 1 - sh.getMaxRows());
          sh.getRange(2, 1, out.length, t.headers.length).setValues(out);
        }
        counts[name] = out.length;
        invalidate_(name);
      });

      const wl = data.sheets['Watchlist Pasar'];
      if (wl && Array.isArray(wl.rows)) {
        const ws = ensureMarketWatchlistSheet_(true);
        if (ws.getLastRow() > 1) ws.getRange(2, 1, ws.getLastRow() - 1, GF_HEADERS_.length).clearContent();
        wl.rows.forEach(function (r, i) {
          if (!r[0]) return;
          ws.getRange(i + 2, 1, 1, 3).setValues([[r[0], r[1] || r[0], r[2] || 'Lainnya']]);
          setGfFormulasForRow_(ws, i + 2, r[0]);
        });
        counts['Watchlist Pasar'] = wl.rows.length;
      }
    }, 30000);
  } catch (e) {
    clearCaches(); resetMemo_();
    return { success: false, error: 'Pemulihan gagal: ' + e.message };
  }
  clearCaches();
  resetMemo_();
  return { success: true, counts: counts };
}

/* ===== Bills.js ===== */
/**
 * Alfuluz Pro v2 -- Tagihan (Bills) & Pemasukan Berulang
 *
 * Bills: [Bill Name, Amount, Due Date, Status('Paid'|'Pending'), Frequency('Monthly'|'Yearly'|'Weekly'|'Once'), AutoPay, AutoPayAccount]
 * Id baris yang dikirim ke frontend = nomor baris SEBENARNYA di sheet.
 */

function billsBare_() {
  const t = table_('Bills');
  const out = [];
  t.rows.forEach((r, i) => {
    if (!r[0]) return;
    out.push({ row: i + 2, name: r[0], amount: num_(r[1]), due: toDate_(r[2]), status: r[3], frequency: r[4], autoPay: r[5] === true, autoPayAccount: r[6] || '', id: r[7] });
  });
  return out;
}

/** Geser tagihan yang sudah Paid dan lewat jatuh tempo ke siklus berikutnya (tulis hanya bila perlu). */
function autoResetBills() {
  const today = startOfToday_();
  const todo = billsBare_().filter(b => b.status === 'Paid' && b.frequency !== 'Once' && !isNaN(b.due.getTime()) && today > b.due);
  if (!todo.length) return;
  withLock_(() => {
    todo.forEach(b => {
      const unit = b.frequency === 'Monthly' ? 'month' : b.frequency === 'Yearly' ? 'year' : b.frequency === 'Weekly' ? 'week' : null;
      if (!unit) return;
      const next = advanceDueDate_(b.due, unit, today);
      setRowRange_('Bills', b.row, 3, [next, 'Pending']);
    });
  });
}

/**
 * Auto-bayar: tagihan autoPay=true berstatus Pending yang jatuh tempo dibayar
 * otomatis dari akun yang dipilih. Dipanggil saat aplikasi dibuka dan oleh
 * trigger harian (lihat setupAutoPayTrigger).
 */
function processAutoPayBills() {
  const today = startOfToday_();
  const due = billsBare_().filter(b => b.autoPay && b.status === 'Pending' && b.autoPayAccount && !isNaN(b.due.getTime()) && new Date(b.due.getFullYear(), b.due.getMonth(), b.due.getDate()) <= today);
  if (!due.length) return { success: true, processed: 0, names: [] };

  let lockOk = true;
  try {
    return withLock_(() => {
      const names = [];
      // baca ulang di dalam lock supaya tidak ada pembayaran ganda
      resetMemo_();
      billsBare_().filter(b => b.autoPay && b.status === 'Pending' && b.autoPayAccount && !isNaN(b.due.getTime()) && new Date(b.due.getFullYear(), b.due.getMonth(), b.due.getDate()) <= today)
        .forEach(b => {
          try { markBillAsPaid(b.id, b.autoPayAccount); names.push(b.name); } catch (e) { /* akun hilang dsb: lewati */ }
        });
      return { success: true, processed: names.length, names: names };
    }, 10000);
  } catch (e) {
    lockOk = false;
    return { success: true, processed: 0, names: [] };
  }
}

function setupAutoPayTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processAutoPayBills') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('processAutoPayBills').timeBased().everyDays(1).atHour(6).create();
  return { success: true };
}

function isAutoPayTriggerActive() {
  return ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'processAutoPayBills');
}

function disableAutoPayTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'processAutoPayBills') ScriptApp.deleteTrigger(t);
  });
  return { success: true };
}

function getAllBills() {
  processAutoPayBills();
  autoResetBills();
  const today = startOfToday_();

  const bills = billsBare_().map(b => {
    const due = new Date(b.due.getTime());
    due.setHours(0, 0, 0, 0);
    return {
      id: b.id,
      name: b.name,
      amount: b.amount,
      dueDate: isNaN(due.getTime()) ? '' : due.toISOString(),
      daysLeft: isNaN(due.getTime()) ? 9999 : daysBetween_(today, due),
      status: b.status,
      frequency: b.frequency,
      autoPay: b.autoPay,
      autoPayAccount: b.autoPayAccount
    };
  });

  // Tagihan otomatis untuk akun kewajiban (kartu kredit / paylater) yang saldonya minus.
  try {
    const nextMonthFirst = new Date(today.getFullYear(), today.getMonth() + 1, 1);
    getAccounts().forEach(acc => {
      if (LIABILITY_ACCOUNT_TYPES_.includes(acc.type) && acc.balance < 0) {
        // Jatuh tempo mengikuti tanggal kartu bila diisi; kalau tidak, tanggal 1 bulan depan.
        const due = nextDueDate_(acc.dueDay, today) || nextMonthFirst;
        bills.push({
          id: 'auto-' + acc.name,
          name: 'Tagihan ' + acc.name,
          amount: Math.abs(acc.balance),
          dueDate: due.toISOString(),
          daysLeft: daysBetween_(today, due),
          status: 'Pending',
          frequency: 'Auto'
        });
      }
    });
  } catch (e) {}

  return bills.sort((a, b) => a.daysLeft - b.daysLeft);
}

function getUpcomingBills() {
  return getAllBills().filter(b => b.status !== 'Paid').slice(0, 3);
}

function addBill(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    const amount = Number(data.amount);
    const due = parseDateInput_(data.dueDate);
    if (!name) return { success: false, error: 'Nama tagihan tidak boleh kosong.' };
    if (!isFinite(amount) || amount <= 0) return { success: false, error: 'Nominal tagihan tidak valid.' };
    if (!due) return { success: false, error: 'Tanggal jatuh tempo tidak valid.' };
    appendRows_('Bills', [[name, amount, due, 'Pending', data.frequency || 'Monthly', data.autoPay === true, data.autoPay === true ? (data.autoPayAccount || '') : '']]);
    return { success: true };
  });
}

function markBillAsPaid(id, accountName) {
  return withLock_(() => {
    const bill = billsBare_().find(b => Number(b.id) === Number(id));
    if (!bill) throw new Error('Tagihan tidak ditemukan.');
    const rowId = bill.row;
    // Transaksi dicatat DULU, status 'Paid' BELAKANGAN: kalau pencatatan gagal,
    // tagihan tetap Pending dan aman dicoba ulang (tidak ada uang yang "hilang").
    if (accountName) {
      addTransactionInternal_({
        type: 'Expense', amount: bill.amount,
        category: 'Tagihan & Utilitas', account: accountName,
        notes: 'Pembayaran tagihan: ' + bill.name
      });
    }
    setCell_('Bills', rowId, 4, 'Paid');
    return { success: true };
  });
}

function payAutoBill(sourceAccount, liabilityAccount, amount) {
  return withLock_(() => {
    addTransactionInternal_({
      type: 'Transfer',
      amount: amount,
      fromAccount: sourceAccount,
      toAccount: liabilityAccount,
      notes: 'Pelunasan tagihan otomatis: ' + liabilityAccount
    });
    return { success: true };
  });
}

function deleteBill(id) {
  return withLock_(() => {
    const bill = billsBare_().find(b => Number(b.id) === Number(id));
    if (!bill) return { success: false };
    deleteRow_('Bills', bill.row);
    return { success: true };
  });
}

// ===========================================================================
// Pemasukan Berulang: [Nama, Jumlah, Tanggal Berikutnya, Status('Menunggu'|'Diterima'), Frekuensi('Bulanan'|'Tahunan'|'Mingguan'|'Harian'|'Sekali')]
// ===========================================================================
function incomesBare_() {
  const t = table_('Pemasukan Berulang');
  const out = [];
  t.rows.forEach((r, i) => {
    if (!r[0]) return;
    out.push({ row: i + 2, id: r[5], name: r[0], amount: num_(r[1]), next: toDate_(r[2]), status: r[3], frequency: r[4] });
  });
  return out;
}

function autoResetRecurringIncomes() {
  const today = startOfToday_();
  const todo = incomesBare_().filter(b => b.status === 'Diterima' && b.frequency !== 'Sekali' && !isNaN(b.next.getTime()) && today > b.next);
  if (!todo.length) return;
  withLock_(() => {
    todo.forEach(b => {
      const unit = b.frequency === 'Bulanan' ? 'month' : b.frequency === 'Tahunan' ? 'year' : b.frequency === 'Mingguan' ? 'week' : b.frequency === 'Harian' ? 'day' : null;
      if (!unit) return;
      const next = advanceDueDate_(b.next, unit, today);
      setRowRange_('Pemasukan Berulang', b.row, 3, [next, 'Menunggu']);
    });
  });
}

function getAllRecurringIncomes() {
  autoResetRecurringIncomes();
  const today = startOfToday_();
  return incomesBare_().map(b => {
    const next = new Date(b.next.getTime());
    next.setHours(0, 0, 0, 0);
    return {
      id: b.id, name: b.name, amount: b.amount,
      nextDate: isNaN(next.getTime()) ? '' : next.toISOString(),
      daysLeft: isNaN(next.getTime()) ? 9999 : daysBetween_(today, next),
      status: b.status, frequency: b.frequency
    };
  }).sort((a, b) => a.daysLeft - b.daysLeft);
}

function getUpcomingIncomes() {
  return getAllRecurringIncomes().filter(i => i.status !== 'Diterima').slice(0, 3);
}

function addRecurringIncome(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    const amount = Number(data.amount);
    const next = parseDateInput_(data.nextDate);
    if (!name) return { success: false, error: 'Nama pemasukan tidak boleh kosong.' };
    if (!isFinite(amount) || amount <= 0) return { success: false, error: 'Nominal tidak valid.' };
    if (!next) return { success: false, error: 'Tanggal tidak valid.' };
    appendRows_('Pemasukan Berulang', [[name, amount, next, 'Menunggu', data.frequency || 'Bulanan']]);
    return { success: true };
  });
}

function markIncomeAsReceived(id, accountName) {
  return withLock_(() => {
    const inc = incomesBare_().find(b => Number(b.id) === Number(id));
    if (!inc) return { success: false, error: 'Data tidak ditemukan' };
    const rowId = inc.row;
    if (accountName) {
      // Kategori 'Gaji' bila ada; kalau tidak, kategori Income pertama.
      const cats = categoryList_().filter(c => c.type === 'Income');
      const cat = cats.some(c => c.name === 'Gaji') ? 'Gaji' : (cats[0] ? cats[0].name : 'Gaji');
      addTransactionInternal_({
        type: 'Income', amount: inc.amount, category: cat, account: accountName,
        notes: 'Pemasukan berulang: ' + inc.name
      });
    }
    setCell_('Pemasukan Berulang', rowId, 4, 'Diterima');
    return { success: true };
  });
}

function deleteRecurringIncome(id) {
  return withLock_(() => {
    const inc = incomesBare_().find(b => Number(b.id) === Number(id));
    if (!inc) return { success: false };
    deleteRow_('Pemasukan Berulang', inc.row);
    return { success: true };
  });
}

// ===========================================================================
// "Aman dipakai": uang harian yang benar-benar bebas dipakai sampai gajian berikutnya.
//   = saldo rekening harian (Bank / E-Wallet / Tunai, di luar dana darurat & akun terhubung investasi)
//     - tagihan, cicilan/utang, dan tagihan kartu kredit yang jatuh tempo SEBELUM gajian.
// Tanggal gajian = Tanggal Cut-off di Pengaturan. Pemasukan yang belum masuk tidak dihitung.
// ===========================================================================
const SAFE_DAILY_TYPES_ = ['Bank', 'E-Wallet', 'Cash'];

function getSafeToSpend() {
  const today = startOfToday_();
  const cut = Math.min(28, Math.max(1, Math.floor(Number(getCutoffDate()) || 1)));
  // Gajian berikutnya = tanggal cut-off terdekat SETELAH hari ini (hari ini = awal siklus baru).
  let payday = new Date(today.getFullYear(), today.getMonth(), cut);
  if (payday.getTime() <= today.getTime()) payday = new Date(today.getFullYear(), today.getMonth() + 1, cut);
  const daysLeft = Math.max(1, daysBetween_(today, payday));
  const endDate = new Date(payday.getFullYear(), payday.getMonth(), payday.getDate() - 1);

  const accs = getAccounts().filter(a => SAFE_DAILY_TYPES_.indexOf(a.type) !== -1 && !a.isEmergencyFund && !a.isLinkedToInvestment && !a.excludeFromNetWorth);
  const balance = accs.reduce((s, a) => s + a.balance, 0);
  const types = SAFE_DAILY_TYPES_.filter(ty => accs.some(a => a.type === ty));

  const items = [];
  const before = d => d.getTime() < payday.getTime();
  getAllBills().forEach(b => {
    if (b.status === 'Paid' || !(b.amount > 0)) return;
    const due = new Date(b.dueDate);
    if (isNaN(due.getTime()) || !before(due)) return;
    items.push({ name: b.name, amount: b.amount, date: notifYmd_(due), kind: String(b.id).indexOf('auto-') === 0 ? 'card' : 'bill', overdue: b.daysLeft < 0 });
  });
  getDebts().forEach(d => {
    if (d.type !== 'Utang' || d.status === 'Lunas' || !(d.remaining > 0) || !d.dueDate) return;
    const due = new Date(d.dueDate);
    if (isNaN(due.getTime()) || !before(due)) return;
    items.push({ name: d.name, amount: d.remaining, date: notifYmd_(due), kind: 'debt', overdue: d.daysLeft < 0 });
  });
  items.sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : 0);

  const total = items.reduce((s, x) => s + x.amount, 0);
  const safe = balance - total;
  return {
    cutoffDay: cut, cutoffSet: isCutoffSet_(), payday: notifYmd_(payday), endDate: notifYmd_(endDate), daysLeft: daysLeft,
    daily: { balance: balance, count: accs.length, types: types },
    obligations: items, obligationsTotal: total,
    safe: safe, perDay: safe > 0 ? Math.floor(safe / daysLeft) : 0
  };
}
/* ===== Budgets.js ===== */
/**
 * Alfuluz Pro v2 -- Anggaran (Budgets) & Target (Goals)
 */

function budgetActive_(raw) {
  return (raw === '' || raw === null || raw === undefined) ? true : (raw === true || String(raw).toUpperCase() === 'TRUE');
}

function getBudgets(month, year) {
  const t = table_('Budgets');
  const budgetMap = {};
  t.rows.forEach(r => {
    if (!r[0]) return;
    budgetMap[r[0]] = { amount: num_(r[1]), active: budgetActive_(r[2]) };
  });

  // Total pengeluaran per kategori pada siklus bulan yang diminta (satu kali lewat).
  const ref = new Date(Number(year), Number(month), 15);
  const cycle = getBillingCycle(ref, getCutoffDate());
  const s = cycle.start.getTime(), e = cycle.end.getTime();
  const spentMap = {};
  txList_().forEach(x => {
    if (x.type !== 'Expense') return;
    if (x.ts >= s && x.ts < e) spentMap[x.category] = (spentMap[x.category] || 0) + x.amount;
  });

  const result = Object.keys(budgetMap)
    .filter(c => budgetMap[c].amount > 0)
    .map(cat => {
      const budget = budgetMap[cat].amount;
      const spent = spentMap[cat] || 0;
      return {
        category: cat,
        budget: budget,
        active: budgetMap[cat].active,
        spent: spent,
        remaining: budget - spent,
        percentage: Math.min(100, Math.round((spent / budget) * 100))
      };
    });

  // Aktif dulu, lalu budget terbesar.
  return result.sort((a, b) => (b.active - a.active) || b.budget - a.budget || b.spent - a.spent);
}

function toggleBudgetActive(category, isActive) {
  return withLock_(() => {
    const t = table_('Budgets');
    for (let i = 0; i < t.rows.length; i++) {
      if (t.rows[i][0] === category) {
        setCell_('Budgets', i + 2, 3, !!isActive);
        return { success: true };
      }
    }
    return { success: false, error: 'Category not found' };
  });
}

function saveBudget(category, amount) {
  return withLock_(() => {
    category = String(category == null ? '' : category).trim();
    const amt = Number(amount);
    if (!category) return { success: false, error: 'Kategori tidak boleh kosong.' };
    if (!isFinite(amt) || amt < 0) return { success: false, error: 'Nominal budget tidak valid.' };
    const t = table_('Budgets');
    for (let i = 0; i < t.rows.length; i++) {
      if (t.rows[i][0] === category) {
        // Edit nominal tidak mengubah status aktif/nonaktif yang sudah ada.
        setCell_('Budgets', i + 2, 2, amt);
        return { success: true };
      }
    }
    appendRows_('Budgets', [[category, amt, true]]);
    return { success: true };
  });
}

// ---------------------------------------------------------------------------
// Goals
// ---------------------------------------------------------------------------
// Kolom opsional sheet Goals dicari lewat header (lihat OPTIONAL_COLS_), sehingga sheet lama tanpa kolom itu tetap jalan.
const GOAL_PHOTO_MAX_ = 49000; // batas sel Google Sheets 50.000 karakter

function goalCol_(t, key) {
  if (key === 'photo') return t.optIdx;
  const i = t.extraIdx ? t.extraIdx[key] : undefined;
  return i === undefined ? -1 : i;
}
function goalCell_(t, row, key) {
  const i = goalCol_(t, key);
  return i >= 0 && i < row.length ? row[i] : '';
}
function parseGoalAccounts_(v) {
  try {
    const a = JSON.parse(String(v == null ? '' : v));
    return Array.isArray(a) ? a.map(String).filter(Boolean) : [];
  } catch (e) { return []; }
}
function goalHasPhoto_(v) { return typeof v === 'string' && v.indexOf('data:image/') === 0; }

function getActiveGoals() {
  const t = table_('Goals');
  let balances = null;
  const list = t.rows.filter(r => r[0]).map(row => {
    const target = num_(row[1]);
    const source = goalCell_(t, row, 'source') === 'accounts' ? 'accounts' : 'manual';
    const accounts = source === 'accounts' ? parseGoalAccounts_(goalCell_(t, row, 'accounts')) : [];
    let current = num_(row[2]);
    let linked = 0;
    if (source === 'accounts') {
      if (!balances) { balances = {}; getAccounts().forEach(a => { if (balances[a.name] === undefined) balances[a.name] = a.balance; }); }
      let sum = 0;
      accounts.forEach(n => { if (balances[n] !== undefined) { sum += balances[n]; linked++; } });
      current = Math.max(0, sum);
    }
    return {
      name: row[0],
      target: target,
      current: current,
      progress: target > 0 ? Math.min(100, Math.round((current / target) * 100)) : 0,
      deadline: isoOrRaw_(row[3]),
      kind: goalCell_(t, row, 'kind') === 'side' ? 'side' : 'main',
      icon: String(goalCell_(t, row, 'icon') || ''),
      source: source,
      accounts: accounts,
      linkedCount: linked,
      hasPhoto: goalHasPhoto_(goalCell_(t, row, 'photo'))
    };
  });
  // Goal utama lebih dulu, lalu sampingan (urutan sheet dipertahankan di dalam tiap kelompok).
  return list.filter(g => g.kind !== 'side').concat(list.filter(g => g.kind === 'side'));
}

/** Foto sampul per goal (peta nama -> data URL). Dipisah dari getActiveGoals agar bundle awal tetap ringan. */
function getGoalPhotos() {
  const t = table_('Goals');
  const out = {};
  t.rows.forEach(r => {
    if (!r[0]) return;
    const p = goalCell_(t, r, 'photo');
    if (goalHasPhoto_(p) && out[r[0]] === undefined) out[r[0]] = p;
  });
  return out;
}

/**
 * Simpan goal (baru atau ubah). data = { originalName?, name, target, current, deadline, kind, icon,
 * source: 'manual'|'accounts', accounts: [nama rekening], photo? }.
 * photo: tidak dikirim = pertahankan foto lama; '' = hapus; 'data:image/...' = ganti.
 */
function saveGoal(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    const orig = data.originalName == null ? '' : String(data.originalName);
    const target = Number(data.target);
    if (!name) return { success: false, error: 'Nama target tidak boleh kosong.' };
    if (!isFinite(target) || target <= 0) return { success: false, error: 'Nominal target tidak valid.' };

    const t = table_('Goals');
    let idx = -1;
    if (orig) {
      idx = t.rows.findIndex(r => r[0] === orig);
      if (idx === -1) return { success: false, error: 'Target tidak ditemukan.' };
    }
    const low = name.toLowerCase();
    for (let i = 0; i < t.rows.length; i++) {
      if (i !== idx && String(t.rows[i][0]).trim().toLowerCase() === low) return { success: false, error: 'Sudah ada target bernama "' + name + '".' };
    }

    const kind = data.kind === 'side' ? 'side' : 'main';
    const icon = /^[a-z]{1,16}$/.test(String(data.icon || '')) ? String(data.icon) : '';
    const deadline = data.deadline ? (parseDateInput_(data.deadline) || '') : '';

    let source = data.source === 'accounts' ? 'accounts' : 'manual';
    let accNames = [];
    let current = Math.max(0, num_(data.current));
    if (source === 'accounts') {
      const bal = {};
      getAccounts().forEach(a => { if (bal[a.name] === undefined) bal[a.name] = a.balance; });
      const want = Array.isArray(data.accounts) ? data.accounts : [];
      want.forEach(n => { n = String(n); if (bal[n] !== undefined && accNames.indexOf(n) === -1) accNames.push(n); });
      if (!accNames.length) return { success: false, error: 'Pilih minimal satu rekening.' };
      current = Math.max(0, accNames.reduce((s, n) => s + bal[n], 0));
    }

    const row = idx >= 0 ? t.rows[idx].slice() : [];
    while (row.length < t.cols) row.push('');
    let photo = idx >= 0 ? goalCell_(t, row, 'photo') : '';
    if (data.photo !== undefined && data.photo !== null) {
      const p = String(data.photo);
      if (p === '') photo = '';
      else {
        if (!goalHasPhoto_(p)) return { success: false, error: 'Format foto tidak dikenali.' };
        if (p.length > GOAL_PHOTO_MAX_) return { success: false, error: 'Foto terlalu besar. Pilih gambar yang lebih kecil.' };
        photo = p;
      }
    }
    row[0] = name; row[1] = target; row[2] = current; row[3] = deadline;
    const put = (key, v) => { const i = goalCol_(t, key); if (i >= 0) row[i] = v; };
    put('photo', photo); put('icon', icon); put('kind', kind); put('source', source);
    put('accounts', source === 'accounts' ? JSON.stringify(accNames) : '');

    if (idx >= 0) setRowRange_('Goals', idx + 2, 1, row);
    else appendRows_('Goals', [row]);
    return { success: true, name: name };
  });
}

function addGoal(data) {
  data = Object.assign({}, data || {});
  delete data.originalName;
  return saveGoal(data);
}

function updateGoalAmount(name, addAmount) {
  return withLock_(() => {
    const t = table_('Goals');
    for (let i = 0; i < t.rows.length; i++) {
      if (t.rows[i][0] === name) {
        if (goalCell_(t, t.rows[i], 'source') === 'accounts') return { success: false, error: 'Target ini mengikuti saldo rekening. Ubah lewat Edit target.' };
        setCell_('Goals', i + 2, 3, Math.max(0, num_(t.rows[i][2]) + num_(addAmount)));
        return { success: true };
      }
    }
    return { success: false };
  });
}

/** Rekening diganti nama / dihapus: perbarui daftar rekening di goal yang memakainya. */
function goalsAccountChanged_(oldName, newName) {
  const t = table_('Goals');
  const ai = goalCol_(t, 'accounts'), si = goalCol_(t, 'source');
  if (ai < 0 || si < 0) return;
  t.rows.forEach((r, i) => {
    if (!r[0] || r[si] !== 'accounts') return;
    const list = parseGoalAccounts_(r[ai]);
    if (list.indexOf(oldName) === -1) return;
    const next = newName ? list.map(n => n === oldName ? newName : n) : list.filter(n => n !== oldName);
    if (next.length) setCell_('Goals', i + 2, ai + 1, JSON.stringify(next));
    else { setCell_('Goals', i + 2, si + 1, 'manual'); setCell_('Goals', i + 2, ai + 1, ''); } // tanpa rekening tersisa -> nilai tersimpan terakhir
  });
}

function deleteGoal(name) {
  return withLock_(() => {
    const t = table_('Goals');
    for (let i = 0; i < t.rows.length; i++) {
      if (t.rows[i][0] === name) { deleteRow_('Goals', i + 2); return { success: true }; }
    }
    return { success: false };
  });
}
/* ===== Bundle.js ===== */
/**
 * Alfuluz Pro v2 -- Bundle awal: satu panggilan google.script.run menggantikan
 * ~13 panggilan saat aplikasi dibuka. Setiap bagian dibungkus try/catch sehingga
 * kegagalan satu modul tidak menjatuhkan seluruh startup.
 */
function safe_(fn, fallback) {
  try { return fn(); } catch (e) { return fallback; }
}

function getInitialBundle() {
  setupDatabase();
  const lang = getAppLanguage();
  const out = {
    language: lang,
    theme: getAppTheme(),
    currency: getCurrencyCode(),
    userName: getUserName(),
    cutoff: safe_(getCutoffDate, 1),
    categories: safe_(getCategories, []),
    accounts: safe_(getAccounts, []),
    dashboard: safe_(getDashboardData, null),
    analytics: safe_(() => getAnalyticsData(lang), null),
    goals: safe_(getActiveGoals, []),
    upcomingBills: safe_(getUpcomingBills, []),
    autoPay: safe_(processAutoPayBills, { success: true, processed: 0, names: [] }),
    freedom: safe_(() => getFinancialFreedomData(lang), null),
    level: safe_(() => getFinancialFreedomLevelData(lang), null),
    emergency: safe_(getEmergencyFundData, null),
    netWorthN: nwYtdCount_(),
    netWorth: safe_(() => getNetWorthHistory(lang, nwYtdCount_()), null)
  };
  return out;
}

/**
 * Data menu-menu lain (Akun, Hutang/Piutang, Tagihan, Investasi, Aset, Budget, Kalender, Pengaturan)
 * dalam SATU panggilan. Klien memanggilnya di latar setelah Beranda tampil dan menaruh hasilnya di cache,
 * sehingga membuka menu terasa instan. Setiap bagian dibungkus safe_ (satu modul gagal tidak menjatuhkan yang lain);
 * sheet dibaca sekali per eksekusi berkat memo di Core.js. Transaksi (bisa besar) diambil terpisah oleh klien.
 */
function getPagesBundle(lang, month, year) {
  const L = lang === 'en' ? 'en' : 'id';
  const m = (typeof month === 'number' && month >= 0 && month <= 11) ? month : new Date().getMonth();
  const y = (typeof year === 'number' && year > 2000) ? year : new Date().getFullYear();
  return {
    categoriesWithColors: safe_(getCategoriesWithColors, null),
    debts: safe_(getDebts, null),
    bills: safe_(getAllBills, null),
    recurringIncomes: safe_(getAllRecurringIncomes, null),
    investments: safe_(getInvestments, null),
    investmentHistory: safe_(getInvestmentHistory, null),
    assets: safe_(getAssets, null),
    budgets: safe_(() => getBudgets(m, y), null),
    calendarEvents: safe_(() => getCalendarEvents(L), null),
    accounts: safe_(getAccounts, null),
    goals: safe_(getActiveGoals, null),
    cutoff: safe_(getCutoffDate, null),
    userName: safe_(getUserName, null),
    currency: safe_(getCurrencyCode, null),
    dailyTotals: safe_(() => getDailyTransactionTotals(m, y), null),
    advancedAnalytics: safe_(() => getAdvancedAnalytics(L), null),
    liquidTypes: safe_(getLiquidInvestmentTypes, null),
    autoPayActive: safe_(isAutoPayTriggerActive, null),
    month: m, year: y, lang: L
  };
}
/* ===== Calendar.js ===== */
/**
 * Alfuluz Pro v2 -- Kalender Keuangan
 */

function getCalendarEvents(lang) {
  const isEn = lang === 'en';
  const events = [];

  try {
    getAllBills().forEach(b => {
      if (!b.dueDate) return;
      events.push({
        date: b.dueDate, title: b.name, amount: b.amount, type: 'bill',
        status: b.status === 'Paid' ? (isEn ? 'Paid' : 'Lunas') : (isEn ? 'Pending' : 'Belum Dibayar'),
        icon: '📄'
      });
    });
  } catch (e) {}

  try {
    getAllRecurringIncomes().forEach(i => {
      if (!i.nextDate) return;
      events.push({
        date: i.nextDate, title: i.name, amount: i.amount, type: 'income',
        status: i.status === 'Diterima' ? (isEn ? 'Received' : 'Diterima') : (isEn ? 'Waiting' : 'Menunggu'),
        icon: '💰'
      });
    });
  } catch (e) {}

  try {
    getActiveGoals().forEach(g => {
      if (!g.deadline) return;
      events.push({ date: g.deadline, title: g.name, amount: g.target, type: 'goal', status: g.progress + '%', icon: '🎯' });
    });
  } catch (e) {}

  try {
    getDebts().forEach(d => {
      if (!d.dueDate || d.status === 'Lunas') return;
      const typeLabel = d.type === 'Piutang' ? (isEn ? 'Receivable' : 'Piutang') : (isEn ? 'Debt' : 'Utang');
      events.push({
        date: d.dueDate, title: typeLabel + ': ' + d.name, amount: d.remaining,
        type: d.type === 'Piutang' ? 'receivable' : 'debt',
        status: d.status === 'Belum Lunas' ? (isEn ? 'Unpaid' : 'Belum Lunas') : d.status,
        icon: d.type === 'Piutang' ? '🤝' : '⚠️'
      });
    });
  } catch (e) {}

  return events;
}

/** Total pemasukan/pengeluaran AKTUAL per tanggal pada bulan kalender (Transfer dikecualikan). month: 0-11 */
function getDailyTransactionTotals(month, year) {
  const totals = {};
  try {
    const y = Number(year), m = Number(month);
    txList_().forEach(x => {
      if (isNaN(x.ts) || x.category === 'Transfer') return;
      const d = new Date(x.ts);
      if (d.getFullYear() !== y || d.getMonth() !== m) return;
      const day = d.getDate();
      if (!totals[day]) totals[day] = { income: 0, expense: 0 };
      if (x.type === 'Income') totals[day].income += x.amount; else totals[day].expense += x.amount;
    });
  } catch (e) {}
  return totals;
}

/* ===== Core.js ===== */
/**
 * Alfuluz Pro v2 -- Core
 * Lapisan data bersama untuk semua modul.
 *
 * Prinsip performa:
 *  1. Setiap sheet dibaca SATU kali per eksekusi (memo), tidak peduli berapa
 *     banyak fungsi yang memerlukannya.
 *  2. Pengaturan (Settings) disimpan di CacheService dengan write-through,
 *     jadi pembacaan pengaturan tidak menyentuh sheet sama sekali.
 *  3. Penulisan selalu batch (setValues), bukan sel demi sel.
 *  4. Operasi tulis dilindungi LockService supaya tidak saling menimpa.
 */

const APP_VERSION_ = '2.0.0';
const SETTINGS_CACHE_KEY_ = 'alf_settings_v2';
const CACHE_TTL_SEC_ = 21600; // 6 jam

// Tipe akun yang dianggap liability (utang/kewajiban).
const LIABILITY_ACCOUNT_TYPES_ = ['Credit Card', 'Hutang / Paylater'];

// Skema kanonik tiap sheet. Urutan kolom = urutan posisi yang dipakai kode.
const SCHEMA_ = {
  'Transactions':       ['ID', 'Date', 'Type', 'Amount', 'Category', 'Account', 'Notes', 'GroupId'],
  'Accounts':           ['Account Name', 'Type', 'Balance', 'Currency', 'Notes', 'Dana Darurat', 'Terhubung ke Investasi', 'Abaikan di Kekayaan', 'Logo', 'Limit Kartu', 'Tgl Jatuh Tempo'],
  'Categories':         ['Category Name', 'Type', 'Budget', 'Color'],
  'Goals':              ['Goal Name', 'Target Amount', 'Current Amount', 'Deadline', 'Foto', 'Ikon', 'Jenis', 'Sumber', 'Rekening'],
  'Bills':              ['Bill Name', 'Amount', 'Due Date', 'Status', 'Frequency', 'AutoPay', 'AutoPayAccount', 'ID'],
  'Investments':        ['Date', 'Name', 'Type', 'Platform', 'Invested Amount', 'Current Value', 'Units', 'Avg Price', 'Current Price', 'ID', 'Logo'],
  'Hutang Piutang':     ['Nama Pihak', 'Tipe', 'Jumlah Awal', 'Sisa', 'Tanggal', 'Jatuh Tempo', 'Status', 'Notes', 'ID'],
  'Pemasukan Berulang': ['Nama', 'Jumlah', 'Tanggal Berikutnya', 'Status', 'Frekuensi', 'ID'],
  'Aset':               ['Nama', 'Kategori', 'Tanggal Beli', 'Nilai Beli', 'Nilai Sekarang', 'Notes', 'ID'],
  'Watchlist Pasar':    ['Symbol', 'Label', 'Type', 'Price', 'Change %', 'Currency', 'Nama'],
  'Budgets':            ['Category', 'Budget Amount', 'Active'],
  'Settings':           ['Key', 'Value'],
  'HealthScoreHistory': ['Date', 'Score'],
  'NetWorthHistory':    ['Date', 'Net Worth', 'Investments', 'Assets', 'Debt Net']
};

// Sheet yang barisnya punya ID numerik stabil (kolom terakhir, 1-based). Dipakai klien sebagai
// penanda item, sehingga tetap benar walau baris diurutkan/dihapus manual di Spreadsheet.
const ID_COL_ = { 'Bills': 8, 'Pemasukan Berulang': 6, 'Hutang Piutang': 9, 'Investments': 10, 'Aset': 7 };

// Kolom yang BOLEH berada di posisi lain (dicari lewat nama header), supaya
// spreadsheet lama yang sudah punya kolom tsb tetap kompatibel.
const OPTIONAL_COLS_ = {
  // Goals: foto sampul (data URL), ikon, jenis (main/side), sumber dana (manual/accounts), daftar rekening (JSON)
  'Goals':        { key: 'photo',   index: 4, aliases: ['foto', 'photo', 'gambar', 'cover', 'sampul'],
                    extra: [
                      { key: 'icon',     index: 5, aliases: ['ikon', 'icon'] },
                      { key: 'kind',     index: 6, aliases: ['jenis', 'kind', 'type', 'prioritas'] },
                      { key: 'source',   index: 7, aliases: ['sumber', 'source', 'sumber dana'] },
                      { key: 'accounts', index: 8, aliases: ['rekening', 'accounts', 'akun', 'rekening terhubung'] }
                    ] },
  'Transactions': { key: 'groupId', index: 7, aliases: ['groupid', 'group id', 'group', 'split group', 'grup'] },
  'Categories':   { key: 'color',   index: 3, aliases: ['color', 'colour', 'warna'] },
  // Investments: logo/ikon (data URL gambar kecil atau 'emoji:X') setelah kolom ID
  'Investments':  { key: 'logo',    index: 10, aliases: ['logo', 'logo url', 'gambar', 'ikon', 'icon'] },
  'Accounts':     { key: 'logo',    index: 8, aliases: ['logo', 'logo url', 'gambar'],
                    // kolom opsional tambahan (kartu kredit / paylater): limit & tanggal jatuh tempo bulanan
                    extra: [
                      { key: 'limit',  index: 9,  aliases: ['limit kartu', 'limit', 'credit limit', 'plafon'] },
                      { key: 'dueDay', index: 10, aliases: ['tgl jatuh tempo', 'tanggal jatuh tempo', 'jatuh tempo', 'due day', 'due date'] }
                    ] }
};
// Jumlah kolom posisional yang header-nya dipaksa sama dengan skema.
const FIXED_COLS_ = { 'Transactions': 7, 'Categories': 3, 'Accounts': 8, 'Goals': 4, 'Investments': 10 };

const SEED_CATEGORIES_ = [
  ['Gaji', 'Income', 0],
  ['Bonus / THR', 'Income', 0],
  ['Hasil Usaha / Freelance', 'Income', 0],
  ['Makan & Minum', 'Expense', 0],
  ['Transportasi / Bensin / Ojol', 'Expense', 0],
  ['Tagihan (Listrik, Air, WiFi)', 'Expense', 0],
  ['Tagihan & Utilitas', 'Expense', 0],
  ['Belanja Bulanan (Groceries)', 'Expense', 0],
  ['Hiburan / Jajan / Nongkrong', 'Expense', 0],
  ['Kesehatan (Obat, Dokter)', 'Expense', 0],
  ['Cicilan / Hutang', 'Expense', 0],
  ['Sedekah / Zakat', 'Expense', 0],
  ['Transfer', 'Transfer', 0]
];

const CATEGORY_PALETTE_ = ['#3b82f6', '#f43f5e', '#10b981', '#f59e0b', '#6366f1', '#8b5cf6', '#ec4899', '#14b8a6', '#f97316', '#84cc16'];

// ---------------------------------------------------------------------------
// Memo per eksekusi
// ---------------------------------------------------------------------------
const MEMO_ = { ss: null, tables: {}, settings: null, lockDepth: 0, tz: null, analytics: {}, tx: null, accounts: null, cutoff: 0 };

function resetMemo_() {
  MEMO_.tables = {};
  MEMO_.analytics = {};
  MEMO_.tx = null;
  MEMO_.accounts = null;
}

function tz_() {
  if (!MEMO_.tz) MEMO_.tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  return MEMO_.tz;
}

function ss_() {
  if (MEMO_.ss) return MEMO_.ss;
  let s = null;
  try { s = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (!s) {
    // Skrip standalone / trigger tanpa konteks: pakai ID yang disimpan.
    let id = null;
    try { id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'); } catch (e) {}
    if (id) s = SpreadsheetApp.openById(id);
  }
  if (!s) throw new Error('Spreadsheet tidak ditemukan. Jalankan skrip dari dalam Google Sheets, atau isi Script Property SPREADSHEET_ID.');
  MEMO_.ss = s;
  return s;
}

function cache_() {
  try { return CacheService.getDocumentCache() || CacheService.getScriptCache(); } catch (e) { return null; }
}

// ---------------------------------------------------------------------------
// Lock (re-entrant dalam satu eksekusi)
// ---------------------------------------------------------------------------
function withLock_(fn, waitMs) {
  if (MEMO_.lockDepth > 0) return fn();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(waitMs || 20000)) {
    throw new Error('Sistem sedang sibuk memproses permintaan lain. Coba lagi sebentar.');
  }
  MEMO_.lockDepth++;
  try {
    return fn();
  } finally {
    MEMO_.lockDepth--;
    try { lock.releaseLock(); } catch (e) {}
  }
}

// ---------------------------------------------------------------------------
// Sheet & tabel
// ---------------------------------------------------------------------------
function styleHeader_(sheet) {
  try { sheet.getRange('1:1').setFontWeight('bold').setBackground('#f3f4f6'); } catch (e) {}
}

function ensureSheet_(name) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  const headers = SCHEMA_[name];
  sh = ss.insertSheet(name);
  if (headers) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeader_(sh);
  }
  if (name === 'Categories') {
    const rows = SEED_CATEGORIES_.map((r, i) => [r[0], r[1], 0, r[1] === 'Expense' ? '' : '']);
    sh.getRange(2, 1, rows.length, 4).setValues(rows);
  }
  return sh;
}

/**
 * Baca seluruh sheet SEKALI. Mengembalikan { sh, headers, rows, cols, optIdx }.
 * `rows` = data tanpa baris header; baris ke-i berada di nomor baris sheet i+2.
 */
function table_(name) {
  const cached = MEMO_.tables[name];
  if (cached) return cached;

  const sh = ensureSheet_(name);
  const schema = SCHEMA_[name] || [];
  const lastRow = Math.max(sh.getLastRow(), 1);
  const lastCol = Math.max(sh.getLastColumn(), schema.length, 1);
  const all = sh.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = all[0].map(h => String(h == null ? '' : h).trim());
  let rows = all.slice(1);

  // Perbaiki header posisional yang tidak sesuai skema (sekali saja, hanya header).
  const fixed = FIXED_COLS_[name] !== undefined ? FIXED_COLS_[name] : schema.length;
  const fixes = [];
  for (let i = 0; i < fixed; i++) {
    if (headers[i] !== schema[i]) { headers[i] = schema[i]; fixes.push(i); }
  }

  // Kolom opsional (dicari lewat alias nama header).
  let optIdx = -1;
  const extraIdx = {};
  const opt = OPTIONAL_COLS_[name];
  if (opt) {
    optIdx = headers.findIndex((h, i) => i >= fixed && opt.aliases.indexOf(h.toLowerCase()) !== -1);
    if (optIdx === -1) {
      optIdx = Math.max(opt.index, fixed);
      // pakai posisi default kalau headernya kosong; kalau terisi header lain, taruh di ujung
      if (headers[optIdx] && headers[optIdx] !== '') optIdx = headers.length;
      headers[optIdx] = schema[opt.index];
      fixes.push(optIdx);
    }
    // Kolom opsional tambahan (mis. Limit Kartu, Tgl Jatuh Tempo): posisi dicari lewat alias header.
    if (opt.extra) {
      const taken = [optIdx];
      opt.extra.forEach(function (ex) {
        let ei = headers.findIndex((h, i) => i >= fixed && taken.indexOf(i) === -1 && ex.aliases.indexOf(h.toLowerCase()) !== -1);
        if (ei === -1) {
          ei = Math.max(ex.index, fixed);
          while (taken.indexOf(ei) !== -1 || (headers[ei] && headers[ei] !== '')) ei = Math.max(ei + 1, headers.length);
          headers[ei] = schema[ex.index];
          fixes.push(ei);
        }
        taken.push(ei);
        extraIdx[ex.key] = ei;
      });
    }
  }
  if (fixes.length) {
    try {
      fixes.forEach(i => sh.getRange(1, i + 1).setValue(headers[i]));
      styleHeader_(sh);
    } catch (e) {}
  }

  const cols = Math.max(lastCol, optIdx + 1, ...Object.keys(extraIdx).map(k => extraIdx[k] + 1));
  if (cols > lastCol) rows = rows.map(r => { const c = r.slice(); while (c.length < cols) c.push(''); return c; });

  const t = { name: name, sh: sh, headers: headers, rows: rows, cols: cols, optIdx: optIdx, extraIdx: extraIdx };
  if (ID_COL_[name]) backfillIds_(t, ID_COL_[name] - 1);
  MEMO_.tables[name] = t;
  return t;
}

function newIds_(n) {
  const base = Date.now() * 1000 + Math.floor(Math.random() * 400);
  const out = [];
  for (let i = 0; i < n; i++) out.push(base + i);
  return out;
}

/** Beri ID pada baris lama yang belum punya (sekali saja, penulisan satu kolom). */
function backfillIds_(t, ci) {
  const missing = [];
  t.rows.forEach(function (r, i) {
    if (r[ci] !== '' && r[ci] !== null && r[ci] !== undefined) return;
    if (r.some(function (v, j) { return j !== ci && v !== '' && v !== null && v !== undefined; })) missing.push(i);
  });
  if (!missing.length) return;
  const apply = function (arr) { missing.forEach(function (i, k) { t.rows[i][ci] = arr[k]; }); };
  try {
    withLock_(function () {
      // baca ulang kolom ID di dalam lock supaya tidak menimpa ID yang baru dibuat eksekusi lain
      const col = t.sh.getRange(2, ci + 1, t.rows.length, 1).getValues();
      const still = missing.filter(function (i) { return col[i][0] === '' || col[i][0] === null; });
      const ids = newIds_(still.length);
      still.forEach(function (i, k) { col[i][0] = ids[k]; });
      t.sh.getRange(2, ci + 1, t.rows.length, 1).setValues(col);
      col.forEach(function (c, i) { t.rows[i][ci] = c[0]; });
    }, 8000);
  } catch (e) {
    apply(newIds_(missing.length)); // sementara (hanya di memori); akan dicoba lagi di pembacaan berikutnya
  }
}

/** Nomor baris sheet untuk sebuah ID stabil, atau -1. */
function rowForId_(name, id) {
  const t = table_(name);
  const ci = ID_COL_[name] - 1;
  const want = Number(id);
  if (!isFinite(want)) return -1;
  for (let i = 0; i < t.rows.length; i++) {
    if (Number(t.rows[i][ci]) === want && t.rows[i][0] !== '') return i + 2;
  }
  return -1;
}

function invalidate_(name) {
  delete MEMO_.tables[name];
  MEMO_.analytics = {};
  if (name === 'Transactions' || name === 'Accounts') { MEMO_.tx = null; MEMO_.accounts = null; }
  if (name === 'Investments') MEMO_.accounts = null; // saldo akun terhubung investasi mengikuti portofolio
}

function appendRows_(name, rows2d) {
  if (!rows2d || !rows2d.length) return;
  const t = table_(name);
  const width = Math.max(t.cols, ...rows2d.map(r => r.length));
  const padded = rows2d.map(r => { const c = r.slice(); while (c.length < width) c.push(''); return c; });
  if (ID_COL_[name]) {
    const ci = ID_COL_[name] - 1;
    const need = padded.filter(r => r[ci] === '' || r[ci] === null || r[ci] === undefined);
    const ids = newIds_(need.length);
    need.forEach((r, k) => { r[ci] = ids[k]; });
  }
  // Cari baris kosong pertama setelah data terakhir yang BENAR-BENAR terisi.
  const startRow = t.sh.getLastRow() + 1;
  t.sh.getRange(startRow, 1, padded.length, width).setValues(padded);
  invalidate_(name);
  return startRow;
}

function setCell_(name, rowNum, colNum, value) {
  const t = table_(name);
  t.sh.getRange(rowNum, colNum).setValue(value);
  invalidate_(name);
}

function setRowRange_(name, rowNum, startCol, values1d) {
  const t = table_(name);
  t.sh.getRange(rowNum, startCol, 1, values1d.length).setValues([values1d]);
  invalidate_(name);
}

/** Hapus banyak baris sekaligus: baris berurutan digabung jadi satu panggilan deleteRows (jauh lebih cepat). */
function deleteRowsBulk_(name, rowNums) {
  const t = table_(name);
  const last = t.sh.getLastRow();
  const rows = Object.keys(rowNums.reduce((m, r) => { m[r] = 1; return m; }, {})).map(Number)
    .filter(r => r >= 2 && r <= last).sort((a, b) => b - a);
  let i = 0, deleted = 0;
  while (i < rows.length) {
    let j = i;
    while (j + 1 < rows.length && rows[j + 1] === rows[j] - 1) j++;
    const count = j - i + 1;
    t.sh.deleteRows(rows[j], count);
    deleted += count;
    i = j + 1;
  }
  if (deleted) invalidate_(name);
  return deleted;
}

function deleteRow_(name, rowNum) {
  const t = table_(name);
  if (rowNum < 2 || rowNum > t.sh.getLastRow()) return false;
  t.sh.deleteRow(rowNum);
  invalidate_(name);
  return true;
}

// ---------------------------------------------------------------------------
// Pengaturan (Settings) -- cache + write-through
// ---------------------------------------------------------------------------
function loadSettings_() {
  if (MEMO_.settings) return MEMO_.settings;
  const c = cache_();
  if (c) {
    try {
      const raw = c.get(SETTINGS_CACHE_KEY_);
      if (raw) { MEMO_.settings = JSON.parse(raw); return MEMO_.settings; }
    } catch (e) {}
  }
  const t = table_('Settings');
  const map = {};
  t.rows.forEach(r => { if (r[0] !== '' && r[0] != null) map[String(r[0])] = r[1]; });
  MEMO_.settings = map;
  if (c) { try { c.put(SETTINGS_CACHE_KEY_, JSON.stringify(map), CACHE_TTL_SEC_); } catch (e) {} }
  return map;
}

const USER_SETTING_KEYS_ = ['APP_LANGUAGE', 'APP_THEME', 'USER_DISPLAY_NAME']; // pengaturan pribadi (per akun)
function getSetting(key) {
  if (USER_SETTING_KEYS_.indexOf(key) !== -1) return PropertiesService.getUserProperties().getProperty('S:' + key);
  const m = loadSettings_();
  return Object.prototype.hasOwnProperty.call(m, key) ? m[key] : null;
}

function updateSetting(key, value) {
  if (USER_SETTING_KEYS_.indexOf(key) !== -1) { PropertiesService.getUserProperties().setProperty('S:' + key, value); return; }
  withLock_(() => {
    const t = table_('Settings');
    let idx = -1;
    for (let i = 0; i < t.rows.length; i++) { if (t.rows[i][0] === key) { idx = i; break; } }
    if (idx >= 0) setCell_('Settings', idx + 2, 2, value);
    else appendRows_('Settings', [[key, value]]);
    const m = loadSettings_();
    m[key] = value;
    const c = cache_();
    if (c) { try { c.put(SETTINGS_CACHE_KEY_, JSON.stringify(m), CACHE_TTL_SEC_); } catch (e) {} }
  });
  return { success: true };
}

function settingBool_(key, defaultValue) {
  const v = getSetting(key);
  if (v === null || v === '' || v === undefined) return defaultValue;
  return String(v).toLowerCase() === 'true';
}

/** Bersihkan semua cache (dipakai kalau Anda mengedit sheet Settings secara manual). */
function clearCaches() {
  const c = cache_();
  if (c) { try { c.remove(SETTINGS_CACHE_KEY_); } catch (e) {} }
  MEMO_.settings = null;
  resetMemo_();
  return { success: true };
}

// ---------------------------------------------------------------------------
// Util umum
// ---------------------------------------------------------------------------
function generateId() {
  return 'TRX-' + Utilities.getUuid().substring(0, 8).toUpperCase();
}

function generateGroupId_(prefix) {
  return prefix + '-' + Utilities.getUuid().substring(0, 8).toUpperCase();
}

function num_(v) {
  const n = Number(v);
  return isFinite(n) ? n : 0;
}

/** Format angka dengan pemisah ribuan titik (deterministik, tidak bergantung locale runtime). */
function fmtNum_(n) {
  const v = Math.round(num_(n));
  const s = String(Math.abs(v)).replace(/\B(?=(\d{3})+(?!\d))/g, '.');
  return (v < 0 ? '-' : '') + s;
}

/**
 * Parse tanggal dari input. String 'YYYY-MM-DD' disimpan sebagai pukul 12:00
 * zona waktu skrip: aman dari pergeseran hari saat dikonversi ke/dari UTC
 * (toISOString) di browser, di zona waktu manapun antara UTC-11 sampai UTC+11.
 */
function parseDateInput_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? null : v;
  if (v === null || v === undefined || v === '') return null;
  const s = String(v).trim();
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m) {
    try { return Utilities.parseDate(s + ' 12:00', tz_(), 'yyyy-MM-dd HH:mm'); } catch (e) {}
    return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function toDate_(v) {
  if (v instanceof Date) return v;
  if (v === null || v === undefined || v === '') return new Date(NaN);
  return new Date(v);
}

function isoOrRaw_(v) {
  if (v instanceof Date) return isNaN(v.getTime()) ? '' : v.toISOString();
  return v === undefined || v === null ? '' : v;
}

function startOfToday_() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  return d;
}

function daysBetween_(from, to) {
  return Math.ceil((to.getTime() - from.getTime()) / 86400000);
}

/** Tambah bulan dengan "clamp" ke akhir bulan (31 Jan + 1 bln = 28/29 Feb, bukan 3 Mar). */
function addMonthsClamped_(date, months, anchorDay) {
  const day = anchorDay || date.getDate();
  const y = date.getFullYear();
  const m = date.getMonth() + months;
  const target = new Date(y, m, 1, date.getHours(), date.getMinutes(), date.getSeconds());
  const lastDay = new Date(target.getFullYear(), target.getMonth() + 1, 0).getDate();
  target.setDate(Math.min(day, lastDay));
  return target;
}

/** Hitung tanggal jatuh tempo berikutnya dari tanggal dasar sampai >= hari ini. */
function advanceDueDate_(baseDate, unit, today) {
  const anchorDay = baseDate.getDate();
  let k = 0;
  let d = new Date(baseDate.getTime());
  let guard = 0;
  while (d < today && guard++ < 2000) {
    k++;
    if (unit === 'month') d = addMonthsClamped_(baseDate, k, anchorDay);
    else if (unit === 'year') d = addMonthsClamped_(baseDate, k * 12, anchorDay);
    else if (unit === 'week') { d = new Date(baseDate.getTime()); d.setDate(d.getDate() + 7 * k); }
    else if (unit === 'day') { d = new Date(baseDate.getTime()); d.setDate(d.getDate() + k); }
    else break;
  }
  return d;
}

function cycleLabel_(cutoff, ref, monthNames, isEn) {
  return cutoff === 1
    ? monthNames[ref.getMonth()]   // tanpa akhiran tahun (mis. "Jun", bukan "Jun '26"): lebih bersih di grafik
    : `${monthNames[ref.getMonth()]} (${isEn ? 'Cycle' : 'Siklus'} ${cutoff})`;
}

function getMonthAbbr_(lang) {
  return lang === 'en'
    ? ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
    : ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Ags', 'Sep', 'Okt', 'Nov', 'Des'];
}

// ---------------------------------------------------------------------------
// Siklus billing (cut-off)
// ---------------------------------------------------------------------------
function getCutoffDate() {
  if (MEMO_.cutoff) return MEMO_.cutoff;
  let n = 1;
  try {
    const v = PropertiesService.getDocumentProperties().getProperty('FINANCEFLOW_CUTOFF_DATE');
    n = v ? parseInt(v, 10) : 1;
    if (!(n >= 1 && n <= 28)) n = 1;
  } catch (e) {
    n = 1;
  }
  MEMO_.cutoff = n;
  return n;
}

// true bila pengguna sudah pernah menyimpan Tanggal Cut-off (gajian). Nilai bawaan 1 TIDAK dihitung "sudah diatur",
// tetapi gajian yang sengaja diatur ke tanggal 1 dihitung sudah diatur.
function isCutoffSet_() {
  try {
    const v = PropertiesService.getDocumentProperties().getProperty('FINANCEFLOW_CUTOFF_DATE');
    const n = v ? parseInt(v, 10) : 0;
    return n >= 1 && n <= 28;
  } catch (e) {
    return false;
  }
}

function saveCutoffDate(day) {
  day = Number(day);
  if (!day || isNaN(day) || day < 1 || day > 28) return { success: false, error: 'Tanggal tidak valid.' };
  PropertiesService.getDocumentProperties().setProperty('FINANCEFLOW_CUTOFF_DATE', String(Math.floor(day)));
  MEMO_.cutoff = 0;
  resetMemo_();
  return { success: true, message: 'Tanggal Cut-off berhasil disimpan!' };
}

function getBillingCycle(dateStrOrObj, cutoffDay) {
  const date = new Date(dateStrOrObj);
  cutoffDay = Number(cutoffDay) || 1;

  if (cutoffDay === 1) {
    return {
      start: new Date(date.getFullYear(), date.getMonth(), 1),
      end: new Date(date.getFullYear(), date.getMonth() + 1, 1)
    };
  }

  let startMonth = date.getMonth();
  let startYear = date.getFullYear();
  if (date.getDate() < cutoffDay) {
    startMonth -= 1;
    if (startMonth < 0) { startMonth = 11; startYear--; }
  }
  const startDate = new Date(startYear, startMonth, cutoffDay);
  let endMonth = startMonth + 1;
  let endYear = startYear;
  if (endMonth > 11) { endMonth = 0; endYear++; }
  return { start: startDate, end: new Date(endYear, endMonth, cutoffDay) };
}
/* ===== Currency.js ===== */
/**
 * Alfuluz Pro -- Konverter Mata Uang. Tanpa API key, dicoba berurutan sampai ada yang menjawab:
 *   1) Frankfurter (data ECB; sekitar 30 mata uang)
 *   2) currency-api via jsDelivr (200+ mata uang, termasuk VND & RUB)
 *   3) currency-api cadangan (Cloudflare Pages)
 *   4) open.er-api.com (160+ mata uang)
 */
const CURR_LIST_ = [
  { code: 'IDR', name: 'Rupiah Indonesia' },
  { code: 'USD', name: 'Dolar Amerika Serikat' },
  { code: 'EUR', name: 'Euro' },
  { code: 'GBP', name: 'Poundsterling Inggris' },
  { code: 'MYR', name: 'Ringgit Malaysia' },
  { code: 'SGD', name: 'Dolar Singapura' },
  { code: 'BND', name: 'Dolar Brunei' },
  { code: 'THB', name: 'Baht Thailand' },
  { code: 'PHP', name: 'Peso Filipina' },
  { code: 'VND', name: 'Dong Vietnam' },
  { code: 'AUD', name: 'Dolar Australia' },
  { code: 'NZD', name: 'Dolar Selandia Baru' },
  { code: 'JPY', name: 'Yen Jepang' },
  { code: 'CNY', name: 'Yuan Tiongkok' },
  { code: 'TWD', name: 'Dolar Taiwan' },
  { code: 'KRW', name: 'Won Korea Selatan' },
  { code: 'INR', name: 'Rupee India' },
  { code: 'HKD', name: 'Dolar Hong Kong' },
  { code: 'SAR', name: 'Riyal Arab Saudi' },
  { code: 'AED', name: 'Dirham Uni Emirat Arab' },
  { code: 'TRY', name: 'Lira Turki' },
  { code: 'RUB', name: 'Rubel Rusia' },
  { code: 'CHF', name: 'Franc Swiss' },
  { code: 'CAD', name: 'Dolar Kanada' },
  { code: 'ZAR', name: 'Rand Afrika Selatan' },
  { code: 'BRL', name: 'Real Brasil' }
];

function getConverterCurrencyList() {
  return CURR_LIST_;
}

async function convertCurrency(amount, fromCode, toCode) {
  amount = Number(amount);
  if (isNaN(amount) || amount < 0) return { success: false, error: 'Nominal tidak valid.' };
  fromCode = String(fromCode || '').trim().toUpperCase();
  toCode = String(toCode || '').trim().toUpperCase();
  if (!fromCode || !toCode) return { success: false, error: 'Pilih mata uang asal dan tujuan.' };
  if (fromCode === toCode) return { success: true, result: amount, rate: 1, date: '', fromCode: fromCode, toCode: toCode };

  // Cache 1 jam per pasangan (nominal 1 -> dikalikan).
  const cacheKey = 'alf_fx_' + fromCode + '_' + toCode;
  const c = cache_();
  try {
    const hit = c && c.get(cacheKey);
    if (hit) {
      const o = JSON.parse(hit);
      return { success: true, result: o.rate * amount, rate: o.rate, date: o.date, fromCode: fromCode, toCode: toCode };
    }
  } catch (e) {}

  const f = fromCode.toLowerCase(), t = toCode.toLowerCase();
  const fromCdn = j => (j && j[f] && typeof j[f][t] === 'number') ? { rate: j[f][t], date: j.date || '' } : null;
  const sources = [
    { url: 'https://api.frankfurter.dev/v1/latest?base=' + encodeURIComponent(fromCode) + '&symbols=' + encodeURIComponent(toCode),
      parse: j => (j && j.rates && typeof j.rates[toCode] === 'number') ? { rate: j.rates[toCode], date: j.date || '' } : null },
    { url: 'https://cdn.jsdelivr.net/npm/@fawazahmed0/currency-api@latest/v1/currencies/' + encodeURIComponent(f) + '.json', parse: fromCdn },
    { url: 'https://latest.currency-api.pages.dev/v1/currencies/' + encodeURIComponent(f) + '.json', parse: fromCdn },
    { url: 'https://open.er-api.com/v6/latest/' + encodeURIComponent(fromCode),
      parse: j => (j && j.result === 'success' && j.rates && typeof j.rates[toCode] === 'number')
        ? { rate: j.rates[toCode], date: j.time_last_update_unix ? new Date(j.time_last_update_unix * 1000).toISOString().slice(0, 10) : '' } : null }
  ];

  let answered = false;
  for (let i = 0; i < sources.length; i++) {
    try {
      const res = await UrlFetchApp.fetchAsync(sources[i].url, { timeoutMs: 12000 });
      if (res.getResponseCode() !== 200) continue;
      let json; try { json = JSON.parse(res.getContentText()); } catch (pe) { continue; }
      answered = true;
      const got = sources[i].parse(json);
      if (!got || !(got.rate > 0)) continue;
      try { if (c) c.put(cacheKey, JSON.stringify({ rate: got.rate, date: got.date }), 3600); } catch (e) {}
      return { success: true, result: got.rate * amount, rate: got.rate, date: got.date, fromCode: fromCode, toCode: toCode };
    } catch (e) { /* coba sumber berikutnya */ }
  }
  if (answered) return { success: false, error: 'Pasangan mata uang ' + fromCode + ' → ' + toCode + ' tidak didukung layanan kurs.' };
  return { success: false, error: 'Gagal mengambil kurs. Periksa koneksi internet Anda, lalu coba lagi.' };
}

/* ===== Debts.js ===== */
/**
 * Alfuluz Pro v2 -- Utang & Piutang
 * Sheet 'Hutang Piutang': [Nama Pihak, Tipe('Utang'|'Piutang'), Jumlah Awal, Sisa, Tanggal, Jatuh Tempo, Status('Belum Lunas'|'Lunas'), Notes]
 */

function getDebts() {
  const t = table_('Hutang Piutang');
  const today = startOfToday_();
  const out = [];
  t.rows.forEach((row, i) => {
    if (!row[0]) return;
    let dueIso = '';
    let daysLeft = null;
    if (row[5]) {
      const due = toDate_(row[5]);
      if (!isNaN(due.getTime())) {
        due.setHours(0, 0, 0, 0);
        dueIso = due.toISOString();
        daysLeft = daysBetween_(today, due);
      }
    }
    out.push({
      id: row[8],
      name: row[0],
      type: row[1],
      initialAmount: num_(row[2]),
      remaining: num_(row[3]),
      date: isoOrRaw_(row[4]),
      dueDate: dueIso,
      daysLeft: daysLeft,
      status: row[6] || (num_(row[3]) <= 0 ? 'Lunas' : 'Belum Lunas'),
      notes: row[7] || ''
    });
  });
  return out.sort((a, b) => {
    if (a.status !== b.status) return a.status === 'Lunas' ? 1 : -1;
    return (a.daysLeft === null ? 9999 : a.daysLeft) - (b.daysLeft === null ? 9999 : b.daysLeft);
  });
}

function getDebtSummary() {
  const open = getDebts().filter(d => d.status !== 'Lunas');
  const totalUtang = open.filter(d => d.type === 'Utang').reduce((s, d) => s + d.remaining, 0);
  const totalPiutang = open.filter(d => d.type === 'Piutang').reduce((s, d) => s + d.remaining, 0);
  return { totalUtang: totalUtang, totalPiutang: totalPiutang, netPosition: totalPiutang - totalUtang };
}

function addDebt(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    const amount = Number(data.amount);
    if (!name) return { success: false, error: 'Nama pihak tidak boleh kosong.' };
    if (data.type !== 'Utang' && data.type !== 'Piutang') return { success: false, error: 'Tipe harus Utang atau Piutang.' };
    if (!isFinite(amount) || amount <= 0) return { success: false, error: 'Nominal tidak valid.' };
    const accountName = data.accountName ? String(data.accountName) : '';
    if (accountName && !accountExists_(accountName)) return { success: false, error: 'Akun "' + accountName + '" tidak ditemukan.' };
    const date = parseDateInput_(data.date) || new Date();

    // Opsional: catat arus uangnya ke akun supaya saldo & Nilai Kekayaan seimbang.
    //  Utang   -> uang MASUK ke akun (Income, kategori 'Utang')
    //  Piutang -> uang KELUAR dari akun (Expense, kategori 'Piutang')
    // Transaksi dicatat DULU; kalau gagal, catatan utang tidak dibuat.
    if (accountName) {
      addTransactionInternal_({
        type: data.type === 'Utang' ? 'Income' : 'Expense',
        amount: amount, category: data.type, account: accountName, date: date,
        notes: (data.type === 'Utang' ? 'Pinjaman dari ' : 'Meminjamkan ke ') + name
      });
    }
    appendRows_('Hutang Piutang', [[
      name, data.type, amount, amount,
      date,
      data.dueDate ? (parseDateInput_(data.dueDate) || '') : '',
      'Belum Lunas', data.notes || ''
    ]]);
    return { success: true };
  });
}

/** Catat pembayaran (cicilan / pelunasan) dan opsional buat transaksi ke akun. */
function payDebt(id, payAmount, accountName) {
  return withLock_(() => {
    const rowId = rowForId_('Hutang Piutang', id);
    if (rowId === -1) return { success: false, error: 'Data tidak ditemukan' };
    const rowData = table_('Hutang Piutang').rows[rowId - 2];

    const name = rowData[0];
    const type = rowData[1];
    const currentRemaining = num_(rowData[3]);
    const amount = Math.min(num_(payAmount), currentRemaining);
    if (amount <= 0) return { success: false, error: 'Jumlah pembayaran tidak valid' };
    const newRemaining = Math.max(0, currentRemaining - amount);

    // Transaksi dicatat DULU. Kalau gagal (exception), sisa utang tidak berubah.
    if (accountName) {
      if (type === 'Piutang') {
        addTransactionInternal_({ type: 'Income', amount: amount, category: 'Piutang', account: accountName, notes: 'Pelunasan piutang dari ' + name });
      } else {
        addTransactionInternal_({ type: 'Expense', amount: amount, category: 'Utang', account: accountName, notes: 'Pembayaran utang ke ' + name });
      }
    }

    // Sisa (kolom D) & Status (kolom G) -- dua sel terpisah, ditulis berurutan.
    setCell_('Hutang Piutang', rowId, 4, newRemaining);
    setCell_('Hutang Piutang', rowId, 7, newRemaining <= 0 ? 'Lunas' : 'Belum Lunas');
    return { success: true, remaining: newRemaining };
  });
}

function deleteDebt(id) {
  return withLock_(() => {
    const rowId = rowForId_('Hutang Piutang', id);
    if (rowId === -1) return { success: false };
    deleteRow_('Hutang Piutang', rowId);
    return { success: true };
  });
}

/* ===== Emergency.js ===== */
/**
 * Alfuluz Pro v2 -- Dana Darurat
 * Membandingkan saldo cair terhadap target N bulan pengeluaran.
 * Patokan pengeluaran: 'auto' (rata-rata 3 siklus terakhir) atau 'manual'.
 */

function getEmergencyFundTargetMonths() {
  const num = Number(getSetting('EF_TARGET_MONTHS'));
  return (num === 3 || num === 6 || num === 12) ? num : 6;
}

function saveEmergencyFundTargetMonths(months) {
  const num = Number(months);
  if (![3, 6, 12].includes(num)) return { success: false, error: 'Target hanya boleh 3, 6, atau 12 bulan.' };
  updateSetting('EF_TARGET_MONTHS', num);
  return { success: true };
}

function getEmergencyFundExpenseMode() {
  return getSetting('EF_EXPENSE_MODE') === 'manual' ? 'manual' : 'auto';
}

function saveEmergencyFundExpenseMode(mode) {
  if (mode !== 'auto' && mode !== 'manual') return { success: false, error: 'Mode tidak valid.' };
  updateSetting('EF_EXPENSE_MODE', mode);
  return { success: true };
}

function getEmergencyFundManualExpense() {
  const num = Number(getSetting('EF_MANUAL_MONTHLY_EXPENSE'));
  return isNaN(num) ? 0 : num;
}

function saveEmergencyFundManualExpense(amount) {
  const num = Number(amount);
  if (isNaN(num) || num < 0) return { success: false, error: 'Nilai pengeluaran tidak valid.' };
  updateSetting('EF_MANUAL_MONTHLY_EXPENSE', num);
  updateSetting('EF_EXPENSE_MODE', 'manual');
  return { success: true };
}

/** Rata-rata pengeluaran riil (tanpa Transfer) dari N siklus billing terakhir. */
function avgCycleExpense_(cycles) {
  const list = txList_();
  const totals = new Array(cycles).fill(0);
  const now = new Date();
  const cutoff = getCutoffDate();
  const ranges = [];
  for (let i = 0; i < cycles; i++) {
    const c = getBillingCycle(new Date(now.getFullYear(), now.getMonth() - i, 15), cutoff);
    ranges.push([c.start.getTime(), c.end.getTime()]);
  }
  list.forEach(x => {
    if (x.type !== 'Expense' || x.category === 'Transfer') return;
    for (let i = 0; i < cycles; i++) {
      if (x.ts >= ranges[i][0] && x.ts < ranges[i][1]) { totals[i] += x.amount; break; }
    }
  });
  return totals.reduce((a, b) => a + b, 0) / cycles;
}

function getEmergencyFundData() {
  try {
    return getEmergencyFundDataInternal_();
  } catch (e) {
    return {
      liquidBalance: 0, avgMonthlyExpense: 0, targetMonths: 6, targetAmount: 0,
      monthsCovered: 0, progress: 0, status: 'red', statusLabel: 'Rawan', usingFallback: true,
      earmarkedAccountNames: [], expenseMode: 'auto', manualExpenseAmount: 0,
      error: 'ERROR: ' + e.message
    };
  }
}

function getEmergencyFundDataInternal_() {
  // 1. Saldo cair: akun bertanda "Dana Darurat"; kalau belum ada, fallback ke semua akun non-hutang.
  let liquidBalance = 0, usingFallback = false, earmarkedAccountNames = [];
  try {
    const accounts = getAccounts();
    const earmarked = accounts.filter(a => a.isEmergencyFund);
    if (earmarked.length > 0) {
      liquidBalance = earmarked.reduce((s, a) => s + a.balance, 0);
      earmarkedAccountNames = earmarked.map(a => a.name);
    } else {
      usingFallback = true;
      liquidBalance = accounts.reduce((s, a) => {
        if (LIABILITY_ACCOUNT_TYPES_.includes(a.type) || a.isLinkedToInvestment) return s;
        return s + a.balance;
      }, 0);
    }
  } catch (e) {}

  // 2. Pengeluaran bulanan patokan.
  const expenseMode = getEmergencyFundExpenseMode();
  const manualExpenseAmount = getEmergencyFundManualExpense();
  let avgMonthlyExpense = 0, usingManualExpense = false;
  if (expenseMode === 'manual' && manualExpenseAmount > 0) {
    avgMonthlyExpense = manualExpenseAmount;
    usingManualExpense = true;
  } else {
    avgMonthlyExpense = avgCycleExpense_(3);
  }

  const targetMonths = getEmergencyFundTargetMonths();
  const targetAmount = avgMonthlyExpense * targetMonths;
  const monthsCovered = avgMonthlyExpense > 0 ? (liquidBalance / avgMonthlyExpense) : 0;
  const progress = targetAmount > 0 ? Math.min(100, (liquidBalance / targetAmount) * 100) : 0;

  let statusCode = 'red';
  if (progress >= 100) statusCode = 'green';
  else if (progress >= 50) statusCode = 'yellow';

  // Frontend HARUS bercabang berdasarkan `status` (netral bahasa), bukan `statusLabel`.
  const labelMap = { red: 'Rawan', yellow: 'Perlu Ditingkatkan', green: 'Aman' };

  return {
    liquidBalance: liquidBalance,
    avgMonthlyExpense: avgMonthlyExpense,
    targetMonths: targetMonths,
    targetAmount: targetAmount,
    monthsCovered: Number(monthsCovered.toFixed(1)),
    progress: Number(progress.toFixed(1)),
    status: statusCode,
    statusLabel: labelMap[statusCode],
    usingFallback: usingFallback,
    earmarkedAccountNames: earmarkedAccountNames,
    expenseMode: usingManualExpense ? 'manual' : 'auto',
    manualExpenseAmount: manualExpenseAmount
  };
}

/* ===== Investments.js ===== */
/**
 * Alfuluz Pro v2 -- Investasi
 * Sheet 'Investments': [Date, Name, Type, Platform, Invested Amount, Current Value, Units, Avg Price, Current Price, ID, Logo(opsional)]
 * `id` yang dikirim ke frontend = nomor baris sheet yang sebenarnya.
 */

const INV_TYPES_ = ['Saham', 'Reksadana', 'Crypto', 'Emas', 'Deposito', 'Lainnya'];

/** Logo/ikon investasi valid: gambar kecil (data URL) atau ikon emoji ('emoji:X'). */
function validInvLogo_(v) {
  if (typeof v !== 'string') return false;
  if (/^emoji:[^\s<>"'&\\]{1,12}$/.test(v)) return true;
  return validLogo_(v);
}
function invLogoCell_(t, r) {
  if (!t || t.optIdx < 0) return '';
  return validInvLogo_(r[t.optIdx]) ? String(r[t.optIdx]) : '';
}

function getInvestments() {
  try {
    return getInvestmentsInternal_();
  } catch (e) {
    return { investments: [], integrationEnabled: true, portfolioCagr: null, error: 'ERROR: ' + e.message };
  }
}

function getInvestmentsInternal_() {
  const t = table_('Investments');
  const integrationSetting = settingBool_('INCLUDE_INVESTMENTS', true);
  const now = new Date();
  const investments = [];

  t.rows.forEach((row, i) => {
    if (!row[1]) return;
    const invested = num_(row[4]);
    const current = num_(row[5]);
    const profit = current - invested;
    const roi = invested > 0 ? (profit / invested) * 100 : 0;

    // CAGR dihitung dari tanggal investasi ditambahkan (asumsi lump-sum).
    let cagr = null;
    try {
      const d = toDate_(row[0]);
      if (!isNaN(d.getTime()) && invested > 0 && current > 0) {
        const yearsHeld = (now - d) / (1000 * 60 * 60 * 24 * 365.25);
        if (yearsHeld >= (30 / 365.25)) {
          const c = (Math.pow(current / invested, 1 / yearsHeld) - 1) * 100;
          if (isFinite(c)) cagr = c;
        }
      }
    } catch (e) { cagr = null; }

    investments.push({
      id: row[9], name: row[1], type: row[2], platform: row[3],
      invested: invested, currentValue: current, profit: profit, roi: roi, cagr: cagr,
      units: num_(row[6]), avgPrice: num_(row[7]), currentPrice: num_(row[8]),
      logo: invLogoCell_(t, row)
    });
  });

  // CAGR portofolio: rata-rata tertimbang modal (aset tanpa CAGR tidak ikut).
  let portfolioCagr = null;
  const eligible = investments.filter(inv => inv.cagr !== null);
  const totalInvested = eligible.reduce((s, inv) => s + inv.invested, 0);
  if (totalInvested > 0) portfolioCagr = eligible.reduce((s, inv) => s + inv.cagr * inv.invested, 0) / totalInvested;

  return { investments: investments, integrationEnabled: integrationSetting, portfolioCagr: portfolioCagr };
}

/**
 * Riwayat nilai pasar portofolio untuk grafik: diambil dari snapshot harian Net Worth
 * (kolom 'Investments'), maksimal 400 titik terakhir (cukup untuk 12 bulan), ditambah nilai hari ini (live).
 */
function getInvestmentHistory() {
  try {
    const pts = [];
    table_('NetWorthHistory').rows.forEach(r => {
      const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
      if (isNaN(d.getTime()) || r[1] === '' || r[2] === '') return;
      pts.push({ t: d.getTime(), v: num_(r[2]) });
    });
    pts.sort((a, b) => a.t - b.t);
    const live = getInvestmentsInternal_().investments.reduce((sum, i) => sum + i.currentValue, 0);
    const today = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
    const last = pts[pts.length - 1];
    if (last && Utilities.formatDate(new Date(last.t), tz_(), 'yyyy-MM-dd') === today) last.v = live;
    else pts.push({ t: Date.now(), v: live });
    return { points: pts.slice(-400) };
  } catch (e) {
    return { points: [], error: 'ERROR: ' + e.message };
  }
}

function addInvestment(data) {
  return withLock_(() => {
    data = data || {};
    const name = String(data.name == null ? '' : data.name).trim();
    const invested = Number(data.investedAmount);
    if (!name) return { success: false, error: 'Nama aset tidak boleh kosong.' };
    if (!isFinite(invested) || invested < 0) return { success: false, error: 'Nominal investasi tidak valid.' };
    const row = [
      new Date(), name, INV_TYPES_.indexOf(data.type) !== -1 ? data.type : (data.type || 'Lainnya'), data.platform || '-',
      invested,
      Number(data.currentValue) || invested,
      Number(data.units) || 0,
      Number(data.avgPrice) || 0,
      Number(data.currentPrice) || Number(data.avgPrice) || 0
    ];
    if (data.logo && validInvLogo_(data.logo)) {
      const ti = table_('Investments').optIdx;
      if (ti >= 10) { while (row.length < ti) row.push(''); row[ti] = data.logo; }
    }
    appendRows_('Investments', [row]);
    return { success: true };
  });
}

function validInvRow_(id) {
  return rowForId_('Investments', id);
}

function updateInvestmentValue(id, newValue, newCurrentPrice) {
  return withLock_(() => {
    const row = validInvRow_(id);
    if (row === -1) return { success: false, error: 'Investasi tidak ditemukan' };
    if (newCurrentPrice !== undefined && newCurrentPrice !== null) {
      setRowRange_('Investments', row, 6, [Number(newValue), table_('Investments').rows[row - 2][6], table_('Investments').rows[row - 2][7], Number(newCurrentPrice)]);
    } else {
      setCell_('Investments', row, 6, Number(newValue));
    }
    return { success: true };
  });
}

function updateInvestmentFull(id, newInvested, newValue, newUnits, newAvgPrice, newCurrentPrice) {
  return withLock_(() => {
    const row = validInvRow_(id);
    if (row === -1) return { success: false, error: 'Investasi tidak ditemukan' };
    setRowRange_('Investments', row, 5, [
      Number(newInvested), Number(newValue), Number(newUnits) || 0, Number(newAvgPrice) || 0, Number(newCurrentPrice) || 0
    ]);
    return { success: true };
  });
}

/**
 * Ubah identitas investasi: nama, tipe, platform, dan logo/ikon (logo: undefined = tidak diubah, '' = hapus).
 * Nominal & harga tetap lewat updateInvestmentFull / updateInvestmentValue.
 */
function updateInvestmentDetails(id, data) {
  return withLock_(() => {
    data = data || {};
    const row = validInvRow_(id);
    if (row === -1) return { success: false, error: 'Investasi tidak ditemukan' };
    const name = String(data.name == null ? '' : data.name).trim();
    if (!name) return { success: false, error: 'Nama aset tidak boleh kosong.' };
    const type = INV_TYPES_.indexOf(data.type) !== -1 ? data.type : table_('Investments').rows[row - 2][2];
    const platform = data.platform === undefined || data.platform === null ? table_('Investments').rows[row - 2][3] : (String(data.platform).trim() || '-');
    let logo = null;
    if (data.logo !== undefined && data.logo !== null) {
      logo = String(data.logo);
      if (logo !== '' && !validInvLogo_(logo)) return { success: false, error: 'Gambar tidak valid atau terlalu besar. Gunakan PNG/JPG/WebP kecil.' };
    }
    setRowRange_('Investments', row, 2, [name, type, platform]);
    if (logo !== null) {
      const ti = table_('Investments').optIdx;
      if (ti < 0) return { success: false, error: 'Kolom Logo tidak tersedia' };
      setCell_('Investments', row, ti + 1, logo);
    }
    return { success: true };
  });
}

function deleteInvestment(id) {
  return withLock_(() => {
    const row = validInvRow_(id);
    if (row === -1) return { success: false };
    deleteRow_('Investments', row);
    return { success: true };
  });
}

function toggleInvestmentIntegration(enabled) {
  updateSetting('INCLUDE_INVESTMENTS', enabled);
  return { success: true };
}

/**
 * Jual aset. Urutan SENGAJA: hitung -> catat transaksi -> baru ubah sheet
 * Investments. Kalau pencatatan transaksi gagal, investasi tetap utuh.
 */
function sellInvestment(id, mode, unitsSold, nominalSold, destinationAccount, sourceAccount) {
  return withLock_(() => {
    const row = validInvRow_(id);
    if (row === -1) return { success: false, error: 'Sheet not found' };
    const r = table_('Investments').rows[row - 2];

    const name = r[1];
    const currentInvested = num_(r[4]);
    const currentMarketValue = num_(r[5]);
    const currentUnits = num_(r[6]);
    const currentPrice = num_(r[8]);

    let proceeds = Number(nominalSold);
    if (!isFinite(proceeds) || proceeds < 0) return { success: false, error: 'Nominal penjualan tidak valid.' };
    let shouldDelete = false;
    let nv = null;

    if (mode === 'unit') {
      const sold = Number(unitsSold);
      if (!isFinite(sold) || sold <= 0) return { success: false, error: 'Jumlah unit tidak valid.' };
      if (sold >= currentUnits) {
        shouldDelete = true;
      } else {
        const newUnits = currentUnits - sold;
        const ratio = newUnits / currentUnits;
        nv = { invested: currentInvested * ratio, marketValue: newUnits * currentPrice, units: newUnits };
      }
    } else {
      shouldDelete = proceeds >= currentMarketValue;
      if (!shouldDelete) {
        const ratio = (currentMarketValue - proceeds) / currentMarketValue;
        nv = { invested: currentInvested * ratio, marketValue: currentMarketValue - proceeds };
      }
    }

    if (destinationAccount && proceeds > 0) {
      if (sourceAccount && sourceAccount !== destinationAccount) {
        // Transfer (bukan Income): saldo akun sumber berkurang & tidak menggelembungkan pemasukan.
        addTransactionInternal_({
          type: 'Transfer', amount: proceeds,
          fromAccount: sourceAccount, toAccount: destinationAccount,
          notes: 'Penjualan Aset: ' + name,
          skipInvestmentSync: true // investasi dikurangi manual di bawah; jangan dobel
        });
      } else {
        addTransactionInternal_({
          date: new Date(), type: 'Income', amount: proceeds, category: 'Investasi',
          account: destinationAccount, notes: 'Penjualan Aset: ' + name,
          skipInvestmentSync: true // hasil jual bukan setoran baru ke investasi
        });
      }
    }

    if (shouldDelete) {
      deleteRow_('Investments', row);
    } else if (nv) {
      if (mode === 'unit') setRowRange_('Investments', row, 5, [nv.invested, nv.marketValue, nv.units]);
      else setRowRange_('Investments', row, 5, [nv.invested, nv.marketValue]);
    }
    return { success: true };
  });
}

/** Kurangi nilai satu baris investasi sebesar nominal; true bila baris habis & dihapus. */
function reduceInvestmentByNominal_(rowNum, nominalReduced) {
  const r = table_('Investments').rows[rowNum - 2];
  const invested = num_(r[4]);
  const market = num_(r[5]);
  const units = num_(r[6]);
  if (nominalReduced >= market) { deleteRow_('Investments', rowNum); return true; }
  const ratio = (market - nominalReduced) / market;
  if (units > 0) setRowRange_('Investments', rowNum, 5, [invested * ratio, market - nominalReduced, units * ratio]);
  else setRowRange_('Investments', rowNum, 5, [invested * ratio, market - nominalReduced]);
  return false;
}

/** Tambah nilai satu baris investasi (setoran): modal & nilai naik sebesar nominal; unit ikut naik bila aset berunit. */
function addToInvestmentRow_(rowNum, amount) {
  const r = table_('Investments').rows[rowNum - 2];
  const invested = num_(r[4]), market = num_(r[5]), units = num_(r[6]), price = num_(r[8]);
  if (units > 0 && price > 0) {
    const newUnits = units + amount / price;
    const newInvested = invested + amount;
    setRowRange_('Investments', rowNum, 5, [newInvested, newUnits * price, newUnits, newInvested / newUnits]);
  } else {
    setRowRange_('Investments', rowNum, 5, [invested + amount, market + amount]);
  }
}

/**
 * Investasi yang "dimiliki" sebuah akun terhubung: namanya ATAU platformnya sama dengan nama akun
 * (tanpa membedakan huruf besar/kecil). Mengembalikan [{ row, value }] urut baris di sheet.
 */
function linkedInvestmentRows_(accountName) {
  const key = String(accountName == null ? '' : accountName).trim().toLowerCase();
  if (!key) return [];
  const out = [];
  table_('Investments').rows.forEach((r, i) => {
    if (!r[1]) return;
    const nm = String(r[1]).trim().toLowerCase(), pf = String(r[3] == null ? '' : r[3]).trim().toLowerCase();
    if (nm === key || (pf !== '' && pf !== '-' && pf === key)) out.push({ row: i + 2, value: num_(r[5]), exact: nm === key });
  });
  return out;
}

/** Akun terhubung investasi + ada investasi yang cocok -> total Nilai Sekarang-nya; selain itu null. */
function linkedPortfolioValue_(accountName) {
  const m = linkedInvestmentRows_(accountName);
  return m.length ? { count: m.length, value: m.reduce((s, x) => s + x.value, 0) } : null;
}

/**
 * Sinkronisasi Akun <-> Portofolio. Akun bertanda "Terhubung Investasi" saldonya = jumlah Nilai Sekarang
 * investasi terkait, jadi setiap transaksi di akun itu langsung mengubah investasinya:
 *   delta > 0 (uang masuk)  -> setoran ke investasi bernama sama (atau yang terbesar) (modal & nilai naik)
 *   delta < 0 (uang keluar) -> nilai dikurangi (waterfall dari baris terbawah; baris yang habis dihapus)
 * Kegagalan di sini tidak boleh menggagalkan transaksi utamanya.
 */
function applyLinkedInvestmentDelta_(accountName, delta) {
  try {
    if (!accountName || !isFinite(delta) || delta === 0) return;
    const acc = table_('Accounts').rows.find(r => r[0] === accountName);
    if (!acc || !isTrue_(acc[6])) return;
    const matches = linkedInvestmentRows_(accountName);
    if (!matches.length) return;
    if (delta > 0) { // setoran: ke investasi bernama sama dengan akun; kalau tidak ada, ke yang nilainya terbesar
      const best = matches.slice().sort((a, b) => (b.exact - a.exact) || (b.value - a.value))[0];
      addToInvestmentRow_(best.row, delta); return;
    }
    matches.sort((a, b) => b.row - a.row); // terbawah dulu supaya nomor baris tak bergeser
    let remaining = -delta;
    for (let i = 0; i < matches.length && remaining > 0; i++) {
      const reduceBy = Math.min(remaining, matches[i].value);
      if (reduceBy <= 0) continue;
      reduceInvestmentByNominal_(matches[i].row, reduceBy);
      remaining -= reduceBy;
    }
  } catch (e) { /* pelengkap, abaikan */ }
}

/** Dampak transaksi ke akun: Income +, Expense -. */
function txDelta_(type, amount) { return type === 'Income' ? amount : -amount; }

/** Batalkan dampak sekumpulan transaksi (hapus) ke investasi terhubung; dikelompokkan per akun. */
function reverseLinkedForTxs_(txs) {
  try {
    const per = {};
    (txs || []).forEach(x => { if (x && x.account) per[x.account] = (per[x.account] || 0) - txDelta_(x.type, x.amount); });
    Object.keys(per).forEach(k => applyLinkedInvestmentDelta_(k, per[k]));
  } catch (e) {}
}
/* ===== Language.js ===== */
/**
 * Alfuluz Pro v2 -- Bahasa & Tema.
 * Hanya TEKS TAMPILAN yang diterjemahkan (di frontend); jangan pernah menerjemahkan
 * nilai yang dibandingkan di logika atau yang tersimpan di spreadsheet.
 */
function getAppLanguage() {
  return getSetting('APP_LANGUAGE') === 'en' ? 'en' : 'id';
}

function saveAppLanguage(lang) {
  if (lang !== 'id' && lang !== 'en') return { success: false, error: 'Bahasa tidak didukung.' };
  updateSetting('APP_LANGUAGE', lang);
  return { success: true };
}

const APP_THEMES_ = ['emerald', 'gold', 'blue', 'rose', 'violet', 'slate'];

function getAppTheme() {
  const val = getSetting('APP_THEME');
  return APP_THEMES_.indexOf(val) !== -1 ? val : 'emerald';
}

function saveAppTheme(theme) {
  if (APP_THEMES_.indexOf(theme) === -1) return { success: false, error: 'Tema tidak didukung.' };
  updateSetting('APP_THEME', theme);
  return { success: true };
}

/* ===== Level.js ===== */
/**
 * Alfuluz Pro v2 -- Level Financial Freedom (5 level) & Target Financial Freedom
 *
 * Level 5 (Financial Purpose) adalah PILIHAN NILAI HIDUP -> user menyatakan
 * sendiri (self-declare), tidak dideteksi otomatis dari angka.
 */

const FI_LEVEL3_NET_WORTH_ = 15000000000;      // Rp 15 Miliar
const FI_LEVEL4_LIQUID_ASSETS_ = 150000000000; // Rp 150 Miliar
const FI_LEVEL1_EMERGENCY_BASE_ = 10000000;    // Rp 10 juta

function getFiLevelInfo_(lang) {
  const isEn = lang === 'en';
  return {
    1: { name: 'Survival', subtitle: isEn ? 'Barely Getting By' : 'Bertahan Hidup' },
    2: { name: 'Financial Stability', subtitle: isEn ? 'Financial Stability' : 'Stabilitas Keuangan' },
    3: { name: 'Financial Independence', subtitle: isEn ? 'Financial Independence' : 'Kemerdekaan Finansial' },
    4: { name: 'Financial Freedom', subtitle: isEn ? 'True Financial Freedom' : 'Kebebasan Finansial Sejati' },
    5: { name: 'Financial Purpose', subtitle: isEn ? 'Financial Purpose' : 'Tujuan Finansial' }
  };
}

function formatIDRPlain_(num) {
  return 'Rp ' + fmtNum_(num);
}

// --- Target Financial Freedom ---
function getFinancialFreedomTarget() {
  const val = getSetting('FI_TARGET_AMOUNT');
  return val ? Number(val) : 0;
}

function saveFinancialFreedomTarget(amount) {
  const num = Number(amount);
  if (isNaN(num) || num < 0) return { success: false, error: 'Jumlah target tidak valid.' };
  updateSetting('FI_TARGET_AMOUNT', num);
  return { success: true };
}

function getFinancialFreedomData(lang) {
  const isEn = lang === 'en';
  const data = getAnalyticsData(lang);
  const target = getFinancialFreedomTarget();
  const netWorth = data.netWorth;
  const progress = target > 0 ? Math.min(100, (netWorth / target) * 100) : 0;

  let label = isEn ? 'Not Set' : 'Belum Diatur';
  if (target > 0) {
    if (progress >= 100) label = isEn ? 'Financial Freedom Achieved!' : 'Financial Freedom Tercapai!';
    else if (progress >= 75) label = isEn ? 'Almost There' : 'Hampir Sampai';
    else if (progress >= 40) label = isEn ? 'Growing Steadily' : 'Sedang Bertumbuh';
    else label = isEn ? 'Just Getting Started' : 'Baru Memulai';
  }
  return {
    target: target,
    netWorth: netWorth,
    progress: Number(progress.toFixed(1)),
    remaining: Math.max(0, target - netWorth),
    achieved: target > 0 && netWorth >= target,
    label: label
  };
}

function getFinancialFreedomLevelData(lang) {
  try {
    return getFinancialFreedomLevelDataInternal_(lang);
  } catch (e) {
    const info = getFiLevelInfo_(lang);
    return {
      level: 1, levelName: info[1].name, levelSubtitle: info[1].subtitle,
      netWorth: 0, liquidAssets: 0, checklist: [], nextLevelTarget: 2, nextLevelName: info[2].name,
      progressToNext: 0, level3Threshold: FI_LEVEL3_NET_WORTH_, level4Threshold: FI_LEVEL4_LIQUID_ASSETS_,
      purposeDeclared: false, purposeText: '', avgSavingRate: 0,
      error: 'ERROR: ' + e.message
    };
  }
}

function getFinancialFreedomLevelDataInternal_(lang) {
  const isEn = lang === 'en';
  const INFO = getFiLevelInfo_(lang);
  const analytics = getAnalyticsData(lang);
  const netWorth = analytics.netWorth || 0;
  // Aset likuid = kekayaan bersih - aset fisik (rumah/kendaraan/dll).
  const liquidAssets = netWorth - (analytics.totalAssets || 0);

  const rIncome = (analytics.trend && analytics.trend.income) ? analytics.trend.income.slice(-3) : [];
  const rExpense = (analytics.trend && analytics.trend.expense) ? analytics.trend.expense.slice(-3) : [];
  const avgIncome = rIncome.length ? rIncome.reduce((a, b) => a + b, 0) / rIncome.length : 0;
  const avgExpense = rExpense.length ? rExpense.reduce((a, b) => a + b, 0) / rExpense.length : 0;
  const avgSavingRate = avgIncome > 0 ? ((avgIncome - avgExpense) / avgIncome) * 100 : 0;

  let debtSummary = { totalUtang: 0 };
  try { debtSummary = getDebtSummary(); } catch (e) {}
  let efData = { liquidBalance: 0, monthsCovered: 0 };
  try { efData = getEmergencyFundData(); } catch (e) {}

  let hasBudget = false;
  try { const n = new Date(); hasBudget = getBudgets(n.getMonth(), n.getFullYear()).some(b => b.budget > 0); } catch (e) {}

  let hasInvestments = false, portfolioCagr = null;
  try {
    const inv = getInvestments();
    hasInvestments = !!(inv.investments && inv.investments.length > 0);
    portfolioCagr = inv.portfolioCagr;
  } catch (e) {}

  // Syarat Level 1 -> 2
  const c1_budget = hasBudget;
  const c1_debtFree = debtSummary.totalUtang <= 0;
  const c1_emergencyBase = efData.liquidBalance >= FI_LEVEL1_EMERGENCY_BASE_;
  const level1ExitMet = c1_budget && c1_debtFree && c1_emergencyBase;

  // Indikator kesiapan Level 2 -> 3 (rekomendasi, bukan gerbang keras)
  const c2_efMonths = efData.monthsCovered >= 6;
  const c2_investorMindset = hasInvestments;
  const c2_savingRate = avgSavingRate >= 50;
  const c2_cagr = portfolioCagr !== null && portfolioCagr >= 15;

  const purposeDeclared = String(getSetting('FI_LEVEL5_PURPOSE_DECLARED')).toLowerCase() === 'true';
  const purposeText = getSetting('FI_LEVEL5_PURPOSE_TEXT') || '';

  let level = 1;
  if (level1ExitMet) level = 2;
  if (netWorth >= FI_LEVEL3_NET_WORTH_) level = 3;
  if (liquidAssets >= FI_LEVEL4_LIQUID_ASSETS_) level = 4;
  if (level === 4 && purposeDeclared) level = 5;

  let checklist = [];
  let nextLevelTarget = null;
  let progressToNext = 0;

  if (level === 1) {
    checklist = [
      { label: isEn ? 'Create a spending budget' : 'Membuat anggaran (budget) pengeluaran', done: c1_budget, detail: c1_budget ? (isEn ? 'You already have budget categories set.' : 'Sudah ada kategori budget yang diatur.') : (isEn ? 'No budget category has an amount set yet. Set it in the Budgeting menu.' : 'Belum ada kategori budget yang diisi nominalnya. Atur di menu Budgeting.') },
      { label: isEn ? 'Pay off all debts' : 'Melunasi semua utang', done: c1_debtFree, detail: c1_debtFree ? (isEn ? 'Debt-free. Great job!' : 'Bebas dari utang. Mantap!') : (isEn ? `You still have ${formatIDRPlain_(debtSummary.totalUtang)} in debt. Start paying off the smallest amount first (snowball method) to build momentum.` : `Masih ada sisa utang ${formatIDRPlain_(debtSummary.totalUtang)}. Mulai lunasi dari nominal terkecil dulu (metode snowball) supaya terbentuk momentum.`) },
      { label: isEn ? 'Basic emergency fund of Rp 10 million' : 'Dana darurat dasar Rp 10 juta', done: c1_emergencyBase, detail: `${formatIDRPlain_(efData.liquidBalance)} / ${formatIDRPlain_(FI_LEVEL1_EMERGENCY_BASE_)}` }
    ];
    nextLevelTarget = 2;
    progressToNext = Math.round(([c1_budget, c1_debtFree, c1_emergencyBase].filter(Boolean).length / 3) * 100);
  } else if (level === 2) {
    checklist = [
      { label: isEn ? 'Emergency fund covering 6-12 months of expenses' : 'Dana darurat 6-12 bulan pengeluaran', done: c2_efMonths, detail: isEn ? `${efData.monthsCovered} months covered (target 6-12 months).` : `${efData.monthsCovered} bulan tercukupi (target 6-12 bulan).` },
      { label: isEn ? 'Start investing (compounder mindset)' : 'Mulai berinvestasi (mindset compounder)', done: c2_investorMindset, detail: c2_investorMindset ? (isEn ? 'You already have investments recorded in the app.' : 'Sudah punya investasi tercatat di aplikasi.') : (isEn ? 'No investments recorded yet. Try starting with a small amount in the Investments module.' : 'Belum ada investasi tercatat. Coba mulai dari nominal kecil di modul Investasi.') },
      { label: isEn ? 'Savings rate of 50-80% of income' : 'Rasio tabungan 50-80% dari pendapatan', done: c2_savingRate, detail: isEn ? `Average of the last 3 months: ${avgSavingRate.toFixed(0)}% (target 50-80%).` : `Rata-rata 3 bulan terakhir: ${avgSavingRate.toFixed(0)}% (target 50-80%).` },
      { label: isEn ? 'Investment CAGR above 15%/year' : 'CAGR investasi di atas 15%/tahun', done: c2_cagr, detail: portfolioCagr !== null ? (isEn ? `Current portfolio CAGR: ${portfolioCagr.toFixed(1)}%.` : `CAGR portofolio saat ini: ${portfolioCagr.toFixed(1)}%.`) : (isEn ? 'No investment history long enough (min. ~1 month) to calculate CAGR yet.' : 'Belum ada histori investasi yang cukup panjang (min. ~1 bulan) untuk menghitung CAGR.') }
    ];
    nextLevelTarget = 3;
    progressToNext = Math.min(100, Math.round((netWorth / FI_LEVEL3_NET_WORTH_) * 100));
  } else if (level === 3) {
    nextLevelTarget = 4;
    progressToNext = Math.min(100, Math.round((liquidAssets / FI_LEVEL4_LIQUID_ASSETS_) * 100));
  } else if (level === 4) {
    nextLevelTarget = 5;
    progressToNext = purposeDeclared ? 100 : 0;
  }

  return {
    level: level,
    levelName: INFO[level].name,
    levelSubtitle: INFO[level].subtitle,
    netWorth: netWorth,
    liquidAssets: liquidAssets,
    checklist: checklist,
    nextLevelTarget: nextLevelTarget,
    nextLevelName: nextLevelTarget ? INFO[nextLevelTarget].name : null,
    progressToNext: progressToNext,
    level3Threshold: FI_LEVEL3_NET_WORTH_,
    level4Threshold: FI_LEVEL4_LIQUID_ASSETS_,
    purposeDeclared: purposeDeclared,
    purposeText: purposeText,
    avgSavingRate: Number(avgSavingRate.toFixed(1))
  };
}

function saveFinancialFreedomPurpose(declared, text) {
  updateSetting('FI_LEVEL5_PURPOSE_DECLARED', declared ? 'true' : 'false');
  updateSetting('FI_LEVEL5_PURPOSE_TEXT', String(text || '').trim());
  return { success: true };
}

/* ===== Market.js ===== */
/**
 * Alfuluz Pro -- Harga Pasar (versi web, tanpa Google Sheets).
 *   Kripto & Emas : CoinGecko (langsung dari browser, tanpa API key). Emas = harga emas dunia (spot) per gram dalam Rupiah.
 *   Saham & Index : Yahoo Finance. Yahoo memblokir akses langsung dari browser, jadi lewat perantara (proxy):
 *                   (1) proxy milik Anda di config.js -> marketProxy (disarankan, lihat PANDUAN_HARGA_SAHAM.md)
 *                   (2) proxy publik allorigins.win sebagai cadangan.
 * Daftar pantau (simbol/label/tipe) disimpan di database; harga terakhir disimpan di perangkat ini saja (localStorage).
 * Data tertunda dan tanpa jaminan -- jangan dipakai sebagai dasar keputusan trading real-time.
 */
const GF_COLS_ = { SYMBOL: 1, LABEL: 2, TYPE: 3, PRICE: 4, CHANGE_PCT: 5, CURRENCY: 6, NAME: 7 };
const GF_HEADERS_ = SCHEMA_['Watchlist Pasar'];
const MKT_STORE_KEY_ = 'alf_mkt_prices_v1';
const MKT_FRESH_MS_ = 60 * 1000;
const MKT_MIN_GAP_MS_ = 15 * 1000;
const MKT_TYPES_ = ['Saham', 'Index', 'Kripto', 'Emas', 'Lainnya'];
const OZ_GRAM_ = 31.1034768;
let MKT_MEM_ = null, MKT_LAST_REFRESH_ = 0, MKT_BUSY_ = null;

const CG_IDS_ = {
  BTC: 'bitcoin', ETH: 'ethereum', USDT: 'tether', USDC: 'usd-coin', BNB: 'binancecoin', SOL: 'solana', XRP: 'ripple',
  ADA: 'cardano', DOGE: 'dogecoin', TRX: 'tron', TON: 'the-open-network', DOT: 'polkadot', LTC: 'litecoin',
  AVAX: 'avalanche-2', LINK: 'chainlink', SHIB: 'shiba-inu', XLM: 'stellar', PEPE: 'pepe', MATIC: 'matic-network',
  POL: 'polygon-ecosystem-token', BCH: 'bitcoin-cash', ATOM: 'cosmos', NEAR: 'near', UNI: 'uniswap', ETC: 'ethereum-classic'
};
const YF_INDEX_MAP_ = {
  'INDEXSP:.INX': '^GSPC', 'INDEXDJX:.DJI': '^DJI', 'INDEXNASDAQ:.IXIC': '^IXIC', 'INDEXRUSSELL:RUT': '^RUT',
  'INDEXHANGSENG:HSI': '^HSI', 'INDEXNIKKEI:NI225': '^N225', 'INDEXFTSE:UKX': '^FTSE', 'INDEXDB:DAX': '^GDAXI'
};

function mktCfg_() { try { return window.ALF_CONFIG || {}; } catch (e) { return {}; } }
function mktLoad_() {
  if (MKT_MEM_) return MKT_MEM_;
  try { MKT_MEM_ = JSON.parse(localStorage.getItem(MKT_STORE_KEY_) || '{}') || {}; } catch (e) { MKT_MEM_ = {}; }
  return MKT_MEM_;
}
function mktSave_() { try { localStorage.setItem(MKT_STORE_KEY_, JSON.stringify(MKT_MEM_ || {})); } catch (e) {} }

/** Simbol gaya Google Finance lama (IDX:BBCA, INDEXSP:.INX, NASDAQ:AAPL) diterjemahkan ke simbol Yahoo. */
function mktYahooSymbol_(sym) {
  const s = String(sym || '').trim().toUpperCase();
  if (s.indexOf(':') === -1) return s;
  if (YF_INDEX_MAP_[s]) return YF_INDEX_MAP_[s];
  const parts = s.split(':'), ex = parts[0], tk = parts.slice(1).join(':');
  if (ex === 'IDX') return tk === 'COMPOSITE' ? '^JKSE' : tk + '.JK';
  return tk;
}

/** Tentukan sumber data & kunci cache untuk satu baris watchlist. */
function mktNormalize_(symbol, type) {
  const up = String(symbol || '').trim().toUpperCase();
  const ty = String(type || '');
  if (ty === 'Emas' || up === 'XAU' || up === 'EMAS' || up === 'GOLD') return { kind: 'gold', key: 'pax-gold', cacheKey: 'g:xau' };
  if (ty === 'Kripto' || ty === 'Crypto') {
    const id = CG_IDS_[up] || String(symbol || '').trim().toLowerCase().replace(/[^a-z0-9-]/g, '');
    return { kind: 'crypto', key: id, cacheKey: 'c:' + id };
  }
  const y = mktYahooSymbol_(symbol);
  return { kind: 'yahoo', key: y, cacheKey: 'y:' + y };
}

/** Versi Google Sheets memasang rumus GOOGLEFINANCE di kolom harga. Di versi web harga
 *  diambil lewat internet (marketProxy), jadi tidak ada rumus yang perlu dipasang. */
function setGfFormulasForRow_(ws, row, symbol) { /* sengaja kosong */ }

function ensureMarketWatchlistSheet_() {
  const ss = ss_();
  return ss.getSheetByName('Watchlist Pasar') || ss.insertSheet('Watchlist Pasar');
}

function mktRows_() {
  const sheet = ensureMarketWatchlistSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, 3).getValues().filter(r => r[0])
    .map(r => ({ symbol: String(r[0]), label: String(r[1] || r[0]), type: String(r[2] || 'Lainnya') }));
}

/** Isi contoh watchlist sekali saja, hanya oleh Pengelola (Pemantau tidak boleh menulis). */
function mktSeedIfNeeded_() {
  try {
    if (!(window.AlfStore && window.AlfStore.canWrite)) return;
    const dp = PropertiesService.getDocumentProperties();
    const sheet = ensureMarketWatchlistSheet_();
    if (!dp.getProperty('ALF_GF_SEEDED') && sheet.getLastRow() <= 1) {
      [['^JKSE', 'IHSG', 'Index'], ['^GSPC', 'S&P 500', 'Index'], ['BBCA.JK', 'Bank BCA', 'Saham'], ['AAPL', 'Apple Inc.', 'Saham']]
        .forEach((d, i) => sheet.getRange(i + 2, 1, 1, 3).setValues([d]));
      dp.setProperty('ALF_GF_SEEDED', '1');
    }
    if (!dp.getProperty('ALF_MKT_SEEDED_V2')) {
      const have = mktRows_().map(r => r.symbol.toUpperCase());
      [['BTC', 'Bitcoin', 'Kripto'], ['XAU', 'Emas (per gram)', 'Emas']].forEach(d => {
        if (have.indexOf(d[0]) === -1) sheet.getRange(sheet.getLastRow() + 1, 1, 1, 3).setValues([d]);
      });
      dp.setProperty('ALF_MKT_SEEDED_V2', '1');
    }
  } catch (e) { /* tidak fatal */ }
}

function getMarketWatchlist() {
  try {
    mktSeedIfNeeded_();
    const store = mktLoad_(), now = Date.now();
    return mktRows_().map(it => {
      const c = store[mktNormalize_(it.symbol, it.type).cacheKey];
      const out = { symbol: it.symbol, label: it.label, type: it.type, price: null, changePct: null, currency: '', name: '', status: 'pending', error: '', stale: true };
      if (c && c.status === 'ok') {
        out.price = c.price; out.changePct = typeof c.changePct === 'number' ? c.changePct : null;
        out.currency = c.currency || ''; out.name = c.name || ''; out.status = 'ok'; out.stale = (now - c.ts) > MKT_FRESH_MS_;
      } else if (c && c.status === 'invalid') {
        out.status = 'invalid'; out.error = c.error || 'Harga tidak tersedia.'; out.stale = (now - c.ts) > 5 * 60 * 1000;
      }
      return out;
    });
  } catch (e) { return []; }
}

async function mktFetchCoinGecko_(ids) {
  let url = 'https://api.coingecko.com/api/v3/simple/price?ids=' + encodeURIComponent(ids.join(',')) + '&vs_currencies=idr&include_24hr_change=true';
  const key = mktCfg_().coingeckoKey;
  if (key) url += '&x_cg_demo_api_key=' + encodeURIComponent(key);
  const res = await UrlFetchApp.fetchAsync(url, { timeoutMs: 15000 });
  const code = res.getResponseCode();
  if (code === 429) throw new Error('CoinGecko sedang membatasi permintaan. Tunggu sekitar 1 menit lalu coba lagi.');
  if (code !== 200) throw new Error('CoinGecko tidak dapat dijangkau (HTTP ' + code + ').');
  return JSON.parse(res.getContentText());
}

async function mktFetchYahoo_(sym) {
  const cfg = mktCfg_();
  const target = 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(sym) + '?interval=1d&range=1d';
  const tries = [];
  if (cfg.marketProxy) tries.push(String(cfg.marketProxy) + encodeURIComponent(target));
  tries.push('https://api.allorigins.win/raw?url=' + encodeURIComponent(target));
  let lastErr = '';
  for (let i = 0; i < tries.length; i++) {
    try {
      const res = await UrlFetchApp.fetchAsync(tries[i], { timeoutMs: 15000 });
      const code = res.getResponseCode();
      let j = null; try { j = JSON.parse(res.getContentText()); } catch (pe) {}
      const r = j && j.chart && j.chart.result && j.chart.result[0];
      if (!r) {
        const d = j && j.chart && j.chart.error && j.chart.error.description;
        if (d) return { notFound: true, error: 'Simbol "' + sym + '" tidak ditemukan di Yahoo Finance. Periksa penulisannya (contoh saham IDX: BBCA.JK).' };
        lastErr = 'HTTP ' + code; continue;
      }
      const m = r.meta || {};
      const price = Number(m.regularMarketPrice);
      if (!isFinite(price)) { lastErr = 'harga kosong'; continue; }
      const prev = Number(m.previousClose != null ? m.previousClose : m.chartPreviousClose);
      return { price: price, changePct: (isFinite(prev) && prev > 0) ? (price - prev) / prev * 100 : null, currency: m.currency || '', name: m.shortName || m.longName || '' };
    } catch (e) { lastErr = (e && e.message) || String(e); }
  }
  return { error: 'Tidak dapat mengambil harga saham/index saat ini (' + lastErr + '). Layanan perantara mungkin sedang sibuk. Coba lagi nanti, atau pasang proxy sendiri (lihat PANDUAN_HARGA_SAHAM.md).' };
}

async function mktRefreshAll_(items) {
  const store = mktLoad_(), now = Date.now();
  const cryptoIds = [], yahoo = []; let needGold = false;
  items.forEach(it => {
    const n = mktNormalize_(it.symbol, it.type);
    if (n.kind === 'crypto') { if (n.key && cryptoIds.indexOf(n.key) === -1) cryptoIds.push(n.key); }
    else if (n.kind === 'gold') needGold = true;
    else if (yahoo.indexOf(n.key) === -1) yahoo.push(n.key);
  });
  const mark = (cacheKey, val) => { store[cacheKey] = Object.assign({ ts: now }, val); };

  // Kripto + emas: satu permintaan CoinGecko
  const ids = cryptoIds.slice(); if (needGold) ids.push('pax-gold');
  if (ids.length) {
    let cg = null, cgErr = '';
    try { cg = await mktFetchCoinGecko_(ids); } catch (e) { cgErr = (e && e.message) || String(e); }
    cryptoIds.forEach(id => {
      const d = cg && cg[id];
      if (d && typeof d.idr === 'number') mark('c:' + id, { status: 'ok', price: d.idr, changePct: typeof d.idr_24h_change === 'number' ? d.idr_24h_change : null, currency: 'IDR', name: id });
      else if (cg) mark('c:' + id, { status: 'invalid', error: 'ID koin "' + id + '" tidak ditemukan di CoinGecko. Gunakan kode umum (BTC, ETH, SOL) atau ID CoinGecko (mis. bitcoin).' });
      else if (!(store['c:' + id] && store['c:' + id].status === 'ok')) mark('c:' + id, { status: 'invalid', error: cgErr });
    });
    if (needGold) {
      const d = cg && cg['pax-gold'];
      if (d && typeof d.idr === 'number') mark('g:xau', { status: 'ok', price: d.idr / OZ_GRAM_, changePct: typeof d.idr_24h_change === 'number' ? d.idr_24h_change : null, currency: 'IDR/gram', name: 'Emas dunia (spot)' });
      else if (!(store['g:xau'] && store['g:xau'].status === 'ok')) mark('g:xau', { status: 'invalid', error: cgErr || 'Harga emas tidak tersedia.' });
    }
  }
  // Saham & index: satu per satu (menjaga batas layanan perantara)
  for (let i = 0; i < yahoo.length; i++) {
    const r = await mktFetchYahoo_(yahoo[i]);
    if (r.price != null) mark('y:' + yahoo[i], { status: 'ok', price: r.price, changePct: r.changePct, currency: r.currency, name: r.name });
    else if (r.notFound || !(store['y:' + yahoo[i]] && store['y:' + yahoo[i]].status === 'ok')) mark('y:' + yahoo[i], { status: 'invalid', error: r.error });
  }
  mktSave_();
}

async function refreshMarketPrices() {
  // Klik berulang tidak menembak layanan lagi (melindungi batas CoinGecko/proxy).
  if (MKT_BUSY_) { try { await MKT_BUSY_; } catch (e) {} return getMarketWatchlist(); }
  if (Date.now() - MKT_LAST_REFRESH_ < MKT_MIN_GAP_MS_) return getMarketWatchlist();
  MKT_LAST_REFRESH_ = Date.now();
  MKT_BUSY_ = mktRefreshAll_(mktRows_());
  try { await MKT_BUSY_; } catch (e) { /* hasil lama tetap ditampilkan */ } finally { MKT_BUSY_ = null; }
  return getMarketWatchlist();
}

function diagnoseMarket() { return { success: true, message: 'Harga pasar memakai CoinGecko (kripto, emas) dan Yahoo Finance via proxy (saham, index).' }; }

async function addMarketWatch(symbol, label, type) {
  symbol = String(symbol || '').trim();
  if (!symbol) return { success: false, error: 'Simbol tidak boleh kosong.' };
  if (MKT_TYPES_.indexOf(type) === -1) type = 'Lainnya';
  const added = withLock_(() => {
    const sheet = ensureMarketWatchlistSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const existing = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(r => String(r[0]).toUpperCase());
      if (existing.includes(symbol.toUpperCase())) return { success: false, error: 'Simbol ini sudah ada di watchlist.' };
    }
    const finalLabel = (label && String(label).trim()) ? String(label).trim() : symbol;
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, 3).setValues([[symbol, finalLabel, type]]);
    return { success: true };
  });
  if (!added.success) return added;
  MKT_LAST_REFRESH_ = 0;
  try { await refreshMarketPrices(); } catch (e) {}
  const item = getMarketWatchlist().filter(x => x.symbol === symbol)[0];
  if (item && item.status === 'ok') return { success: true, pending: false };
  return { success: true, pending: true, message: 'Simbol disimpan, tetapi harga belum bisa diambil: ' + ((item && item.error) || 'coba tekan Refresh sebentar lagi.') };
}

function deleteMarketWatch(symbol) {
  return withLock_(() => {
    const sheet = ensureMarketWatchlistSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false };
    const data = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] === symbol) { sheet.deleteRow(i + 2); return { success: true }; }
    }
    return { success: false, error: 'Simbol tidak ditemukan di watchlist.' };
  });
}

/* ===== Migration.js ===== */
/**
 * Alfuluz Pro v2 -- Migrasi dari spreadsheet versi lama.
 * Hanya MEMBACA spreadsheet lama. Pemetaan kolom berdasarkan nama header
 * (tidak peka huruf besar/kecil), kolom baru yang tidak ada di sumber dikosongkan.
 */
const MIGRATE_SHEETS_ = ['Transactions', 'Accounts', 'Categories', 'Goals', 'Bills', 'Investments', 'Hutang Piutang', 'Pemasukan Berulang', 'Aset', 'Budgets'];
const MIGRATE_ALIASES_ = { 'groupid': ['group id', 'group', 'split group', 'grup'], 'color': ['colour', 'warna'] };

function migrateDataFromOldVersion(oldUrl) {
  try {
    setupDatabase();
    let oldSs;
    try {
      oldSs = SpreadsheetApp.openByUrl(String(oldUrl || '').trim());
    } catch (e) {
      return { success: false, error: 'Tidak dapat membuka Spreadsheet. Pastikan URL benar dan Anda memiliki akses.' };
    }
    const required = ['Transactions', 'Accounts', 'Categories'];
    for (let i = 0; i < required.length; i++) {
      if (!oldSs.getSheetByName(required[i])) {
        return { success: false, error: 'Spreadsheet tidak valid. Pastikan URL berasal dari template Finance Flow Pro.' };
      }
    }

    const counts = {};
    withLock_(function () {
      MIGRATE_SHEETS_.forEach(function (name) {
        const oldSheet = oldSs.getSheetByName(name);
        if (!oldSheet) return;
        const oldData = oldSheet.getDataRange().getValues();
        if (oldData.length <= 1) return;

        const t = table_(name); // memastikan sheet + header baru ada
        const newHeaders = t.headers;
        const oldIdx = {};
        oldData[0].forEach(function (h, i) {
          const k = String(h).trim().toLowerCase();
          if (k && oldIdx[k] === undefined) oldIdx[k] = i;
        });

        const out = [];
        for (let r = 1; r < oldData.length; r++) {
          const row = oldData[r];
          if (row.join('').trim() === '') continue;
          out.push(newHeaders.map(function (h) {
            const key = String(h).trim().toLowerCase();
            let idx = oldIdx[key];
            if (idx === undefined && MIGRATE_ALIASES_[key]) {
              for (let a = 0; a < MIGRATE_ALIASES_[key].length && idx === undefined; a++) idx = oldIdx[MIGRATE_ALIASES_[key][a]];
            }
            return idx === undefined ? '' : row[idx];
          }));
        }
        if (!out.length) return;

        const sh = t.sh;
        if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(1, sh.getLastColumn())).clearContent();
        if (sh.getMaxRows() < out.length + 1) sh.insertRowsAfter(sh.getMaxRows(), out.length + 1 - sh.getMaxRows());
        sh.getRange(2, 1, out.length, newHeaders.length).setValues(out);
        counts[name] = out.length;
        invalidate_(name);
      });
    }, 30000);

    clearCaches();
    resetMemo_();
    return { success: true, counts: counts };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

/* ===== Notifications.js ===== */
/**
 * Alfuluz Pro v2 -- Notifikasi (lonceng di pojok kanan atas).
 *
 * Notifikasi TIDAK disimpan di sheet: dihitung ulang setiap dibuka dari data yang sudah ada
 * (budget, tagihan, utang/piutang, saldo akun). Yang disimpan hanya status "sudah dibaca" dan
 * "dibersihkan" (daftar id) di Document Properties, jadi ikut di semua perangkat & tidak menambah sheet.
 *
 * Id sengaja memuat periode/tanggal jatuh tempo (mis. "bo|Belanja|2026-10"): bulan baru atau
 * jatuh tempo baru = notifikasi baru. Id yang kondisinya sudah selesai dibuang dari status
 * tersimpan, sehingga bila masalahnya muncul lagi, notifikasinya muncul lagi.
 *
 * Backend hanya mengirim DATA terstruktur (kind + angka); teksnya dirangkai di frontend (id/en).
 */
const NOTIF_PROP_ = 'ALF_NOTIF_STATE';
const NOTIF_LOW_DEFAULT_ = 500000;   // ambang "saldo menipis" (0 = nonaktif)
const NOTIF_DUE_DAYS_ = 3;           // tagihan/utang diingatkan mulai H-3
const NOTIF_NEAR_PCT_ = 85;          // budget "hampir habis" mulai 85% (sama dengan warna kuning kartu)
const NOTIF_MAX_IDS_ = 400;

function notifState_() {
  let s = {};
  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(NOTIF_PROP_);
    s = raw ? JSON.parse(raw) : {};
  } catch (e) { s = {}; }
  const low = Number(s.low);
  return {
    read: Array.isArray(s.read) ? s.read.map(String) : [],
    cleared: Array.isArray(s.cleared) ? s.cleared.map(String) : [],
    low: (s.low === undefined || s.low === null || !isFinite(low) || low < 0) ? NOTIF_LOW_DEFAULT_ : low
  };
}

function notifSave_(s) {
  const out = { read: s.read.slice(-NOTIF_MAX_IDS_), cleared: s.cleared.slice(-NOTIF_MAX_IDS_), low: s.low };
  PropertiesService.getDocumentProperties().setProperty(NOTIF_PROP_, JSON.stringify(out));
}

function notifYmd_(d) {
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}

/** Susun semua notifikasi yang berlaku SAAT INI (tanpa status baca). */
function buildNotifications_(lowThreshold) {
  const items = [];
  const today = startOfToday_();

  // 1) Budget bulan berjalan: melebihi batas / hampir habis.
  safe_(() => {
    const period = today.getFullYear() + '-' + String(today.getMonth() + 1).padStart(2, '0');
    getBudgets(today.getMonth(), today.getFullYear()).forEach(b => {
      if (b.active === false || !(b.budget > 0)) return;
      const ratio = (b.spent / b.budget) * 100;
      if (b.spent > b.budget) {
        items.push({ id: 'bo|' + b.category + '|' + period, kind: 'budget_over', level: 'warn', rank: 10, sort: -(b.spent - b.budget),
          category: b.category, spent: b.spent, budget: b.budget, over: b.spent - b.budget, period: period });
      } else if (ratio >= NOTIF_NEAR_PCT_) {
        items.push({ id: 'bn|' + b.category + '|' + period, kind: 'budget_near', level: 'info', rank: 20, sort: -ratio,
          category: b.category, pct: Math.round(ratio), left: b.budget - b.spent, budget: b.budget, period: period });
      }
    });
  }, null);

  // 2) Tagihan belum lunas yang jatuh tempo <= H-3 (termasuk yang terlambat). Tagihan Auto-Bayar dilewati.
  safe_(() => {
    billsBare_().forEach(b => {
      if (b.status === 'Paid' || b.autoPay === true) return;
      if (isNaN(b.due.getTime())) return;
      const due = new Date(b.due.getTime()); due.setHours(0, 0, 0, 0);
      const left = daysBetween_(today, due);
      if (left > NOTIF_DUE_DAYS_) return;
      items.push({ id: 'bill|' + (b.id || b.row) + '|' + notifYmd_(due), kind: 'bill', level: left <= 0 ? 'warn' : 'info',
        rank: left < 0 ? 12 : (left === 0 ? 14 : 40), sort: left,
        name: b.name, amount: b.amount, daysLeft: left, dueDate: notifYmd_(due) });
    });
  }, null);

  // 3) Tagihan otomatis kartu kredit / paylater yang saldonya minus (jatuh tempo: tanggal 1 bulan depan).
  safe_(() => {
    const nextFirstDefault = new Date(today.getFullYear(), today.getMonth() + 1, 1);
    getAccounts().forEach(a => {
      if (LIABILITY_ACCOUNT_TYPES_.indexOf(a.type) === -1 || !(a.balance < 0)) return;
      const nextFirst = nextDueDate_(a.dueDay, today) || nextFirstDefault;
      const left = daysBetween_(today, nextFirst);
      if (left > NOTIF_DUE_DAYS_) return;
      items.push({ id: 'cc|' + a.name + '|' + notifYmd_(nextFirst), kind: 'bill', level: left <= 0 ? 'warn' : 'info', rank: left === 0 ? 14 : 40, sort: left,
        name: 'Tagihan ' + a.name, amount: Math.abs(a.balance), daysLeft: left, dueDate: notifYmd_(nextFirst), auto: true });
    });
  }, null);

  // 4) Utang / piutang yang belum lunas dan jatuh tempo <= H-3.
  safe_(() => {
    getDebts().forEach(d => {
      if (d.status === 'Lunas' || d.daysLeft === null || d.daysLeft > NOTIF_DUE_DAYS_ || !(d.remaining > 0)) return;
      const dueYmd = notifYmd_(new Date(d.dueDate));
      items.push({ id: 'debt|' + d.id + '|' + dueYmd, kind: 'debt', level: d.daysLeft <= 0 ? 'warn' : 'info',
        rank: d.daysLeft < 0 ? 13 : (d.daysLeft === 0 ? 15 : 41), sort: d.daysLeft,
        name: d.name, debtType: d.type === 'Piutang' ? 'Piutang' : 'Utang', amount: d.remaining, daysLeft: d.daysLeft,
        dueDate: dueYmd });
    });
  }, null);

  // 5) Saldo akun menipis (akun aset aktif; akun kewajiban & investasi tidak dihitung).
  if (lowThreshold > 0) {
    safe_(() => {
      const used = {};
      txList_().forEach(x => { used[x.account] = true; });
      getAccounts().forEach(a => {
        if (LIABILITY_ACCOUNT_TYPES_.indexOf(a.type) !== -1 || a.type === 'Investment') return;
        if (a.excludeFromNetWorth || a.isLinkedToInvestment) return;
        if (!(a.balance < lowThreshold)) return;
        if (a.balance === 0 && !used[a.name] && !a.initialBalance) return; // akun kosong yang tak pernah dipakai
        items.push({ id: 'low|' + a.name, kind: 'low_balance', level: 'info', rank: 30, sort: a.balance,
          name: a.name, balance: a.balance, threshold: lowThreshold });
      });
    }, null);
  }

  return items.sort((x, y) => (x.rank - y.rank) || (x.sort - y.sort) || String(x.id).localeCompare(String(y.id)));
}

/** Daftar notifikasi + status baca. Membuang status usang (id yang kondisinya sudah selesai). */
function getNotifications() {
  const st = notifState_();
  const all = buildNotifications_(st.low);
  const live = {};
  all.forEach(n => { live[n.id] = true; });

  const read = st.read.filter(id => live[id]);
  const cleared = st.cleared.filter(id => live[id]);
  if (read.length !== st.read.length || cleared.length !== st.cleared.length) {
    try { notifSave_({ read: read, cleared: cleared, low: st.low }); } catch (e) {}
  }
  const hide = {}; cleared.forEach(id => { hide[id] = true; });
  const isRead = {}; read.forEach(id => { isRead[id] = true; });

  const items = all.filter(n => !hide[n.id]).map(n => {
    const o = Object.assign({}, n); delete o.sort; delete o.rank;
    o.read = !!isRead[n.id];
    return o;
  });
  return { items: items, unread: items.filter(n => !n.read).length, lowThreshold: st.low };
}

/** Tandai dibaca: ids = daftar id; kosong/null = semua notifikasi yang sedang tampil. */
function markNotificationsRead(ids) {
  return withLock_(() => {
    const st = notifState_();
    const list = (Array.isArray(ids) && ids.length) ? ids.map(String) : getNotifications().items.map(n => n.id);
    list.forEach(id => { if (st.read.indexOf(id) === -1) st.read.push(id); });
    notifSave_(st);
    return { success: true };
  });
}

/** Bersihkan: sembunyikan notifikasi yang sedang tampil (muncul lagi hanya bila ada kejadian baru). */
function clearNotifications() {
  return withLock_(() => {
    const st = notifState_();
    getNotifications().items.forEach(n => {
      if (st.cleared.indexOf(n.id) === -1) st.cleared.push(n.id);
      if (st.read.indexOf(n.id) === -1) st.read.push(n.id);
    });
    notifSave_(st);
    return { success: true };
  });
}

/** Ambang "saldo menipis" (0 = matikan notifikasi saldo). */
function saveNotificationPrefs(prefs) {
  const low = Number(prefs && prefs.lowThreshold);
  if (!isFinite(low) || low < 0 || low > 1e12) return { success: false, error: 'Ambang saldo tidak valid.' };
  return withLock_(() => {
    const st = notifState_();
    st.low = Math.round(low);
    notifSave_(st);
    return { success: true };
  });
}
/* ===== Reports.js ===== */
/**
 * Alfuluz Pro v2 -- Laporan & Analitik
 * Satu kali lewat atas data transaksi per perhitungan; hasil di-memo per eksekusi.
 */

function ymKey_(d) {
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
}
function ymdKey_(d) {
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
}

function getAnalyticsData(lang) {
  const memoKey = lang === 'en' ? 'en' : 'id';
  if (MEMO_.analytics[memoKey]) return MEMO_.analytics[memoKey];
  const res = computeAnalytics_(lang);
  MEMO_.analytics[memoKey] = res;
  return res;
}

function computeAnalytics_(lang) {
  const now = new Date();
  const cutoff = getCutoffDate();
  const isEn = lang === 'en';
  const monthNames = getMonthAbbr_(lang);

  // 6 siklus terakhir (urut lama -> baru)
  const monthlyData = {};
  const order = [];
  let currentCycleKey = '';
  const trendLabels = [];
  for (let i = 5; i >= 0; i--) {
    const ref = new Date(now.getFullYear(), now.getMonth() - i, 15);
    const cycle = getBillingCycle(ref, cutoff);
    const key = ymKey_(ref);
    const label = cycleLabel_(cutoff, ref, monthNames, isEn);
    if (i === 0) currentCycleKey = key;
    trendLabels.push(label);
    order.push(key);
    monthlyData[key] = { label: label, income: 0, expense: 0, incN: 0, expN: 0, categories: {}, s: cycle.start.getTime(), e: cycle.end.getTime(), cycle: cycle };
  }

  // Data harian siklus berjalan
  const dailyData = { labels: [], income: [], expense: [] };
  const dayMap = {};
  const cur = monthlyData[currentCycleKey];
  if (cur) {
    const tempD = new Date(cur.cycle.start);
    let idx = 0;
    while (tempD < cur.cycle.end) {
      dayMap[ymdKey_(tempD)] = idx++;
      dailyData.labels.push(tempD.getDate() + ' ' + monthNames[tempD.getMonth()]);
      dailyData.income.push(0);
      dailyData.expense.push(0);
      tempD.setDate(tempD.getDate() + 1);
    }
  }

  // Satu lewatan transaksi
  const noCat = isEn ? '(No Category)' : '(Tanpa Kategori)';
  txList_().forEach(x => {
    if (isNaN(x.ts) || x.category === 'Transfer') return;
    let m = null;
    for (let k = 0; k < order.length; k++) {
      const c = monthlyData[order[k]];
      if (x.ts >= c.s && x.ts < c.e) { m = c; break; }
    }
    if (!m) return;
    const isCur = m === cur;
    const dIdx = isCur ? dayMap[ymdKey_(new Date(x.ts))] : undefined;
    if (x.type === 'Income') {
      m.income += x.amount; m.incN++;
      if (isCur && dIdx !== undefined) dailyData.income[dIdx] += x.amount;
    } else {
      m.expense += x.amount; m.expN++;
      const cat = x.category || noCat;
      m.categories[cat] = (m.categories[cat] || 0) + x.amount;
      if (isCur && dIdx !== undefined) dailyData.expense[dIdx] += x.amount;
    }
  });

  const currentMonthIncome = cur ? cur.income : 0;
  const currentMonthExpense = cur ? cur.expense : 0;
  const currentMonthCategories = cur ? cur.categories : {};

  // Saldo akun, investasi, aset fisik
  const nwParts = netWorthParts_();
  const accounts = nwParts.accounts;
  const totalAccountsBalance = nwParts.accountsBalance;
  const accountsArr = accounts.map(a => ({ name: a.name, type: a.type, amount: a.balance, logo: a.logo || '' }));
  const totalInvestments = nwParts.investments;
  const totalAssets = nwParts.assets;
  const debtNet = nwParts.debtNet;

  const trendIncome = order.map(k => monthlyData[k].income);
  const trendExpense = order.map(k => monthlyData[k].expense);

  const savingRate = currentMonthIncome > 0 ? ((currentMonthIncome - currentMonthExpense) / currentMonthIncome) * 100 : 0;
  const currentDate = new Date();

  // Rata-rata 3 bulan terakhir untuk pilar Status Keuangan (meredam fluktuasi 1 bulan).
  const recentIncomes = trendIncome.slice(-3);
  const recentExpenses = trendExpense.slice(-3);
  const avgRecentIncome = recentIncomes.reduce((a, b) => a + b, 0) / recentIncomes.length;
  const avgRecentExpense = recentExpenses.reduce((a, b) => a + b, 0) / recentExpenses.length;
  const avgRecentSavingRate = avgRecentIncome > 0 ? ((avgRecentIncome - avgRecentExpense) / avgRecentIncome) * 100 : 0;
  const hasRecentActivity = recentIncomes.some(v => v > 0) || recentExpenses.some(v => v > 0);
  const recentPeriodLabel = trendLabels.slice(-3).join(' - ');

  // ===== STATUS KEUANGAN: 6 pilar (Spend/Save/Borrow/Plan), total 100 poin =====
  // Setiap pilar punya: key (id tetap), short (keterangan satu baris untuk daftar "Rincian skor"),
  // filled (false = belum ada datanya, skor yang tampil hanyalah nilai tengah).
  const p1 = {
    key: 'cashflow', name: isEn ? 'Cash Flow' : 'Arus Kas', dimension: 'Spend', maxScore: 15, score: 0,
    description: isEn ? `Average income vs expense over the last 3 months (${recentPeriodLabel}).` : `Rata-rata pemasukan vs pengeluaran 3 bulan terakhir (${recentPeriodLabel}).`,
    advice: '', short: '', filled: true
  };
  const decPoint_ = isEn ? '.' : ',';
  if (!hasRecentActivity) {
    p1.score = 7; p1.filled = false; p1.short = isEn ? 'No cash flow recorded yet' : 'Belum ada arus kas tercatat';
    p1.advice = isEn ? 'No cash flow recorded in the last 3 months yet.' : 'Belum ada arus kas yang tercatat dalam 3 bulan terakhir.';
  } else if (avgRecentIncome > avgRecentExpense) {
    p1.score = 15; p1.short = isEn ? `${Math.round(avgRecentSavingRate)}% of income left each month` : `Sisa ${Math.round(avgRecentSavingRate)}% dari pemasukan per bulan`;
    p1.advice = isEn ? 'Very healthy! Your average income over the last 3 months is higher than your expenses.' : 'Sangat sehat! Rata-rata pemasukanmu 3 bulan terakhir lebih besar dari pengeluaran.';
  } else if (avgRecentIncome === avgRecentExpense) {
    p1.score = 7; p1.short = isEn ? 'Break-even: nothing left over' : 'Impas: tidak ada sisa';
    p1.advice = isEn ? 'Your average income and expense over the last 3 months are balanced (break-even).' : 'Rata-rata pemasukan dan pengeluaran 3 bulan terakhir seimbang (impas).';
  } else {
    p1.score = 0;
    p1.short = avgRecentIncome > 0
      ? (isEn ? `Deficit of ${Math.round(Math.abs(avgRecentSavingRate))}% of income per month` : `Defisit ${Math.round(Math.abs(avgRecentSavingRate))}% dari pemasukan per bulan`)
      : (isEn ? 'Spending without recorded income' : 'Ada pengeluaran tanpa pemasukan');
    p1.advice = isEn ? 'Your average expense over the last 3 months is higher than your income (ongoing deficit).' : 'Rata-rata pengeluaranmu 3 bulan terakhir lebih besar dari pemasukan (defisit berkelanjutan).';
  }

  const p2 = {
    key: 'bills', name: isEn ? 'Paying Bills On Time' : 'Bayar Tagihan Tepat Waktu', dimension: 'Spend', maxScore: 15, score: 0,
    description: isEn ? 'Consistency in paying recurring bills before/on their due date.' : 'Konsistensi membayar tagihan rutin sebelum/tepat jatuh tempo.',
    advice: '', short: '', filled: true
  };
  let lateBillCount = 0;
  try {
    const tracked = getAllBills().filter(b => String(b.id).indexOf('auto-') !== 0);
    if (tracked.length === 0) {
      p2.score = 10; p2.filled = false; p2.short = isEn ? 'No recurring bills yet' : 'Belum ada tagihan rutin';
      p2.advice = isEn ? 'No recurring bills recorded yet to evaluate.' : 'Belum ada tagihan rutin yang tercatat untuk dinilai.';
    } else {
      const late = tracked.filter(b => b.status !== 'Paid' && b.daysLeft < 0);
      lateBillCount = late.length;
      if (late.length === 0) {
        p2.score = 15; p2.short = isEn ? `${tracked.length} bill(s), none late` : `${tracked.length} tagihan, tidak ada yang telat`;
        p2.advice = isEn ? 'All your bills are paid/on-track, none are late. Keep it up!' : 'Semua tagihanmu lunas/on-track, tidak ada yang telat. Pertahankan!';
      } else if (late.length === 1) {
        p2.score = 8; p2.short = isEn ? `1 late bill: ${late[0].name}` : `1 tagihan telat: ${late[0].name}`;
        p2.advice = isEn ? `You have 1 late bill (${late[0].name}). Pay it off soon to avoid penalties.` : `Ada 1 tagihan (${late[0].name}) yang telat dibayar. Segera lunasi untuk hindari denda.`;
      } else {
        p2.score = 0; p2.short = isEn ? `${late.length} late bills` : `${late.length} tagihan telat`;
        p2.advice = isEn ? `You have ${late.length} late bills. This risks extra penalties/interest.` : `Ada ${late.length} tagihan yang telat dibayar. Ini berisiko kena denda/bunga tambahan.`;
      }
    }
  } catch (e) {
    p2.score = 10; p2.filled = false; p2.short = isEn ? 'Not analyzed yet' : 'Belum bisa dianalisis';
    p2.advice = isEn ? 'Bill data could not be analyzed yet.' : 'Data tagihan belum bisa dianalisis.';
  }

  const p3 = {
    key: 'savings', name: isEn ? 'Savings Rate' : 'Rasio Tabungan', dimension: 'Save', maxScore: 15, score: 0,
    description: isEn ? `Average percentage of income successfully set aside, over the last 3 months (${recentPeriodLabel}).` : `Rata-rata persentase pendapatan yang berhasil disisihkan, 3 bulan terakhir (${recentPeriodLabel}).`,
    advice: '', short: '', filled: true
  };
  if (!hasRecentActivity) {
    p3.score = 7; p3.filled = false; p3.short = isEn ? 'No data yet' : 'Belum ada data';
    p3.advice = isEn ? 'No data yet to calculate the savings rate over the last 3 months.' : 'Belum ada data untuk menghitung rasio tabungan dalam 3 bulan terakhir.';
  } else if (avgRecentSavingRate >= 20) {
    p3.score = 15; p3.advice = isEn ? `Excellent! You saved an average of ${avgRecentSavingRate.toFixed(0)}% of your income (healthy standard: 20%+).` : `Luar biasa! Rata-rata kamu menabung ${avgRecentSavingRate.toFixed(0)}% dari pendapatan (standar sehat: 20%+).`;
  } else if (avgRecentSavingRate >= 10) {
    p3.score = 11; p3.advice = isEn ? 'Good, your average savings rate is above 10%. Try to gradually increase it to 20%.' : 'Bagus, rata-rata rasio tabunganmu di atas 10%. Coba tingkatkan bertahap ke 20%.';
  } else if (avgRecentSavingRate > 0) {
    p3.score = 6; p3.advice = isEn ? 'Better than zero, but your average is still far from the healthy standard (20%). Evaluate non-priority spending.' : 'Lebih baik dari nol, tapi rata-ratamu masih jauh dari standar sehat (20%). Evaluasi pengeluaran non-prioritas.';
  } else {
    p3.score = 0; p3.advice = isEn ? 'Your average savings rate is zero or negative over the last 3 months. Evaluate your spending pattern immediately.' : 'Rata-rata rasio tabunganmu nol atau negatif dalam 3 bulan terakhir. Segera evaluasi pola pengeluaranmu.';
  }

  if (p3.filled) {
    const r3 = Math.round(avgRecentSavingRate);
    p3.short = avgRecentSavingRate > 0
      ? (isEn ? `Saving ${r3}% of income` : `Menabung ${r3}% dari pemasukan`)
      : (isEn ? 'Nothing set aside from income' : 'Belum ada yang disisihkan dari pemasukan');
  }

  const p4 = {
    key: 'emergency', name: isEn ? 'Emergency Fund' : 'Dana Darurat', dimension: 'Save', maxScore: 20, score: 0,
    description: isEn ? 'Readiness of liquid funds for emergency situations (target from the Dashboard page).' : 'Kesiapan dana cair menghadapi situasi darurat (target dari halaman Dashboard).',
    advice: '', short: '', filled: true
  };
  let efInfo = null;
  try {
    const ef = getEmergencyFundData();
    efInfo = ef;
    const monthsTxt = String(ef.monthsCovered).replace('.', decPoint_);
    p4.short = isEn ? `${monthsTxt} of ${ef.targetMonths} months of expenses` : `${monthsTxt} dari target ${ef.targetMonths} bulan pengeluaran`;
    if (ef.avgMonthlyExpense <= 0) {
      p4.score = 8; p4.filled = false; p4.short = isEn ? 'No expense data yet' : 'Belum ada data pengeluaran';
      p4.advice = isEn ? 'No expense data yet to calculate the emergency fund target.' : 'Belum ada data pengeluaran untuk menghitung target dana darurat.';
    } else if (ef.progress >= 100) {
      p4.score = 20; p4.advice = isEn ? `Your emergency fund has reached the ${ef.targetMonths}-month expense target. Great job!` : `Dana daruratmu sudah mencapai target ${ef.targetMonths} bulan pengeluaran. Mantap!`;
    } else if (ef.progress >= 50) {
      p4.score = 12; p4.advice = isEn ? `Your emergency fund is at ${ef.progress.toFixed(0)}% of the target. Keep setting aside a little at a time.` : `Dana daruratmu baru ${ef.progress.toFixed(0)}% dari target. Terus disisihkan sedikit demi sedikit.`;
    } else if (ef.progress > 0) {
      p4.score = 6; p4.advice = isEn ? `Your emergency fund is still at ${ef.progress.toFixed(0)}% of the ${ef.targetMonths}-month expense target. This is an area to prioritize.` : `Dana daruratmu masih ${ef.progress.toFixed(0)}% dari target ${ef.targetMonths} bulan pengeluaran. Ini area yang perlu diprioritaskan.`;
    } else {
      p4.score = 0; p4.advice = isEn ? 'No emergency fund at all yet. Risky if something unexpected happens.' : 'Belum ada dana darurat sama sekali. Rawan kalau ada kejadian tak terduga.';
    }
  } catch (e) {
    efInfo = null;
    p4.score = 8; p4.filled = false; p4.short = isEn ? 'Not analyzed yet' : 'Belum bisa dianalisis';
    p4.advice = isEn ? 'Emergency fund data could not be analyzed yet.' : 'Data dana darurat belum bisa dianalisis.';
  }

  const p5 = {
    key: 'debt', name: isEn ? 'Debt Burden' : 'Beban Utang', dimension: 'Borrow', maxScore: 20, score: 0,
    description: isEn ? 'Total outstanding debt compared to your average monthly income (last 3 months).' : 'Total utang yang belum lunas dibandingkan rata-rata pendapatan bulananmu (3 bulan terakhir).',
    advice: '', short: '', filled: true
  };
  let debtInfo = null; // { total, months } untuk saran pelunasan
  try {
    const ds = getDebtSummary();
    if (ds.totalUtang <= 0) {
      p5.score = 20; p5.short = isEn ? 'No outstanding debt' : 'Tidak ada utang berjalan';
      p5.advice = isEn ? 'You have no outstanding debt. A financial position free of debt burden!' : 'Kamu tidak punya utang yang belum lunas. Posisi keuangan bebas beban utang!';
    } else if (avgRecentIncome <= 0) {
      p5.score = 10; p5.filled = false; p5.short = isEn ? 'No income data to compare' : 'Belum ada data pemasukan';
      p5.advice = isEn ? 'No income data yet to fairly assess the debt burden.' : 'Belum ada data pendapatan untuk menilai beban utang secara adil.';
    } else {
      const months = ds.totalUtang / avgRecentIncome;
      debtInfo = { total: ds.totalUtang, months: months };
      p5.short = isEn ? `Debt is ${months.toFixed(1)}x monthly income` : `Utang ${months.toFixed(1).replace('.', ',')}x pemasukan bulanan`;
      if (months <= 1) { p5.score = 16; p5.advice = isEn ? 'Your total debt is still under 1x your monthly income -- fairly light.' : 'Total utangmu masih di bawah 1x pendapatan bulanan -- cukup ringan.'; }
      else if (months <= 3) { p5.score = 11; p5.advice = isEn ? `Your total debt equals ${months.toFixed(1)}x your monthly income. Still reasonable, but start focusing on paying it off.` : `Total utangmu setara ${months.toFixed(1)}x pendapatan bulanan. Masih wajar, tapi mulai fokus melunasi.`; }
      else if (months <= 6) { p5.score = 5; p5.advice = isEn ? `Your total debt equals ${months.toFixed(1)}x your monthly income. Fairly heavy, prioritize paying it off.` : `Total utangmu setara ${months.toFixed(1)}x pendapatan bulanan. Cukup berat, prioritaskan pelunasan.`; }
      else { p5.score = 0; p5.advice = isEn ? `Your total debt equals ${months.toFixed(1)}x your monthly income. This is a risky level, consider debt restructuring/consolidation.` : `Total utangmu setara ${months.toFixed(1)}x pendapatan bulanan. Ini level berisiko, pertimbangkan restrukturisasi/konsolidasi utang.`; }
    }
  } catch (e) {
    p5.score = 10; p5.filled = false; p5.short = isEn ? 'Not analyzed yet' : 'Belum bisa dianalisis';
    p5.advice = isEn ? 'Debt data could not be analyzed yet.' : 'Data utang belum bisa dianalisis.';
  }

  const p6 = {
    key: 'plan', name: isEn ? 'Financial Planning' : 'Perencanaan Keuangan', dimension: 'Plan', maxScore: 15, score: 0,
    description: isEn ? 'Whether you have set financial targets and are moving towards them.' : 'Apakah kamu sudah menetapkan target finansial dan bergerak menuju target itu.',
    advice: '', short: '', filled: true
  };
  let planInfo = { hasFF: false, goalCount: 0, avgProg: 0 };
  try {
    let planScore = 0;
    const notes = [];
    if (getFinancialFreedomTarget() > 0) {
      planInfo.hasFF = true;
      planScore += 7;
      notes.push(isEn ? 'Financial Freedom target is set' : 'target Financial Freedom sudah diatur');
    }
    const goals = getActiveGoals();
    if (goals.length > 0) {
      const avgProg = goals.reduce((s, g) => s + g.progress, 0) / goals.length;
      planInfo.goalCount = goals.length; planInfo.avgProg = avgProg;
      if (avgProg > 0) {
        planScore += 8;
        notes.push(isEn ? `${goals.length} active savings goal(s) with an average progress of ${avgProg.toFixed(0)}%` : `${goals.length} target tabungan aktif dengan progres rata-rata ${avgProg.toFixed(0)}%`);
      } else {
        planScore += 4;
        notes.push(isEn ? `${goals.length} savings goal(s) created, but progress is still 0%` : `${goals.length} target tabungan sudah dibuat, tapi progresnya masih 0%`);
      }
    }
    p6.score = planScore;
    const shortParts = [];
    if (planInfo.goalCount > 0) shortParts.push(isEn ? `${planInfo.goalCount} goal(s), avg ${Math.round(planInfo.avgProg)}%` : `${planInfo.goalCount} target, rata-rata ${Math.round(planInfo.avgProg)}%`);
    if (planInfo.hasFF) shortParts.push(isEn ? 'Financial Freedom set' : 'Financial Freedom diatur');
    p6.short = shortParts.length ? shortParts.join(' \u00b7 ') : (isEn ? 'No targets set yet' : 'Belum ada target');
    if (planScore >= 12) p6.advice = isEn ? `Your financial planning is on track: ${notes.join(', ')}.` : `Perencanaan keuanganmu sudah jalan: ${notes.join(', ')}.`;
    else if (planScore > 0) p6.advice = isEn ? `You have started: ${notes.join(', ')}. Fill in more to make your financial direction clearer.` : `Sudah mulai: ${notes.join(', ')}. Lengkapi lagi supaya arah keuanganmu makin jelas.`;
    else p6.advice = isEn ? 'No Financial Freedom target or savings goals set yet. Start with one small goal first.' : 'Belum ada target Financial Freedom atau target tabungan yang diatur. Mulai dari satu target kecil dulu.';
  } catch (e) {
    p6.score = 5; p6.filled = false; p6.short = isEn ? 'Not analyzed yet' : 'Belum bisa dianalisis';
    p6.advice = isEn ? 'Planning data could not be analyzed yet.' : 'Data perencanaan belum bisa dianalisis.';
  }

  const healthScore = p1.score + p2.score + p3.score + p4.score + p5.score + p6.score;
  // Snapshot harian TIDAK ditulis di sini (jalur kritis startup); lihat recordDailySnapshots().

  const lv = healthLevelInfo_(healthScore, isEn);
  const healthLabel = lv.name;

  const dateRange = isEn
    ? `Average of last 3 months (${recentPeriodLabel}), Bills/Emergency Fund/Debt/Plan status as of today (${monthNames[currentDate.getMonth()]} ${currentDate.getDate()}, ${currentDate.getFullYear()})`
    : `Rata-rata 3 bulan terakhir (${recentPeriodLabel}), status Tagihan/Dana Darurat/Utang/Rencana per hari ini (${currentDate.getDate()} ${monthNames[currentDate.getMonth()]} ${currentDate.getFullYear()})`;

  const allPillars = [p1, p2, p3, p4, p5, p6];
  const tips = [...allPillars].sort((a, b) => (a.score / a.maxScore) - (b.score / b.maxScore)).slice(0, 3)
    .map(p => isEn ? `Focus on improving ${p.name} (${p.dimension}): ${p.advice}` : `Fokus perbaiki ${p.name} (${p.dimension}): ${p.advice}`);

  const suggestion = buildHealthSuggestion_({
    isEn: isEn, score: healthScore, level: lv, p: { p1: p1, p2: p2, p3: p3, p4: p4, p5: p5, p6: p6 },
    ef: efInfo, debt: debtInfo, plan: planInfo, lateBills: lateBillCount,
    avgIncome: avgRecentIncome, avgExpense: avgRecentExpense, savingRate: avgRecentSavingRate
  });
  allPillars.forEach(p => { p.pct = Math.round((p.score / p.maxScore) * 100); });

  const healthDetail = {
    totalScore: healthScore,
    label: healthLabel,
    level: lv.index,
    levelMax: HEALTH_LEVEL_MAX_,
    levelName: lv.name,
    nextLevelName: lv.nextName,
    nextPct: lv.nextPct,
    pointsToNext: lv.pointsToNext,
    suggestion: suggestion,
    filledCount: allPillars.filter(p => p.filled).length,
    periodLabel: recentPeriodLabel,
    methodology: 'Terinspirasi dari FinHealth Score (Financial Health Network) — kerangka Spend, Save, Borrow, Plan',
    pillars: allPillars,
    dateRange: dateRange,
    tips: tips
  };

  // Top 5 kategori (+ warna kustom)
  let topCategories = Object.keys(currentMonthCategories).map(k => ({ name: k, amount: currentMonthCategories[k] }))
    .sort((a, b) => b.amount - a.amount).slice(0, 5);
  if (topCategories.length === 0) {
    topCategories = [{ name: isEn ? 'No expenses yet' : 'Belum ada pengeluaran', amount: 0 }];
  } else {
    const colorMap = getCategoryColorMap_();
    topCategories = topCategories.map(c => Object.assign({}, c, { color: colorMap[c.name] || '' }));
  }

  // Insight (kalimat template, bukan hasil AI)
  const insights = [];
  if (currentMonthExpense > currentMonthIncome && currentMonthIncome > 0) {
    insights.push(isEn ? '⚠️ Your expenses exceed your income this month. Watch out for negative cash flow.' : '⚠️ Pengeluaran kamu melebihi pemasukan bulan ini. Waspada arus kas negatif.');
  } else if (savingRate >= 20) {
    insights.push(isEn ? `🔥 You have reached a ${savingRate.toFixed(1)}% saving rate this month. Keep it up!` : `🔥 Kamu sudah mencapai ${savingRate.toFixed(1)}% saving rate bulan ini. Pertahankan!`);
  }
  if (topCategories.length > 0 && topCategories[0].amount > 0) {
    const big = topCategories[0];
    const perc = currentMonthExpense > 0 ? ((big.amount / currentMonthExpense) * 100).toFixed(1) : 0;
    insights.push(isEn ? `💡 ${big.name} is your biggest expense category (${perc}%).` : `💡 Kategori ${big.name} adalah pengeluaran terbesar (${perc}%).`);
  }
  const goalRows = table_('Goals').rows.filter(r => r[0]);
  if (goalRows.length > 0) {
    const topGoal = goalRows[0][0];
    insights.push(isEn ? `📈 This month savings focus: ${topGoal}. You can do it!` : `📈 Fokus tabungan bulan ini: ${topGoal}. Kamu pasti bisa!`);
  }

  // Perbandingan dengan bulan lalu
  const lm = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const lastKey = ymKey_(lm);
  const lastMonthIncome = monthlyData[lastKey] ? monthlyData[lastKey].income : 0;
  const lastMonthExpense = monthlyData[lastKey] ? monthlyData[lastKey].expense : 0;
  const lastMonthSavingRate = lastMonthIncome > 0 ? ((lastMonthIncome - lastMonthExpense) / lastMonthIncome) * 100 : 0;

  const comparisons = {
    income: lastMonthIncome > 0 ? ((currentMonthIncome - lastMonthIncome) / lastMonthIncome) * 100 : 0,
    expense: lastMonthExpense > 0 ? ((currentMonthExpense - lastMonthExpense) / lastMonthExpense) * 100 : 0,
    savingRate: savingRate - lastMonthSavingRate,
    hasLastMonthData: lastMonthIncome > 0 || lastMonthExpense > 0
  };
  const lastMonthAccountsBalance = totalAccountsBalance - (currentMonthIncome - currentMonthExpense);
  const lastMonthNetWorth = lastMonthAccountsBalance + totalInvestments + totalAssets + debtNet;
  // Total cash likuid: perubahan dihitung dari arus kas bulan ini (sama seperti pendekatan kekayaan bersih).
  const liquid = liquidCashParts_();
  const lastMonthLiquid = liquid.total - (currentMonthIncome - currentMonthExpense);
  comparisons.balance = lastMonthLiquid > 0 ? ((liquid.total - lastMonthLiquid) / lastMonthLiquid) * 100 : 0;
  comparisons.balanceDelta = liquid.total - lastMonthLiquid;   // selisih nominal (sama dengan arus kas bulan ini)
  comparisons.netWorth = lastMonthNetWorth > 0 ? (((totalAccountsBalance + totalInvestments + totalAssets + debtNet) - lastMonthNetWorth) / lastMonthNetWorth) * 100 : 0;

  return {
    netWorth: totalAccountsBalance + totalInvestments + totalAssets + debtNet,
    totalAssets: totalAssets,
    totalIncome: currentMonthIncome,
    totalExpense: currentMonthExpense,
    savingRate: savingRate.toFixed(1),
    healthScore: healthScore,
    healthLevel: lv.index,
    healthDetail: healthDetail,
    comparisons: comparisons,
    trend: { labels: trendLabels, income: trendIncome, expense: trendExpense },
    dailyTrend: dailyData,
    topCategories: topCategories,
    insights: insights,
    accounts: accountsArr,
    balanceSheet: nwParts.balanceSheet,
    liquid: { total: liquid.total, accountsTotal: liquid.accountsTotal, equivalents: liquid.equivalents, accounts: liquid.accounts.map(a => ({ name: a.name, amount: a.amount })), holdings: liquid.holdings.map(h => ({ name: h.name, amount: h.amount })) },
    // Rincian untuk kartu ringkasan Beranda (hanya data yang sudah ada, tanpa perhitungan baru)
    invested: cur ? investedInRange_(cur.s, cur.e) : 0,
    incomeCount: cur ? cur.incN : 0,
    expenseCount: cur ? cur.expN : 0,
    daysTotal: cur ? cycleDaysInfo_(cur.s, cur.e).total : 0,
    daysElapsed: cur ? cycleDaysInfo_(cur.s, cur.e).elapsed : 0,
    nwParts: { cash: totalAccountsBalance, investments: totalInvestments, assets: totalAssets, debt: debtNet }
  };
}

// ===== Level Status Keuangan (0..5) =====
// Batas bawah skor tiap level. Nama level mengikuti bahasa; klien memakai `healthLevel` (angka) untuk kartu Beranda.
const HEALTH_LEVEL_MIN_ = [0, 20, 40, 55, 70, 85];
const HEALTH_LEVEL_MAX_ = 5;
const HEALTH_LEVEL_NAMES_ = {
  id: ['Kritis', 'Perlu perhatian', 'Cukup', 'Stabil', 'Sehat', 'Sangat sehat'],
  en: ['Critical', 'Needs attention', 'Fair', 'Stable', 'Healthy', 'Very healthy']
};

function healthLevelInfo_(score, isEn) {
  const names = HEALTH_LEVEL_NAMES_[isEn ? 'en' : 'id'];
  let idx = 0;
  for (let i = 0; i < HEALTH_LEVEL_MIN_.length; i++) if (score >= HEALTH_LEVEL_MIN_[i]) idx = i;
  const top = idx >= HEALTH_LEVEL_MAX_;
  const lo = HEALTH_LEVEL_MIN_[idx];
  const hi = top ? 100 : HEALTH_LEVEL_MIN_[idx + 1];
  const pct = top ? 100 : Math.max(0, Math.min(100, Math.round(((score - lo) / (hi - lo)) * 100)));
  return {
    index: idx, name: names[idx], top: top,
    nextName: top ? '' : names[idx + 1], nextPct: pct,
    pointsToNext: top ? 0 : Math.max(0, hi - score)
  };
}

/**
 * Satu saran paling berguna: aksi yang menaikkan skor paling banyak (diutamakan yang cukup untuk naik level).
 * Teks memakai token {{amt:123456}} yang diformat klien sesuai mata uang. action = kunci tombol di klien.
 * Mengembalikan null bila tidak ada yang perlu ditambah.
 */
function buildHealthSuggestion_(c) {
  const isEn = c.isEn, P = c.p, cands = [];
  const need = c.level.pointsToNext;
  const add = (key, gain, text, action, extra) => { if (gain > 0) cands.push(Object.assign({ key: key, gain: gain, text: text, action: action }, extra || {})); };

  // Dana darurat: skor bertingkat 0 / 6 (ada) / 12 (>=50%) / 20 (100%).
  if (P.p4.filled && c.ef && c.ef.targetAmount > 0 && c.ef.progress < 100) {
    const halfWay = c.ef.progress < 50;
    const goal = halfWay ? c.ef.targetAmount * 0.5 : c.ef.targetAmount;
    const amt = Math.max(1, Math.ceil(goal - c.ef.liquidBalance));
    const accts = c.ef.earmarkedAccountNames || [];
    add('emergency', (halfWay ? 12 : 20) - P.p4.score,
      isEn ? `Add {{amt:${amt}}} more to your emergency fund` : `Tambah {{amt:${amt}}} lagi ke dana darurat`,
      'transfer-ef', { amount: amt, account: accts.length ? accts[0] : '' });
  }
  // Tagihan telat
  if (P.p2.filled && c.lateBills > 0) {
    add('bills', 15 - P.p2.score,
      isEn ? (c.lateBills === 1 ? 'Pay your late bill' : `Pay your ${c.lateBills} late bills`) : `Lunasi ${c.lateBills} tagihan yang telat`, 'bills');
  }
  // Utang: turun satu tingkat rasio (6x -> 3x -> 1x -> 0)
  if (P.p5.filled && c.debt && c.avgIncome > 0) {
    const m = c.debt.months;
    const stepMonths = m > 6 ? 6 : (m > 3 ? 3 : (m > 1 ? 1 : 0));
    const stepScore = stepMonths === 6 ? 5 : (stepMonths === 3 ? 11 : (stepMonths === 1 ? 16 : 20));
    const amt = Math.max(1, Math.ceil(c.debt.total - stepMonths * c.avgIncome));
    add('debt', stepScore - P.p5.score,
      isEn ? `Pay down {{amt:${amt}}} more of your debt` : `Kurangi utang {{amt:${amt}}} lagi`, 'debts');
  }
  // Tabungan: naik ke 10% lalu 20% dari pemasukan
  if (P.p3.filled && c.avgIncome > 0 && c.savingRate < 20) {
    const target = c.savingRate < 10 ? 10 : 20;
    const amt = Math.max(1, Math.ceil(target / 100 * c.avgIncome - (c.avgIncome - c.avgExpense)));
    add('savings', (target === 10 ? 11 : 15) - P.p3.score,
      isEn ? `Set aside {{amt:${amt}}} more each month to reach ${target}% savings` : `Sisihkan {{amt:${amt}}} lagi per bulan buat capai tabungan ${target}%`, 'budget');
  }
  // Arus kas defisit / impas
  if (P.p1.filled && P.p1.score < 15) {
    add('cashflow', 15 - P.p1.score,
      isEn ? 'Keep spending below income' : 'Jaga pengeluaran di bawah pemasukan', 'report');
  }
  // Perencanaan
  if (P.p6.score < 15 && P.p6.filled) {
    if (!c.plan.hasFF) add('plan', 7, isEn ? 'Set a Financial Freedom target' : 'Atur target Financial Freedom', 'goals');
    else if (c.plan.goalCount === 0) add('plan', 15 - P.p6.score, isEn ? 'Create a savings goal' : 'Buat target tabungan', 'goals');
    else add('plan', 15 - P.p6.score, isEn ? 'Add progress to your savings goals' : 'Isi progres target tabunganmu', 'goals');
  }
  if (!cands.length) return null;

  const order = ['emergency', 'bills', 'debt', 'savings', 'plan', 'cashflow'];
  cands.sort((a, b) => {
    const aw = need > 0 && a.gain >= need ? 1 : 0, bw = need > 0 && b.gain >= need ? 1 : 0;
    return (bw - aw) || (b.gain - a.gain) || (order.indexOf(a.key) - order.indexOf(b.key));
  });
  const top = cands[0];
  let tail = '';
  if (!c.level.top && need > 0 && top.gain >= need) tail = isEn ? ` to reach ${c.level.nextName}.` : ` buat naik ke ${c.level.nextName}.`;
  else tail = isEn ? ` (+${top.gain} pts).` : ` (+${top.gain} poin).`;
  return { key: top.key, action: top.action, text: top.text + tail, gain: top.gain, amount: top.amount || 0, account: top.account || '' };
}

/**
 * Mencatat snapshot harian (skor kesehatan + kekayaan bersih). Dipanggil klien beberapa detik
 * SETELAH Beranda tampil, supaya penulisan ke sheet tidak memperlambat pembukaan aplikasi.
 * Idempoten: maksimal satu baris per hari, hari yang sama diperbarui.
 */
function recordDailySnapshots() {
  try {
    const a = getAnalyticsData('id');
    const p = a.nwParts;
    logHealthScoreSnapshot_(a.healthScore);
    logNetWorthSnapshot_(a.netWorth, p.investments, p.assets, p.debt);
    return { success: true };
  } catch (e) {
    return { success: false };
  }
}

// Jumlah hari dalam siklus dan berapa hari yang sudah berjalan (0 jika siklus belum dimulai).
function cycleDaysInfo_(startMs, endMs) {
  const DAY = 86400000, now = Date.now();
  const total = Math.max(1, Math.round((endMs - startMs) / DAY));
  const elapsed = now < startMs ? 0 : (now >= endMs ? total : Math.min(total, Math.floor((now - startMs) / DAY) + 1));
  return { total: total, elapsed: elapsed };
}

// ---------------------------------------------------------------------------
// Tren Skor Kesehatan: satu snapshot per hari
// ---------------------------------------------------------------------------
function logHealthScoreSnapshot_(score) {
  try {
    const todayStr = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
    const c = cache_();
    const ck = 'alf_hs_' + todayStr;
    if (c && c.get(ck) === String(score)) return; // sudah tercatat dengan skor yang sama

    const sh = table_('HealthScoreHistory').sh;
    const lastRow = sh.getLastRow();
    if (lastRow > 1) {
      const last = sh.getRange(lastRow, 1, 1, 2).getValues()[0];
      const lastDate = last[0] instanceof Date ? last[0] : new Date(last[0]);
      if (!isNaN(lastDate.getTime()) && Utilities.formatDate(lastDate, tz_(), 'yyyy-MM-dd') === todayStr) {
        if (Number(last[1]) !== score) sh.getRange(lastRow, 2).setValue(score);
        if (c) c.put(ck, String(score), 86400);
        return;
      }
    }
    sh.appendRow([new Date(), score]);
    invalidate_('HealthScoreHistory');
    if (c) c.put(ck, String(score), 86400);
  } catch (e) { /* pelengkap, diam saja */ }
}

/**
 * Snapshot Net Worth harian (maks. satu baris per hari; hari yang sama diperbarui).
 * Dipakai Net Worth Tracker supaya nilai investasi, aset, dan utang di bulan lalu
 * memakai nilai yang BENAR-BENAR tercatat saat itu, bukan nilai hari ini.
 */
function logNetWorthSnapshot_(netWorth, investments, assets, debtNet) {
  try {
    const todayStr = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd');
    const sig = [netWorth, investments, assets, debtNet].join('|');
    const c = cache_();
    const ck = 'alf_nw_' + todayStr;
    if (c && c.get(ck) === sig) return;

    const sh = table_('NetWorthHistory').sh;
    const lastRow = sh.getLastRow();
    const row = [new Date(), netWorth, investments, assets, debtNet];
    if (lastRow > 1) {
      const last = sh.getRange(lastRow, 1, 1, 1).getValues()[0][0];
      const lastDate = last instanceof Date ? last : new Date(last);
      if (!isNaN(lastDate.getTime()) && Utilities.formatDate(lastDate, tz_(), 'yyyy-MM-dd') === todayStr) {
        sh.getRange(lastRow, 2, 1, 4).setValues([row.slice(1)]);
        invalidate_('NetWorthHistory');
        if (c) c.put(ck, sig, 86400);
        return;
      }
    }
    sh.getRange(lastRow + 1, 1, 1, 5).setValues([row]);
    invalidate_('NetWorthHistory');
    if (c) c.put(ck, sig, 86400);
  } catch (e) { /* pelengkap, diam saja */ }
}

function getHealthScoreHistory() {
  try {
    const sh = table_('HealthScoreHistory').sh;
    const lastRow = sh.getLastRow();
    if (lastRow <= 1) return [];
    const numRows = Math.min(lastRow - 1, 180);
    const data = sh.getRange(lastRow - numRows + 1, 1, numRows, 2).getValues();
    return data.filter(r => r[0]).map(r => ({
      date: Utilities.formatDate(new Date(r[0]), tz_(), 'yyyy-MM-dd'),
      score: Number(r[1]) || 0
    }));
  } catch (e) {
    return [];
  }
}

function getHealthScoreDetail(lang) {
  return getAnalyticsData(lang).healthDetail;
}

// ---------------------------------------------------------------------------
// Rekap Tahunan (tahun kalender murni)
// ---------------------------------------------------------------------------
function getYearInReview(year, lang) {
  const isEn = lang === 'en';
  const monthNames = getMonthAbbr_(lang);
  const y = Number(year);
  const result = {
    year: y, totalIncome: 0, totalExpense: 0, netSavings: 0, avgSavingRate: 0,
    totalTransactions: 0, topCategory: null, bestMonth: null, worstMonth: null,
    monthlyBreakdown: [], avgHealthScore: null
  };

  const categoryTotals = {};
  const mInc = new Array(12).fill(0), mExp = new Array(12).fill(0);
  let any = false;
  txList_().forEach(x => {
    if (isNaN(x.ts)) return;
    const d = new Date(x.ts);
    if (d.getFullYear() !== y || x.category === 'Transfer') return;
    any = true;
    result.totalTransactions++;
    if (x.type === 'Income') { result.totalIncome += x.amount; mInc[d.getMonth()] += x.amount; }
    else {
      result.totalExpense += x.amount; mExp[d.getMonth()] += x.amount;
      const cn = x.category || (isEn ? '(No Category)' : '(Tanpa Kategori)');
      categoryTotals[cn] = (categoryTotals[cn] || 0) + x.amount;
    }
  });
  if (!any) return result;

  result.netSavings = result.totalIncome - result.totalExpense;
  result.avgSavingRate = result.totalIncome > 0 ? (result.netSavings / result.totalIncome) * 100 : 0;

  const cats = Object.entries(categoryTotals).sort((a, b) => b[1] - a[1]);
  if (cats.length > 0) {
    result.topCategory = { name: cats[0][0], amount: cats[0][1], pctOfExpense: result.totalExpense > 0 ? (cats[0][1] / result.totalExpense) * 100 : 0 };
  }

  result.monthlyBreakdown = monthNames.map((name, i) => ({ month: name, income: mInc[i], expense: mExp[i] }));
  const withExp = result.monthlyBreakdown.filter(m => m.expense > 0);
  if (withExp.length > 0) {
    const sorted = [...withExp].sort((a, b) => b.expense - a.expense);
    result.worstMonth = { month: sorted[0].month, expense: sorted[0].expense };
    result.bestMonth = { month: sorted[sorted.length - 1].month, expense: sorted[sorted.length - 1].expense };
  }

  try {
    const scores = getHealthScoreHistory().filter(h => new Date(h.date).getFullYear() === y).map(h => h.score);
    if (scores.length >= 3) result.avgHealthScore = Math.round(scores.reduce((a, b) => a + b, 0) / scores.length);
  } catch (e) {}
  return result;
}

// ---------------------------------------------------------------------------
// Laporan detail satu siklus + tren 6 siklus + perbandingan kategori
// month: 1-12
// ---------------------------------------------------------------------------
function getDetailedReport(month, year, lang, cats) {
  const isEn = lang === 'en';
  const cutoff = getCutoffDate();
  const m = parseInt(month, 10), y = parseInt(year, 10);
  const noCat = isEn ? '(No Category)' : '(Tanpa Kategori)';
  const allList = txList_();

  // Filter kategori (opsional). Kosong/null = semua kategori.
  const pick = {};
  let pickN = 0;
  (Array.isArray(cats) ? cats : []).forEach(c => { const k = String(c == null ? '' : c); if (k && !pick[k]) { pick[k] = true; pickN++; } });
  const passes_ = x => pickN === 0 || pick[x.category || noCat] === true;

  const cycle = getBillingCycle(new Date(y, m - 1, 15), cutoff);
  const s = cycle.start.getTime(), e = cycle.end.getTime();
  let income = 0, expense = 0;
  const categoryMap = {};
  const txOut = [];
  const avail = {};   // kategori yang ADA di siklus ini (tanpa filter) untuk mengisi pilihan filter
  let totalCount = 0;
  allList.forEach(x => {
    if (x.ts >= s && x.ts < e) {
      const an = x.category || noCat;
      const a = avail[an] || (avail[an] = { name: an, count: 0, income: 0, expense: 0 });
      a.count++;
      if (x.type === 'Income') a.income += x.amount; else a.expense += x.amount;
      totalCount++;
    }
  });
  const list = pickN === 0 ? allList : allList.filter(passes_);
  list.forEach(x => {
    if (!(x.ts >= s && x.ts < e)) return;
    const category = x.category || noCat;
    txOut.push({
      id: x.row,
      date: Utilities.formatDate(new Date(x.ts), tz_(), 'yyyy-MM-dd'),
      type: x.type, amount: x.amount, category: category, account: x.account || '',
      title: x.notes || (isEn ? '(No Notes)' : '(Tanpa Keterangan)'),
      _ts: x.ts
    });
    if (category !== 'Transfer') {
      if (x.type === 'Income') income += x.amount;
      else { expense += x.amount; categoryMap[category] = (categoryMap[category] || 0) + x.amount; }
    }
  });

  let categories = Object.keys(categoryMap).map(k => ({ name: k, amount: categoryMap[k] })).sort((a, b) => b.amount - a.amount);
  if (categories.length > 0) {
    const cm = getCategoryColorMap_();
    categories = categories.map(c => Object.assign({}, c, { color: cm[c.name] || '' }));
  }

  // Perbandingan kategori vs siklus sebelumnya
  const prev = getBillingCycle(new Date(y, m - 2, 15), cutoff);
  const ps = prev.start.getTime(), pe = prev.end.getTime();
  const prevMap = {};
  list.forEach(x => {
    if (x.type === 'Expense' && x.category !== 'Transfer' && x.ts >= ps && x.ts < pe) {
      const cn = x.category || noCat;
      prevMap[cn] = (prevMap[cn] || 0) + x.amount;
    }
  });
  const names = {};
  Object.keys(categoryMap).forEach(k => names[k] = true);
  Object.keys(prevMap).forEach(k => names[k] = true);
  const categoryComparison = Object.keys(names).map(name => {
    const current = categoryMap[name] || 0, previous = prevMap[name] || 0;
    let changePct = null;
    if (previous > 0) changePct = ((current - previous) / previous) * 100;
    else if (current > 0) changePct = 100;
    return { name: name, current: current, previous: previous, changePct: changePct };
  }).filter(c => c.current > 0 || c.previous > 0)
    .sort((a, b) => Math.abs(b.current - b.previous) - Math.abs(a.current - a.previous))
    .slice(0, 8);

  // Tren 6 siklus berakhir di bulan yang dipilih
  const monthNames = getMonthAbbr_(lang);
  const trendLabels = [], tCycles = [];
  const trendIncome = [0, 0, 0, 0, 0, 0], trendExpense = [0, 0, 0, 0, 0, 0];
  for (let i = 5; i >= 0; i--) {
    const d = new Date(y, m - 1 - i, 15);
    const c = getBillingCycle(d, cutoff);
    trendLabels.push(cycleLabel_(cutoff, d, monthNames, isEn));
    tCycles.push([c.start.getTime(), c.end.getTime()]);
  }
  list.forEach(x => {
    if (x.category === 'Transfer') return;
    for (let i = 0; i < 6; i++) {
      if (x.ts >= tCycles[i][0] && x.ts < tCycles[i][1]) {
        if (x.type === 'Income') trendIncome[i] += x.amount; else trendExpense[i] += x.amount;
        break;
      }
    }
  });

  txOut.sort((a, b) => b._ts - a._ts || b.id - a.id);
  txOut.forEach(t => delete t._ts);

  const cmAll = getCategoryColorMap_();
  const colorAll = {};   // warna semua kategori (pemasukan juga) untuk kartu porsi
  categoryList_().forEach(c => { if (c.color) colorAll[c.name] = c.color; });
  const availableCategories = Object.keys(avail).map(k => {
    const a = avail[k];
    return {
      name: k, count: a.count, income: a.income, expense: a.expense, color: cmAll[k] || '',
      kind: k === 'Transfer' ? 'Transfer' : (a.income > 0 && a.expense > 0 ? 'Mixed' : (a.income > 0 ? 'Income' : 'Expense'))
    };
  }).sort((a, b) => (b.income + b.expense) - (a.income + a.expense));

  return {
    income: income, expense: expense, categories: categories, categoryComparison: categoryComparison,
    availableCategories: availableCategories, filtered: pickN > 0, totalCount: totalCount,
    transactions: txOut, categoryColors: colorAll,
    period: { start: Utilities.formatDate(new Date(s), tz_(), 'yyyy-MM-dd'), end: Utilities.formatDate(new Date(e - 1), tz_(), 'yyyy-MM-dd') },
    trend: { labels: trendLabels, income: trendIncome, expense: trendExpense }
  };
}

// ---------------------------------------------------------------------------
// Analitik lanjutan: top 20, hari paling boros, proyeksi bulan depan
// ---------------------------------------------------------------------------
function getAdvancedAnalytics(lang) {
  const isEn = lang === 'en';
  const result = { top20Expense: [], top20Income: [], busiestDay: null, dayOfWeekBreakdown: [], nextMonthForecast: 0 };
  const list = txList_();
  if (list.length === 0) return result;

  const dayNames = isEn
    ? ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']
    : ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
  const dayTotals = [0, 0, 0, 0, 0, 0, 0];
  const expenses = [], incomes = [];

  list.forEach(x => {
    if (x.category === 'Transfer') return;
    const item = { date: isNaN(x.ts) ? x.date : new Date(x.ts).toISOString(), category: x.category, notes: x.notes, amount: x.amount };
    if (x.type === 'Expense') {
      expenses.push(item);
      if (!isNaN(x.ts)) dayTotals[new Date(x.ts).getDay()] += x.amount;
    } else {
      incomes.push(item);
    }
  });

  result.top20Expense = expenses.sort((a, b) => b.amount - a.amount).slice(0, 20);
  result.top20Income = incomes.sort((a, b) => b.amount - a.amount).slice(0, 20);
  result.dayOfWeekBreakdown = dayNames.map((name, i) => ({ day: name, total: dayTotals[i] }));
  const maxDay = Math.max(...dayTotals);
  if (maxDay > 0) result.busiestDay = { day: dayNames[dayTotals.indexOf(maxDay)], total: maxDay };

  result.nextMonthForecast = avgCycleExpense_(3);
  return result;
}

// ---------------------------------------------------------------------------
// Net Worth Tracker: rekonstruksi mundur 6 siklus.
// Nilai investasi & aset historis tidak tersimpan -> dianggap sama dengan sekarang (estimasi).
// ---------------------------------------------------------------------------
/**
 * Komponen Net Worth -- SATU sumber kebenaran, dipakai Dashboard (getAnalyticsData)
 * dan Net Worth Tracker (getNetWorthHistory) supaya angkanya selalu sama.
 * Saldo akun = semua akun (termasuk kartu kredit/paylater yang bersaldo negatif) KECUALI
 * akun yang terhubung ke Investasi (nilainya sudah dihitung di portofolio) dan akun yang
 * ditandai "Abaikan di Kekayaan" oleh pengguna.
 */
function netWorthParts_() {
  const accounts = getAccounts();
  const linked = {};
  let accountsBalance = 0, accPos = 0, accNeg = 0;
  accounts.forEach(a => {
    if (a.isLinkedToInvestment || a.excludeFromNetWorth) { linked[a.name] = true; return; }
    accountsBalance += a.balance;
    if (a.balance > 0) accPos += a.balance; else if (a.balance < 0) accNeg += -a.balance;
  });
  let investments = 0;
  if (settingBool_('INCLUDE_INVESTMENTS', true)) table_('Investments').rows.forEach(r => { investments += num_(r[5]); });
  let assets = 0;
  if (settingBool_('INCLUDE_ASSETS', true)) table_('Aset').rows.forEach(r => { assets += num_(r[4]); });
  // Piutang (uang yang akan diterima) menambah, utang (yang harus dibayar) mengurangi.
  let debtNet = 0, piutang = 0, utang = 0;
  try { const ds = getDebtSummary(); debtNet = ds.netPosition; piutang = ds.totalPiutang; utang = ds.totalUtang; } catch (e) {}
  // Neraca ringkas: Total aset - Utang = Kekayaan Bersih (angka yang sama dengan Tren Kekayaan Bersih).
  //  aset = saldo akun positif + investasi + aset tetap + piutang
  //  utang = saldo akun negatif (kartu kredit/paylater) + utang di menu Hutang Piutang
  const balanceSheet = { assets: accPos + investments + assets + piutang, debts: accNeg + utang };
  return { accounts: accounts, linked: linked, accountsBalance: accountsBalance, investments: investments, assets: assets, debtNet: debtNet, balanceSheet: balanceSheet };
}

/** Jumlah bulan default "Tahun ini" (Jan s/d bulan berjalan, minimal 3 titik). */
function nwYtdCount_() { return Math.max(3, new Date().getMonth() + 1); }

function getNetWorthHistory(lang, count) {
  try {
    const N = Math.max(2, Math.min(36, parseInt(count, 10) || 6));
    const cutoff = getCutoffDate();
    const now = new Date();
    const isEn = lang === 'en';
    const monthNames = getMonthAbbr_(lang);

    const nw = netWorthParts_();
    const currentAccountsBalance = nw.accountsBalance;
    const linked = nw.linked;
    const totalInvestments = nw.investments;
    const totalAssets = nw.assets;
    const debtNet = nw.debtNet;

    const cycles = [];
    for (let i = 0; i < N; i++) {
      const ref = new Date(now.getFullYear(), now.getMonth() - i, 15);
      const c = getBillingCycle(ref, cutoff);
      cycles.push({ label: cycleLabel_(cutoff, ref, monthNames, isEn), month: ref.getMonth(), year: ref.getFullYear(), s: c.start.getTime(), e: c.end.getTime(), net: 0 });
    }
    txList_().forEach(x => {
      if (linked[x.account]) return;
      for (let i = 0; i < N; i++) {
        if (x.ts >= cycles[i].s && x.ts < cycles[i].e) { cycles[i].net += x.type === 'Income' ? x.amount : -x.amount; break; }
      }
    });
    cycles.reverse();

    // Nilai investasi + aset + utang tiap siklus: pakai snapshot terakhir dalam siklus itu bila ada;
    // siklus berjalan selalu memakai nilai hidup (= angka di Dashboard).
    const snaps = [];
    try {
      table_('NetWorthHistory').rows.forEach(r => {
        const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
        if (!isNaN(d.getTime()) && r[1] !== '') snaps.push({ ts: d.getTime(), other: num_(r[2]) + num_(r[3]) + num_(r[4]) });
      });
    } catch (e) {}
    const liveOther = totalInvestments + totalAssets + debtNet;
    const otherByCycle = cycles.map((cy, i) => {
      if (i === cycles.length - 1) return liveOther;
      let found = null;
      snaps.forEach(s => { if (s.ts >= cy.s && s.ts < cy.e && (!found || s.ts >= found.ts)) found = s; });
      return found ? found.other : liveOther;
    });

    const netWorthByMonth = new Array(N).fill(0);
    let running = currentAccountsBalance;
    for (let i = N - 1; i >= 0; i--) {
      netWorthByMonth[i] = running + otherByCycle[i];
      running -= cycles[i].net;
    }
    return { labels: cycles.map(c => c.label), months: cycles.map(c => c.month), years: cycles.map(c => c.year), cutoff: cutoff, netWorth: netWorthByMonth };
  } catch (e) {
    return { labels: [], netWorth: [], error: 'ERROR: ' + e.message };
  }
}

// ---------------------------------------------------------------------------
// Diinvestasikan: total transfer MASUK ke akun jenis Investasi / yang terhubung ke Portofolio
// dalam satu rentang waktu [s, e). Transfer tidak dihitung sebagai pengeluaran, jadi angka ini
// ditampilkan terpisah di kartu Arus Kas Beranda.
// ---------------------------------------------------------------------------
function investedInRange_(s, e) {
  const names = {};
  try { getAccounts().forEach(a => { if (a.type === 'Investment' || a.isLinkedToInvestment) names[a.name] = true; }); } catch (err) {}
  let sum = 0;
  txList_().forEach(x => {
    if (x.type !== 'Income' || x.category !== 'Transfer' || !names[x.account] || isNaN(x.ts)) return;
    if (x.ts >= s && x.ts < e) sum += x.amount;
  });
  return sum;
}

// ---------------------------------------------------------------------------
// Beranda per bulan (navigasi < Oktober 2026 >): hanya bagian yang bergantung siklus.
// Saldo, kekayaan bersih, skor kesehatan, target & tagihan tetap "kondisi saat ini" (diisi klien).
// month: 1-12 (bulan kalender yang dipetakan ke siklus, sama seperti halaman Laporan)
// ---------------------------------------------------------------------------
function getDashboardMonth(month, year, lang) {
  const isEn = lang === 'en';
  const m = parseInt(month, 10), y = parseInt(year, 10);
  if (!(m >= 1 && m <= 12) || !(y >= 2000 && y <= 2100)) throw new Error(isEn ? 'Invalid month.' : 'Bulan tidak valid.');
  const cutoff = getCutoffDate();
  const monthNames = getMonthAbbr_(lang);
  const noCat = isEn ? '(No Category)' : '(Tanpa Kategori)';

  // 6 siklus berakhir di bulan terpilih (urut lama -> baru); indeks 5 = terpilih, 4 = sebelumnya
  const cycles = [], trendLabels = [];
  for (let i = 5; i >= 0; i--) {
    const ref = new Date(y, m - 1 - i, 15);
    const c = getBillingCycle(ref, cutoff);
    cycles.push({ s: c.start.getTime(), e: c.end.getTime(), start: c.start, end: c.end });
    trendLabels.push(cycleLabel_(cutoff, ref, monthNames, isEn));
  }
  const sel = cycles[5];
  const trendIncome = [0, 0, 0, 0, 0, 0], trendExpense = [0, 0, 0, 0, 0, 0];
  let selIncN = 0, selExpN = 0;
  const dailyData = { labels: [], income: [], expense: [] };
  const dayMap = {};
  const tmp = new Date(sel.start);
  let di = 0;
  while (tmp < sel.end) {
    dayMap[ymdKey_(tmp)] = di++;
    dailyData.labels.push(tmp.getDate() + ' ' + monthNames[tmp.getMonth()]);
    dailyData.income.push(0); dailyData.expense.push(0);
    tmp.setDate(tmp.getDate() + 1);
  }

  const catMap = {};
  const all = sortedTx_();
  const recent = [];
  all.forEach(x => {
    if (isNaN(x.ts)) return;
    if (x.ts >= sel.s && x.ts < sel.e && recent.length < 5) {
      recent.push({ id: x.id, date: isoOrRaw_(x.date), type: x.type, amount: x.amount, category: x.category, notes: x.notes });
    }
    if (x.category === 'Transfer') return;
    for (let i = 0; i < 6; i++) {
      if (x.ts >= cycles[i].s && x.ts < cycles[i].e) {
        const isIncome = x.type === 'Income';
        if (isIncome) trendIncome[i] += x.amount; else trendExpense[i] += x.amount;
        if (i === 5) {
          if (isIncome) selIncN++; else selExpN++;
          const di2 = dayMap[ymdKey_(new Date(x.ts))];
          if (isIncome) { if (di2 !== undefined) dailyData.income[di2] += x.amount; }
          else {
            if (di2 !== undefined) dailyData.expense[di2] += x.amount;
            const cat = x.category || noCat;
            catMap[cat] = (catMap[cat] || 0) + x.amount;
          }
        }
        break;
      }
    }
  });

  const income = trendIncome[5], expense = trendExpense[5];
  const prevIncome = trendIncome[4], prevExpense = trendExpense[4];
  const savingRate = income > 0 ? ((income - expense) / income) * 100 : 0;
  const prevSaving = prevIncome > 0 ? ((prevIncome - prevExpense) / prevIncome) * 100 : 0;

  let topCategories = Object.keys(catMap).map(k => ({ name: k, amount: catMap[k] })).sort((a, b) => b.amount - a.amount).slice(0, 5);
  if (topCategories.length === 0) topCategories = [{ name: isEn ? 'No expenses yet' : 'Belum ada pengeluaran', amount: 0 }];
  else { const cm = getCategoryColorMap_(); topCategories = topCategories.map(c => Object.assign({}, c, { color: cm[c.name] || '' })); }

  const insights = [];
  if (expense > income && income > 0) insights.push(isEn ? '⚠️ Expenses exceeded income in this period.' : '⚠️ Pengeluaran melebihi pemasukan pada periode ini.');
  else if (savingRate >= 20) insights.push(isEn ? `🔥 Saving rate in this period: ${savingRate.toFixed(1)}%.` : `🔥 Rasio tabungan pada periode ini: ${savingRate.toFixed(1)}%.`);
  if (topCategories[0].amount > 0) {
    const perc = expense > 0 ? ((topCategories[0].amount / expense) * 100).toFixed(1) : 0;
    insights.push(isEn ? `💡 ${topCategories[0].name} was the biggest expense category (${perc}%).` : `💡 Kategori ${topCategories[0].name} adalah pengeluaran terbesar (${perc}%).`);
  }

  const endIncl = new Date(sel.end.getTime() - 86400000);
  const fmt = d => Utilities.formatDate(d, tz_(), 'yyyy-MM-dd');
  return {
    month: m, year: y, cutoff: cutoff, rangeStart: fmt(sel.start), rangeEnd: fmt(endIncl),
    totalIncome: income, totalExpense: expense, savingRate: savingRate.toFixed(1),
    comparisons: {
      income: prevIncome > 0 ? ((income - prevIncome) / prevIncome) * 100 : 0,
      expense: prevExpense > 0 ? ((expense - prevExpense) / prevExpense) * 100 : 0,
      savingRate: savingRate - prevSaving,
      hasLastMonthData: prevIncome > 0 || prevExpense > 0,
      balance: 0, balanceDelta: 0, netWorth: 0
    },
    trend: { labels: trendLabels, income: trendIncome, expense: trendExpense },
    dailyTrend: dailyData, topCategories: topCategories, insights: insights, recent: recent,
    invested: investedInRange_(sel.s, sel.e),
    incomeCount: selIncN, expenseCount: selExpN,
    daysTotal: cycleDaysInfo_(sel.s, sel.e).total, daysElapsed: cycleDaysInfo_(sel.s, sel.e).elapsed
  };
}
/* ===== Settings.js ===== */
/**
 * Alfuluz Pro v2 -- Pengaturan: mata uang tampilan & nama pengguna.
 * Catatan: mata uang hanya mengubah TAMPILAN, bukan mengonversi angka tersimpan.
 */
const SUPPORTED_CURRENCIES_ = ['IDR', 'USD', 'MYR', 'SGD', 'VND', 'THB', 'PHP', 'AUD', 'JPY', 'CNY', 'RUB', 'EUR', 'GBP', 'KRW', 'INR'];
const CURRENCY_SYMBOLS_ = {
  IDR: 'Rp', USD: '$', MYR: 'RM', SGD: 'S$', VND: '₫', THB: '฿', PHP: '₱',
  AUD: 'A$', JPY: '¥', CNY: '¥', RUB: '₽', EUR: '€', GBP: '£', KRW: '₩', INR: '₹'
};

function getCurrencyCode() {
  const val = getSetting('CURRENCY_CODE');
  return (val && SUPPORTED_CURRENCIES_.indexOf(val) !== -1) ? val : 'IDR';
}

function saveCurrencyCode(code) {
  if (SUPPORTED_CURRENCIES_.indexOf(code) === -1) {
    return { success: false, error: 'Kode mata uang tidak dikenali.' };
  }
  updateSetting('CURRENCY_CODE', code);
  return { success: true };
}

function getCurrencySymbol_(code) {
  return CURRENCY_SYMBOLS_[code] || 'Rp';
}

function getUserName() {
  return getSetting('USER_DISPLAY_NAME') || '';
}

function saveUserName(name) {
  name = String(name == null ? '' : name).trim();
  if (name.length > 30) return { success: false, error: 'Nama maksimal 30 karakter.' };
  updateSetting('USER_DISPLAY_NAME', name);
  return { success: true };
}

/* ===== Setup.js ===== */
/**
 * Alfuluz Pro v2 -- Setup & utilitas administrasi
 */

const SETUP_VERSION_ = '2.0.0';

/**
 * Siapkan semua sheet + kategori standar. Idempotent dan cepat: setelah setup
 * sukses, versi disimpan di DocumentProperties sehingga pemanggilan berikutnya
 * langsung selesai (sheet yang terhapus tetap dibuat ulang otomatis secara
 * lazy oleh table_()).
 */
function setupDatabase(force) {
  let created = false;
  let doneVersion = null;
  try { doneVersion = PropertiesService.getDocumentProperties().getProperty('ALF_SETUP_VERSION'); } catch (e) {}
  if (doneVersion === SETUP_VERSION_ && !force) return { success: true, created: false, skipped: true };

  const ss = ss_();
  const existing = {};
  ss.getSheets().forEach(s => { existing[s.getName()] = true; });

  Object.keys(SCHEMA_).forEach(name => {
    if (!existing[name]) created = true;
    table_(name); // membuat sheet bila belum ada + memperbaiki header
  });

  // Pastikan kategori standar ada bila sheet Categories kosong, dan beri
  // kategori sistem 'Tagihan & Utilitas' bila belum ada (dipakai Auto-Bayar).
  const cat = table_('Categories');
  const names = {};
  cat.rows.forEach(r => { if (r[0]) names[String(r[0]).toLowerCase() + '|' + r[1]] = true; });
  const toAdd = [];
  if (cat.rows.filter(r => r[0]).length === 0) {
    SEED_CATEGORIES_.forEach(c => toAdd.push([c[0], c[1], 0]));
  } else if (!names['tagihan & utilitas|expense']) {
    toAdd.push(['Tagihan & Utilitas', 'Expense', 0]);
  }
  if (toAdd.length) {
    const width = Math.max(cat.cols, 4);
    appendRows_('Categories', toAdd.map(r => { const c = r.slice(); while (c.length < width) c.push(''); return c; }));
  }

  try {
    PropertiesService.getDocumentProperties().setProperty('ALF_SETUP_VERSION', SETUP_VERSION_);
    // Simpan ID spreadsheet supaya trigger / web app standalone bisa menemukannya.
    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  } catch (e) {}

  if (created) {
    try { SpreadsheetApp.getUi().alert('✅ Database Setup Completed! Sheets created.'); } catch (e) {}
  }
  return { success: true, created: created };
}

/**
 * Menyiapkan template bersih untuk dijual: salin Spreadsheet yang sudah ada, lalu jalankan fungsi ini
 * di salinannya. Mengosongkan SEMUA data, Pengaturan (nama tampilan, target, mata uang, tema),
 * kategori buatan sendiri (kembali ke kategori standar), dan properti dokumen/skrip (tanggal cut-off,
 * penanda setup), supaya pembeli memulai dari kondisi pertama kali. Meminta konfirmasi dan tidak ada
 * di menu. Jalankan dari editor Apps Script saat spreadsheet-nya terbuka di tab lain.
 * Hasilnya memuat daftar sheet lain di file ini (bukan milik aplikasi) agar bisa diperiksa penjual.
 */
function resetDatabaseForProduction() {
  try {
    const ui = SpreadsheetApp.getUi();
    const ans = ui.alert('Hapus SEMUA data?', 'Seluruh akun, transaksi, target, tagihan, investasi, riwayat, pengaturan, dan kategori buatan sendiri akan dihapus permanen. Lanjutkan?', ui.ButtonSet.YES_NO);
    if (ans !== ui.Button.YES) return { success: false, cancelled: true };
  } catch (e) {
    return { success: false, error: 'Buka spreadsheet-nya terlebih dahulu, lalu jalankan fungsi ini lagi agar konfirmasi bisa ditampilkan.' };
  }
  let others = [];
  withLock_(() => {
    resetMemo_();
    const wipe = (name, fromCol) => {
      const sh = ss_().getSheetByName(name);
      if (sh && sh.getLastRow() > 1) {
        sh.getRange(2, fromCol || 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn() - (fromCol || 1) + 1, 1)).clearContent();
      }
    };
    ['Transactions', 'Accounts', 'Goals', 'Bills', 'Investments', 'Hutang Piutang',
     'Pemasukan Berulang', 'Aset', 'Watchlist Pasar', 'Budgets', 'Settings', 'Categories',
     'HealthScoreHistory', 'NetWorthHistory'].forEach(n => wipe(n));
    resetMemo_();
    clearCaches();
    // Kategori standar dibuat ulang (Categories dikosongkan di atas).
    setupDatabase(true);
    try {
      const dp = PropertiesService.getDocumentProperties();
      ['FINANCEFLOW_CUTOFF_DATE', 'ALF_GF_SEP', 'ALF_GF_SEEDED', 'ALF_SETUP_VERSION'].forEach(k => dp.deleteProperty(k));
      PropertiesService.getScriptProperties().deleteProperty('SPREADSHEET_ID');
    } catch (e) {}
    resetMemo_();
    clearCaches();
    others = ss_().getSheets().map(x => x.getName()).filter(n => !SCHEMA_[n]);
  });
  try {
    SpreadsheetApp.getUi().alert('✅ Template bersih. Data, pengaturan, dan kategori buatan sendiri sudah direset.' +
      (others.length ? '\n\nPeriksa manual sheet lain di file ini (bukan milik aplikasi): ' + others.join(', ') + '.' : '') +
      '\n\nJangan buka Dashboard di file ini lagi sebelum dibagikan.');
  } catch (e) {}
  return { success: true, otherSheets: others };
}
/* ===== Transactions.js ===== */
/**
 * Alfuluz Pro v2 -- Transaksi, Kategori
 *
 * Skema sheet Transactions:
 *   [ID, Date, Type, Amount, Category, Account, Notes, GroupId]
 * - Transfer disimpan sebagai 2 baris (Expense di akun asal + Income di akun
 *   tujuan), category='Transfer', dan SAMA-SAMA membawa GroupId 'TRF-xxxx'
 *   sehingga bisa dihapus berpasangan.
 * - Split struk disimpan sebagai N baris Expense dengan GroupId 'SPL-xxxx'.
 */

// ---------------------------------------------------------------------------
// Daftar transaksi ter-normalisasi (dibaca sekali per eksekusi)
// ---------------------------------------------------------------------------
function txList_() {
  if (MEMO_.tx) return MEMO_.tx;
  const t = table_('Transactions');
  const gi = t.optIdx;
  const list = [];
  for (let i = 0; i < t.rows.length; i++) {
    const r = t.rows[i];
    const type = r[2];
    if (type !== 'Income' && type !== 'Expense') continue;
    if (r[3] === '' || r[3] === null) continue;
    const amount = Number(r[3]);
    if (!isFinite(amount)) continue;
    const d = r[1] instanceof Date ? r[1] : (r[1] === '' ? new Date(NaN) : new Date(r[1]));
    list.push({
      row: i + 2,
      id: r[0] ? String(r[0]) : 'ROW-' + (i + 2),
      date: r[1],
      ts: d.getTime(),
      type: type,
      amount: amount,
      category: r[4],
      account: r[5],
      notes: r[6],
      groupId: gi >= 0 && r[gi] ? String(r[gi]) : ''
    });
  }
  MEMO_.tx = list;
  return list;
}

function findTxById_(id) {
  const key = String(id);
  return txList_().find(x => x.id === key) || null;
}

function accountExists_(name) {
  if (!name) return false;
  return table_('Accounts').rows.some(r => r[0] === name);
}

function txRow_(id, dateObj, type, amount, category, account, notes, groupId) {
  const t = table_('Transactions');
  const row = new Array(Math.max(t.cols, 8)).fill('');
  row[0] = id; row[1] = dateObj; row[2] = type; row[3] = amount;
  row[4] = category; row[5] = account; row[6] = notes;
  row[t.optIdx >= 0 ? t.optIdx : 7] = groupId || '';
  return row;
}

function validateAmount_(v) {
  const n = Number(v);
  if (!isFinite(n) || n <= 0) throw new Error('Nominal harus lebih dari 0.');
  return n;
}

// ---------------------------------------------------------------------------
// Tambah
// ---------------------------------------------------------------------------
function addTransaction(data) {
  return withLock_(() => addTransactionInternal_(data));
}

function addTransactionInternal_(data) {
  data = data || {};
  const type = data.type;
  if (type !== 'Income' && type !== 'Expense' && type !== 'Transfer') throw new Error('Tipe transaksi tidak valid.');
  const amount = validateAmount_(data.amount);
  const date = parseDateInput_(data.date) || new Date();
  const notes = data.notes == null ? '' : String(data.notes);

  if (type === 'Transfer') {
    const from = data.fromAccount, to = data.toAccount;
    if (!from || !to) throw new Error('Akun asal dan tujuan wajib dipilih.');
    if (from === to) throw new Error('Akun asal dan tujuan tidak boleh sama.');
    if (!accountExists_(from)) throw new Error('Akun asal "' + from + '" tidak ditemukan.');
    if (!accountExists_(to)) throw new Error('Akun tujuan "' + to + '" tidak ditemukan.');

    const gid = generateGroupId_('TRF');
    // Dua baris ditulis dalam SATU operasi setValues => atomik (tidak mungkin
    // tercatat setengah seperti pada versi lama).
    const idOut = generateId(), idIn = generateId();
    appendRows_('Transactions', [
      txRow_(idOut, date, 'Expense', amount, 'Transfer', from, 'To ' + to + (notes ? ': ' + notes : ''), gid),
      txRow_(idIn, date, 'Income', amount, 'Transfer', to, 'From ' + from + (notes ? ': ' + notes : ''), gid)
    ]);

    // Sinkron ke portofolio untuk akun yang "Terhubung Investasi" (asal: nilai berkurang, tujuan: nilai bertambah).
    if (!data.skipInvestmentSync) { applyLinkedInvestmentDelta_(from, -amount); applyLinkedInvestmentDelta_(to, amount); }
    return { status: 'success', message: 'Transaction added', id: idOut, ids: [idOut, idIn] };
  }

  if (!accountExists_(data.account)) throw new Error('Akun "' + (data.account || '') + '" tidak ditemukan.');
  const id = generateId();
  appendRows_('Transactions', [txRow_(id, date, type, amount, data.category == null ? '' : data.category, data.account, notes, '')]);
  if (!data.skipInvestmentSync) applyLinkedInvestmentDelta_(data.account, txDelta_(type, amount));
  return { status: 'success', message: 'Transaction added', id: id };
}

/** Simpan hasil scan struk: N item Expense dengan GroupId yang sama. */
function saveSplitTransaction(items, date, account, merchant) {
  try {
    if (!Array.isArray(items) || items.length === 0) return { success: false, error: 'Tidak ada item untuk disimpan.' };
    if (!accountExists_(account)) return { success: false, error: 'Akun tidak ditemukan.' };
    const when = parseDateInput_(date) || new Date();
    const store = merchant ? String(merchant).trim() : '';

    const rows = [];
    const gid = generateGroupId_('SPL');
    for (let i = 0; i < items.length; i++) {
      const it = items[i] || {};
      const amt = Number(it.amount);
      if (!isFinite(amt) || amt <= 0) return { success: false, error: 'Nominal item #' + (i + 1) + ' tidak valid.' };
      if (!it.category) return { success: false, error: 'Kategori item #' + (i + 1) + ' belum dipilih.' };
      const name = String(it.name || '').trim();
      const notes = store ? (name ? store + ': ' + name : store) : name;
      rows.push(txRow_(generateId(), when, 'Expense', amt, it.category, account, notes, gid));
    }
    withLock_(() => {
      appendRows_('Transactions', rows);
      applyLinkedInvestmentDelta_(account, -items.reduce((s, it) => s + Number(it.amount), 0));
    });
    return { success: true, count: rows.length, groupId: gid };
  } catch (e) {
    return { success: false, error: e.message };
  }
}

// ---------------------------------------------------------------------------
// Baca
// ---------------------------------------------------------------------------
function sortedTx_() {
  return txList_().slice().sort((a, b) => {
    const ta = isNaN(a.ts) ? -Infinity : a.ts, tb = isNaN(b.ts) ? -Infinity : b.ts;
    if (tb !== ta) return tb > ta ? 1 : -1;
    return b.row - a.row;
  });
}

function getAllTransactions() {
  return sortedTx_().map(x => ({
    id: x.id,
    date: isoOrRaw_(x.date),
    type: x.type,
    amount: x.amount,
    category: x.category,
    account: x.account,
    notes: x.notes,
    groupId: x.groupId
  }));
}

// ---------------------------------------------------------------------------
// Total cash likuid (kas dan setara kas)
// ---------------------------------------------------------------------------
// = saldo akun kas (Bank, E-Wallet, Tunai)
//   + investasi dari jenis yang ditandai "setara kas" (cepat dicairkan, < 90 hari) di Pengaturan.
// Tidak termasuk: kartu kredit/paylater (kewajiban), akun jenis Investasi atau yang terhubung ke Portofolio
// (nilainya dihitung lewat Portofolio, bukan sebagai saldo akun), aset tetap (properti, kendaraan, dst.) dan piutang.
const LIQUID_INV_TYPES_ALL_ = ['Saham', 'Reksadana', 'Crypto', 'Emas', 'Deposito', 'Lainnya'];
const LIQUID_INV_TYPES_DEFAULT_ = ['Deposito', 'Reksadana', 'Emas'];
const LIQUID_INV_KEY_ = 'LIQUID_INV_TYPES'; // "Deposito,Emas"; "-" = tidak ada yang dihitung; kosong/tidak ada = default

function getLiquidInvestmentTypes() {
  const v = getSetting(LIQUID_INV_KEY_);
  if (v === null || v === undefined || String(v).trim() === '') return LIQUID_INV_TYPES_DEFAULT_.slice();
  const s = String(v).trim();
  if (s === '-') return [];
  return s.split(',').map(x => x.trim()).filter(x => LIQUID_INV_TYPES_ALL_.indexOf(x) !== -1);
}

function saveLiquidInvestmentTypes(types) {
  const list = (Array.isArray(types) ? types : []).map(String).filter((x, i, a) => LIQUID_INV_TYPES_ALL_.indexOf(x) !== -1 && a.indexOf(x) === i);
  updateSetting(LIQUID_INV_KEY_, list.length ? list.join(',') : '-');
  invalidate_('Settings');
  return { success: true, types: list };
}

function liquidCashParts_() {
  const accounts = [];
  let accountsTotal = 0;
  try {
    getAccounts().forEach(a => {
      if (LIABILITY_ACCOUNT_TYPES_.indexOf(a.type) !== -1) return;
      if (a.type === 'Investment' || a.isLinkedToInvestment) return;
      accounts.push({ name: a.name, type: a.type, amount: a.balance });
      accountsTotal += a.balance;
    });
  } catch (e) {}
  let equivalents = 0;
  const holdings = []; // tiap investasi setara kas, supaya ikut dihitung saat mencari "terbesar"
  try {
    if (settingBool_('INCLUDE_INVESTMENTS', true)) {
      const types = getLiquidInvestmentTypes();
      if (types.length) table_('Investments').rows.forEach(r => {
        if (!r[1] || types.indexOf(String(r[2]).trim()) === -1) return;
        const v = num_(r[5]);
        equivalents += v;
        holdings.push({ name: String(r[1]), amount: v });
      });
    }
  } catch (e) {}
  return { accounts: accounts, holdings: holdings, accountsTotal: accountsTotal, equivalents: equivalents, total: accountsTotal + equivalents };
}

function getDashboardData() {
  const totalBalance = liquidCashParts_().total;

  const cycle = getBillingCycle(new Date(), getCutoffDate());
  let income = 0, expense = 0;
  const list = txList_();
  for (let i = 0; i < list.length; i++) {
    const x = list[i];
    if (x.category === 'Transfer') continue;
    if (x.ts >= cycle.start.getTime() && x.ts < cycle.end.getTime()) {
      if (x.type === 'Income') income += x.amount; else expense += x.amount;
    }
  }

  const recent = sortedTx_().slice(0, 5).map(x => ({
    id: x.id, date: isoOrRaw_(x.date), type: x.type, amount: x.amount, category: x.category, notes: x.notes
  }));

  return { balance: totalBalance, income: income, expense: expense, recent: recent };
}

// ---------------------------------------------------------------------------
// Ubah & hapus
// ---------------------------------------------------------------------------
function updateTransaction(id, data) {
  return withLock_(() => {
    data = data || {};
    const tx = findTxById_(id);
    if (!tx) return { success: false, error: 'Transaksi tidak ditemukan.' };

    // Mengubah ke "Transfer": ganti baris lama dengan pasangan transfer baru.
    if (data.type === 'Transfer') {
      if (tx.category === 'Transfer') return { success: false, error: 'Transfer tidak bisa diedit. Hapus lalu buat ulang.' };
      addTransactionInternal_(data); // validasi dulu; kalau gagal, baris lama utuh
      reverseLinkedForTxs_([tx]);
      deleteRow_('Transactions', findTxById_(id).row);
      return { success: true };
    }
    if (tx.category === 'Transfer') return { success: false, error: 'Transfer tidak bisa diedit. Hapus lalu buat ulang.' };
    if (data.type !== 'Income' && data.type !== 'Expense') return { success: false, error: 'Tipe transaksi tidak valid.' };
    const amount = validateAmount_(data.amount);
    if (!accountExists_(data.account)) return { success: false, error: 'Akun "' + (data.account || '') + '" tidak ditemukan.' };

    const date = parseDateInput_(data.date) || (tx.date instanceof Date ? tx.date : new Date());
    // Kolom B..G (Date, Type, Amount, Category, Account, Notes) sekali tulis; ID & GroupId tetap.
    setRowRange_('Transactions', tx.row, 2, [date, data.type, amount, data.category == null ? '' : data.category, data.account, data.notes == null ? '' : String(data.notes)]);
    // Investasi terhubung: batalkan dampak transaksi lama, lalu terapkan yang baru.
    reverseLinkedForTxs_([tx]);
    applyLinkedInvestmentDelta_(data.account, txDelta_(data.type, amount));
    return { success: true };
  });
}

function deleteTransaction(id) {
  return withLock_(() => {
    const tx = findTxById_(id);
    if (!tx) return { success: false };
    let rows = [tx.row];
    // Pasangan transfer selalu dihapus bersama supaya saldo kedua akun tetap seimbang.
    if (tx.groupId && tx.groupId.indexOf('TRF-') === 0) {
      rows = txList_().filter(x => x.groupId === tx.groupId).map(x => x.row);
    }
    const gone = txList_().filter(x => rows.indexOf(x.row) !== -1);
    rows.sort((a, b) => b - a).forEach(r => deleteRow_('Transactions', r));
    reverseLinkedForTxs_(gone);
    return { success: true, deleted: rows.length };
  });
}

/** Hapus banyak transaksi sekaligus (mode "Pilih" di Riwayat). Pasangan transfer ikut terhapus agar saldo kedua akun tetap seimbang. */
function deleteTransactionsBulk(ids) {
  return withLock_(() => {
    if (!Array.isArray(ids) || ids.length === 0) return { success: false, error: 'Tidak ada transaksi yang dipilih.' };
    if (ids.length > 3000) return { success: false, error: 'Terlalu banyak transaksi sekaligus (maks. 3000).' };
    const want = {};
    ids.forEach(i => { want[String(i)] = true; });
    const all = txList_();
    const rows = {}, pairs = {};
    all.forEach(x => {
      if (!want[x.id]) return;
      rows[x.row] = true;
      if (x.groupId && x.groupId.indexOf('TRF-') === 0) pairs[x.groupId] = true;
    });
    all.forEach(x => { if (x.groupId && pairs[x.groupId]) rows[x.row] = true; });
    const list = Object.keys(rows).map(Number);
    if (list.length === 0) return { success: false, error: 'Transaksi tidak ditemukan.' };
    const gone = all.filter(x => rows[x.row]);
    const deleted = deleteRowsBulk_('Transactions', list);
    reverseLinkedForTxs_(gone);
    return { success: true, deleted: deleted };
  });
}

/** Info grup struk (split) untuk dialog konfirmasi hapus. null kalau bukan bagian dari split. */
function getTransactionGroupInfo(id) {
  const tx = findTxById_(id);
  if (!tx || !tx.groupId || tx.groupId.indexOf('SPL-') !== 0) return null;
  const count = txList_().filter(x => x.groupId === tx.groupId).length;
  return { groupId: tx.groupId, count: count };
}

function deleteTransactionGroup(groupId) {
  return withLock_(() => {
    if (!groupId) return { success: false };
    const rows = txList_().filter(x => x.groupId === String(groupId)).map(x => x.row);
    if (rows.length === 0) return { success: false };
    const gone = txList_().filter(x => x.groupId === String(groupId));
    rows.sort((a, b) => b - a).forEach(r => deleteRow_('Transactions', r));
    reverseLinkedForTxs_(gone);
    return { success: true, deleted: rows.length };
  });
}

// ---------------------------------------------------------------------------
// Autocomplete catatan
// ---------------------------------------------------------------------------
function getTransactionNotesSuggestions() {
  try {
    const groups = {};
    txList_().forEach(x => {
      const notes = String(x.notes || '').trim();
      if (!notes || x.category === 'Transfer' || x.category === 'Penyesuaian Saldo') return;
      if (isNaN(x.ts)) return;
      const key = x.type + '|' + notes.toLowerCase();
      if (!groups[key] || x.ts > groups[key].ts) {
        groups[key] = { notes: notes, type: x.type, category: x.category, account: x.account, amount: x.amount, ts: x.ts };
      }
    });
    return Object.keys(groups).map(k => groups[k])
      .sort((a, b) => b.ts - a.ts)
      .slice(0, 200)
      .map(g => ({ notes: g.notes, type: g.type, category: g.category, account: g.account, amount: g.amount }));
  } catch (e) {
    return [];
  }
}

// ---------------------------------------------------------------------------
// Kategori (+ warna kustom)
// ---------------------------------------------------------------------------
function categoryList_() {
  const t = table_('Categories');
  const ci = t.optIdx;
  const out = [];
  t.rows.forEach((r, i) => {
    if (!r[0]) return;
    out.push({ row: i + 2, name: String(r[0]), type: r[1], color: ci >= 0 && r[ci] ? String(r[ci]) : '' });
  });
  return out;
}

function getCategories() {
  return categoryList_().map(c => ({ name: c.name, type: c.type, color: c.color }));
}

function getCategoriesWithColors() {
  return categoryList_().filter(c => c.type === 'Expense').map(c => ({ name: c.name, type: c.type, color: c.color }));
}

function nextCategoryColor_(used) {
  const set = {};
  used.forEach(c => { if (c) set[String(c).toLowerCase()] = true; });
  for (let i = 0; i < CATEGORY_PALETTE_.length; i++) {
    if (!set[CATEGORY_PALETTE_[i]]) return CATEGORY_PALETTE_[i];
  }
  // Palet habis: warna dari HSL dengan hue acak yang bervariasi.
  const h = (used.length * 47) % 360;
  return hslToHex_(h, 65, 55);
}

function hslToHex_(h, s, l) {
  s /= 100; l /= 100;
  const k = n => (n + h / 30) % 12;
  const a = s * Math.min(l, 1 - l);
  const f = n => l - a * Math.max(-1, Math.min(k(n) - 3, Math.min(9 - k(n), 1)));
  const hex = x => Math.round(255 * x).toString(16).padStart(2, '0');
  return '#' + hex(f(0)) + hex(f(8)) + hex(f(4));
}

function addCategory(name, type) {
  return withLock_(() => {
    name = String(name == null ? '' : name).trim();
    if (!name) return { success: false, error: 'Nama kategori tidak boleh kosong.' };
    if (type !== 'Income' && type !== 'Expense' && type !== 'Transfer') return { success: false, error: 'Tipe kategori tidak valid.' };
    const list = categoryList_();
    if (list.some(c => c.name.toLowerCase() === name.toLowerCase() && c.type === type)) {
      return { success: false, error: 'Kategori "' + name + '" sudah ada.' };
    }
    const t = table_('Categories');
    const row = new Array(Math.max(t.cols, 4)).fill('');
    row[0] = name; row[1] = type; row[2] = 0;
    if (type === 'Expense') row[t.optIdx >= 0 ? t.optIdx : 3] = nextCategoryColor_(list.map(c => c.color));
    appendRows_('Categories', [row]);
    return { success: true };
  });
}

function updateCategoryColor(name, type, color) {
  return withLock_(() => {
    if (!/^#[0-9a-fA-F]{6}$/.test(String(color || ''))) return { success: false, error: 'Warna tidak valid.' };
    const t = table_('Categories');
    const list = categoryList_();
    const hit = list.find(c => c.name === name && c.type === type) || list.find(c => c.name === name);
    if (!hit) return { success: false, error: 'Kategori tidak ditemukan.' };
    setCell_('Categories', hit.row, (t.optIdx >= 0 ? t.optIdx : 3) + 1, String(color).toLowerCase());
    return { success: true };
  });
}

function getCategoryColorMap_() {
  const m = {};
  categoryList_().forEach(c => { if (c.color && c.type === 'Expense') m[c.name] = c.color; });
  return m;
}
/* ===== EKSPOR ===== */
const __API__ = {addAccount,addAsset,addBill,addCategory,addDebt,addGoal,addInvestment,addMarketWatch,addRecurringIncome,addTransaction,askFuluzAI,autoResetBills,autoResetRecurringIncomes,clearCaches,clearChatHistory,clearNotifications,convertCurrency,deleteAccount,deleteAsset,deleteBill,deleteChatHistoryItem,deleteDebt,deleteFuluzAiKey,deleteGoal,deleteInvestment,deleteMarketWatch,deleteRecurringIncome,deleteTransaction,deleteTransactionGroup,deleteTransactionsBulk,diagnoseMarket,disableAutoPayTrigger,exportAllData,fuluzChat,generateFinancialPrediction,generateId,getAccounts,getActiveGoals,getAdvancedAnalytics,getAiAnalysisInfo,getAiAnalysisText,getAllBills,getAllRecurringIncomes,getAllTransactions,getAnalysisReport,getAnalyticsData,getApiKeys,getAppLanguage,getAppTheme,getAssets,getBillingCycle,getBudgets,getCalendarEvents,getCategories,getCategoriesWithColors,getChatHistory,getConverterCurrencyList,getCurrencyCode,getCutoffDate,getDailyTransactionTotals,getDashboardData,getDashboardMonth,getDebtSummary,getDebts,getDetailedReport,getEmergencyFundData,getEmergencyFundExpenseMode,getEmergencyFundManualExpense,getEmergencyFundTargetMonths,getFinancialFreedomData,getFinancialFreedomLevelData,getFinancialFreedomTarget,getFuluzAiKey,getGoalPhotos,getHealthScoreDetail,getHealthScoreHistory,getInitialBundle,getInvestmentHistory,getInvestments,getLiquidInvestmentTypes,getMarketWatchlist,getNetWorthHistory,getNotifications,getPagesBundle,getSafeToSpend,getSetting,getTransactionGroupInfo,getTransactionNotesSuggestions,getUpcomingBills,getUpcomingIncomes,getUserName,getYearInReview,isAutoPayTriggerActive,markBillAsPaid,markIncomeAsReceived,markNotificationsRead,migrateDataFromOldVersion,parseQuickEntry,payAutoBill,payDebt,processAutoPayBills,recalculateAssetValue,reconcileAccountBalance,recordDailySnapshots,refreshMarketPrices,renameAccount,resetDatabaseForProduction,restoreFromBackup,saveAppLanguage,saveAppTheme,saveBudget,saveCurrencyCode,saveCutoffDate,saveEmergencyFundExpenseMode,saveEmergencyFundManualExpense,saveEmergencyFundTargetMonths,saveFinancialFreedomPurpose,saveFinancialFreedomTarget,saveFuluzAiKey,saveGoal,saveLiquidInvestmentTypes,saveNotificationPrefs,saveQuickEntries,saveSplitTransaction,saveUserName,scanReceipt,sellInvestment,setAccountCardInfo,setAccountLogo,setPrimaryAccount,setupAutoPayTrigger,setupDatabase,toggleAccountEmergencyFund,toggleAccountExcludeNetWorth,toggleAccountLinkedToInvestment,toggleAssetIntegration,toggleBudgetActive,toggleInvestmentIntegration,undoQuickEntries,updateAccountBalance,updateAssetValue,updateCategoryColor,updateGoalAmount,updateInvestmentDetails,updateInvestmentFull,updateInvestmentValue,updateSetting,updateTransaction};
window.AlfBackend = {
  names: Object.keys(__API__),
  reset() { try { clearCaches(); MEMO_.cutoff = 0; MEMO_.ss = null; } catch (e) {} },
  call(name, args) { resetMemo_(); const f = __API__[name]; if (!f) throw new Error('Fungsi tidak dikenal: ' + name); return f.apply(null, args); }
};
})();
