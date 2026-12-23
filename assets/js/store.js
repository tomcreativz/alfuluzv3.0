/* Alfuluz Pro -- lapisan Supabase: login, salinan data di memori, antrean simpan, anggota & peran.
   Semua "koleksi" disimpan di satu tabel public.app_rows (kolom coll, pos, data); peran ada di public.members.
   Izin dijaga oleh Row Level Security di database (lihat supabase/schema.sql), bukan oleh tampilan. */
(function () {
  'use strict';
  var cfg = window.ALF_CONFIG || {};
  var COLLS = ['transactions', 'accounts', 'categories', 'goals', 'bills', 'investments', 'debts', 'recurring_incomes',
    'assets', 'watchlist', 'budgets', 'household_settings', 'health_history', 'networth_history', 'props', 'user_props'];
  var USER_COLL = 'user_props';
  var TABLE = 'app_rows';
  var SDK_URLS = ['https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2/dist/umd/supabase.js', 'https://unpkg.com/@supabase/supabase-js@2/dist/umd/supabase.js'];
  var MAX_DATA = 99000;     // batas karakter satu baris (sama seperti versi lama)
  var PAGE = 500;           // dokumen per permintaan saat memuat (batas server 1000)
  var WRITE_CHUNK = 100;    // baris per permintaan saat menulis banyak sekaligus

  var S = window.AlfStore = {
    rowsMap: {}, nextPos: {}, queue: new Map(), canWrite: false, isManager: false, user: null, members: [],
    loadedAt: 0, flushing: false, timer: null, sb: null
  };

  /* ---------- baris & enkode ---------- */
  function blank(cells) { for (var i = 0; i < cells.length; i++) { var v = cells[i]; if (v !== '' && v !== null && v !== undefined) return false; } return true; }
  function encode(cells) {
    var c = cells.slice(); while (c.length && (c[c.length - 1] === '' || c[c.length - 1] == null)) c.pop();
    return JSON.stringify(c, function (k, v) { var raw = this[k]; if (raw instanceof Date) return isNaN(raw.getTime()) ? '' : { __d: raw.getTime() }; return v; });
  }
  function decode(s) {
    try { return JSON.parse(s, function (k, v) { return v && typeof v === 'object' && typeof v.__d === 'number' ? new Date(v.__d) : v; }); } catch (e) { return []; }
  }
  function uuid() {
    var c = window.crypto;
    if (c && c.randomUUID) return c.randomUUID();
    var b = new Uint8Array(16); c.getRandomValues(b); b[6] = (b[6] & 15) | 64; b[8] = (b[8] & 63) | 128;
    var h = Array.prototype.map.call(b, function (x) { return (x + 256).toString(16).slice(1); }).join('');
    return h.slice(0, 8) + '-' + h.slice(8, 12) + '-' + h.slice(12, 16) + '-' + h.slice(16, 20) + '-' + h.slice(20);
  }
  /* Galat Supabase berupa objek biasa; jadikan Error dengan pesan yang jelas. */
  function toErr(e) {
    if (e instanceof Error) return e;
    var m = (e && e.message) || String(e), code = e && e.code;
    if (code === '42501' || /row-level security/i.test(m)) m = 'Akun Pemantau hanya dapat melihat data (ditolak oleh izin database).';
    var x = new Error(m); x.code = code; x.status = e && e.status; return x;
  }
  S.rows = function (coll) { return coll ? (S.rowsMap[coll] || (S.rowsMap[coll] = [])) : []; };
  S.newRow = function (coll) { return { id: null, cells: [], pos: coll ? (S.nextPos[coll] = (S.nextPos[coll] || 0) + 1) : 0 }; };
  S.touch = function (coll, row) { if (!coll || !S.canWrite) return; S.queue.set(row, coll); schedule(); };
  S.remove = function (coll, row) { if (!coll || !S.canWrite) return; row.del = true; S.queue.set(row, coll); schedule(); };
  S.pending = function () { return S.queue.size + (S.flushing ? 1 : 0); };

  /* ---------- status simpan ---------- */
  var pill;
  function setStatus(kind, err) {
    if (!pill) {
      pill = document.createElement('div');
      pill.style.cssText = 'position:fixed;left:12px;bottom:12px;z-index:2147483100;font:600 12px/1 system-ui,sans-serif;padding:8px 12px;border-radius:999px;color:#fff;display:none;cursor:default;box-shadow:0 2px 8px rgba(0,0,0,.25)';
      document.body.appendChild(pill);
    }
    clearTimeout(pill._t);
    if (kind === 'saving') { pill.style.background = '#6b7280'; pill.textContent = 'Menyimpan…'; pill.style.display = 'block'; }
    else if (kind === 'saved') { pill.style.background = '#10b981'; pill.textContent = 'Tersimpan ✓'; pill.style.display = 'block'; pill._t = setTimeout(function () { pill.style.display = 'none'; }, 1800); }
    else {
      pill.style.background = '#dc2626'; pill.style.cursor = 'pointer'; pill.style.display = 'block';
      pill.textContent = 'Gagal menyimpan — mencoba lagi (klik)'; pill.onclick = function () { schedule(0); };
      try { window.showToast && window.showToast('Gagal menyimpan ke server: ' + (err && err.message || err), 'error'); } catch (e) {}
    }
  }

  /* ---------- antrean simpan ---------- */
  function schedule(ms) { clearTimeout(S.timer); S.timer = setTimeout(flush, ms == null ? 250 : ms); }
  function encodeChecked(row) {
    var data = encode(row.cells);
    if (data.length > MAX_DATA) throw new Error('Data satu baris terlalu besar (' + data.length + ' karakter). Kecilkan gambar.');
    return data;
  }
  /* Tulis banyak baris baru sekaligus. ID dibuat di sisi klien lalu di-upsert, jadi aman diulang bila balasan server hilang. */
  async function upsertMany(coll, rows) {
    for (var i = 0; i < rows.length; i += WRITE_CHUNK) {
      var part = rows.slice(i, i + WRITE_CHUNK);
      var payload = part.map(function (r) { return { id: r._nid || (r._nid = uuid()), coll: coll, pos: r.pos, data: encodeChecked(r) }; });
      var res = await S.sb.from(TABLE).upsert(payload, { onConflict: 'id' });
      if (res.error) throw toErr(res.error);
      part.forEach(function (r) { r.id = r._nid; });
    }
  }
  async function deleteMany(rows) {
    for (var i = 0; i < rows.length; i += WRITE_CHUNK) {
      var part = rows.slice(i, i + WRITE_CHUNK);
      var res = await S.sb.from(TABLE).delete().in('id', part.map(function (r) { return r.id; }));
      if (res.error) throw toErr(res.error);
      part.forEach(function (r) { r.id = null; r._nid = null; });
    }
  }
  async function updateOne(coll, row) {
    var res = await S.sb.from(TABLE).update({ pos: row.pos, data: encodeChecked(row) }).eq('id', row.id).select('id');
    if (res.error) throw toErr(res.error);
    if (res.data && res.data.length) return;
    // Baris sudah tidak ada di server (dihapus dari perangkat lain): buat lagi. Untuk Pemantau, izin database yang menolak.
    row.id = null; await upsertMany(coll, [row]);
  }
  /* Proses satu gelombang antrean. Mengembalikan daftar yang gagal [{row, coll, e}]. */
  async function persistBatch(entries) {
    var failed = [], inserts = {}, deletes = [], updates = [];
    entries.forEach(function (b) {
      var row = b[0], coll = b[1];
      if (row.del || blank(row.cells)) { if (row.id) deletes.push({ row: row, coll: coll }); }
      else if (!row.id) (inserts[coll] = inserts[coll] || []).push(row);
      else updates.push({ row: row, coll: coll });
    });
    function fail(items, e) { items.forEach(function (it) { failed.push({ row: it.row, coll: it.coll, e: e }); }); }
    var jobs = [];
    Object.keys(inserts).forEach(function (coll) {
      // Baris yang bermasalah (mis. terlalu besar) gagal sendiri; baris lain di koleksi yang sama tetap tersimpan.
      var rows = inserts[coll].filter(function (r) {
        try { encodeChecked(r); return true; } catch (e) { fail([{ row: r, coll: coll }], e); return false; }
      });
      if (!rows.length) return;
      jobs.push(upsertMany(coll, rows).catch(function (e) { fail(rows.map(function (r) { return { row: r, coll: coll }; }), e); }));
    });
    if (deletes.length) jobs.push(deleteMany(deletes.map(function (d) { return d.row; })).catch(function (e) { fail(deletes, e); }));
    await Promise.all(jobs);
    for (var i = 0; i < updates.length; i += 4) {   // pembaruan: 4 paralel
      await Promise.all(updates.slice(i, i + 4).map(function (u) { return updateOne(u.coll, u.row).catch(function (e) { fail([u], e); }); }));
    }
    return failed;
  }
  async function flush() {
    if (S.flushing || !S.queue.size) return;
    S.flushing = true; setStatus('saving');
    try {
      while (S.queue.size) {
        var batch = Array.from(S.queue.entries()).slice(0, 300);
        batch.forEach(function (b) { S.queue.delete(b[0]); });
        var failed = await persistBatch(batch);
        if (failed.length) { failed.forEach(function (f) { S.queue.set(f.row, f.coll); }); throw failed[0].e; }
      }
      S.flushing = false; setStatus('saved');
    } catch (e) { S.flushing = false; setStatus('error', e); schedule(5000); }
  }
  window.addEventListener('beforeunload', function (e) { if (S.pending()) { e.preventDefault(); e.returnValue = ''; } });

  /* ---------- muat data ---------- */
  // Satu halaman data; bila kena batas permintaan (429) ditunggu sebentar lalu diulang.
  async function listPage(coll, from, to) {
    for (var attempt = 0; ; attempt++) {
      var res = await S.sb.from(TABLE).select('id,pos,data', { count: 'exact' }).eq('coll', coll)
        .order('pos', { ascending: true }).order('id', { ascending: true }).range(from, to);
      if (!res.error) return res;
      if (res.status === 429 && attempt < 3) { await new Promise(function (r) { setTimeout(r, 800 * (attempt + 1)); }); continue; }
      throw toErr(res.error);
    }
  }
  // Halaman pertama dulu (memberi tahu total), sisanya diambil bersamaan -- bukan satu per satu.
  async function listAll(coll) {
    var first = await listPage(coll, 0, PAGE - 1);
    var out = (first.data || []).slice();
    var total = typeof first.count === 'number' ? first.count : out.length;
    if (out.length < PAGE || total <= PAGE) return out;
    var jobs = [];
    for (var off = PAGE; off < total; off += PAGE) jobs.push(listPage(coll, off, off + PAGE - 1));
    (await Promise.all(jobs)).forEach(function (r) { out.push.apply(out, r.data || []); });
    return out;
  }
  S.reload = async function () {
    var lists = await Promise.all(COLLS.map(function (c) {
      return listAll(c).catch(function (e) { e.coll = c; throw e; });
    }));
    COLLS.forEach(function (c, i) {
      var docs = lists[i].sort(function (a, b) { return (a.pos || 0) - (b.pos || 0); });
      S.rowsMap[c] = docs.map(function (d) { return { id: d.id, cells: decode(d.data), pos: d.pos || 0 }; });
      S.nextPos[c] = docs.length ? Math.max.apply(null, docs.map(function (d) { return d.pos || 0; })) : 0;
    });
    S.loadedAt = Date.now();
  };

  /* ---------- UI dasar ---------- */
  function el(tag, css, html) { var e = document.createElement(tag); if (css) e.style.cssText = css; if (html != null) e.innerHTML = html; return e; }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  var overlay;
  function showOverlay(inner) {
    if (!overlay) {
      overlay = el('div', 'position:fixed;inset:0;z-index:2147483600;background:#f3f4f6;display:flex;align-items:center;justify-content:center;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;padding:16px;overflow:auto');
      document.body.appendChild(overlay);
    }
    overlay.innerHTML = '<div style="background:#fff;color:#111827;max-width:380px;width:100%;border-radius:16px;padding:24px;box-shadow:0 10px 30px rgba(0,0,0,.12)">' + inner + '</div>';
    overlay.style.display = 'flex'; return overlay;
  }
  function hideOverlay() { if (overlay) overlay.style.display = 'none'; }
  var BTN = 'width:100%;background:#10b981;color:#fff;border:0;border-radius:12px;padding:12px;font-weight:600;font-size:14px;cursor:pointer;margin-top:10px';
  var INP = 'width:100%;box-sizing:border-box;border:1px solid #d1d5db;border-radius:10px;padding:11px;font-size:14px;margin-top:8px';

  function configured() {
    return ['supabaseUrl', 'supabaseAnonKey'].every(function (k) { return cfg[k] && String(cfg[k]).indexOf('<') === -1; });
  }
  function loadScript(url) { return new Promise(function (res, rej) { var s = document.createElement('script'); s.src = url; s.onload = res; s.onerror = rej; document.head.appendChild(s); }); }
  async function ensureSdk() {
    for (var i = 0; i < SDK_URLS.length && !(window.supabase && window.supabase.createClient); i++) { try { await loadScript(SDK_URLS[i]); } catch (e) { /* coba URL berikutnya */ } }
    if (!(window.supabase && window.supabase.createClient)) throw new Error('SDK Supabase gagal dimuat dari CDN. Periksa koneksi internet.');
  }
  function clearStale() { try { Object.keys(localStorage).filter(function (k) { return k.indexOf('alfBundle:') === 0; }).forEach(function (k) { localStorage.removeItem(k); }); } catch (e) {} }

  S.logout = async function () {
    try { await S.sb.auth.signOut(); } catch (e) {}
    clearStale(); try { localStorage.removeItem('alf_last_uid'); } catch (e) {}
    location.reload();
  };

  function loginForm(onSubmit, msg) {
    var o = showOverlay('<div style="font-size:22px;font-weight:700;margin-bottom:4px">Alfuluz Pro</div><div style="font-size:13px;color:#6b7280">Masuk dengan akun rumah tangga Anda.</div>' +
      '<input id="alf-em" type="email" autocomplete="username" placeholder="Email" style="' + INP + '"><input id="alf-pw" type="password" autocomplete="current-password" placeholder="Kata sandi" style="' + INP + '">' +
      '<div id="alf-err" style="color:#dc2626;font-size:13px;margin-top:8px;min-height:16px">' + esc(msg || '') + '</div><button id="alf-go" style="' + BTN + '">Masuk</button>');
    var go = o.querySelector('#alf-go'), err = o.querySelector('#alf-err');
    function submit() {
      go.disabled = true; go.textContent = 'Memeriksa…'; err.textContent = '';
      onSubmit(o.querySelector('#alf-em').value.trim(), o.querySelector('#alf-pw').value).catch(function (e) {
        go.disabled = false; go.textContent = 'Masuk'; err.textContent = (e && e.message) || 'Gagal masuk.';
      });
    }
    go.onclick = submit; o.querySelector('#alf-pw').onkeydown = function (e) { if (e.key === 'Enter') submit(); };
  }
  function loginMessage(e) {
    var m = (e && e.message) || '';
    if (/invalid login credentials/i.test(m)) return 'Email atau kata sandi salah.';
    if (/email not confirmed/i.test(m)) return 'Email belum dikonfirmasi. Di Supabase: Authentication > Users, buat akun dengan "Auto Confirm User".';
    return m || 'Gagal masuk.';
  }

  /* ---------- anggota & peran ---------- */
  function isMgr(m) { return m.roles.indexOf('pengelola') !== -1 || m.roles.indexOf('owner') !== -1; }
  async function loadMembers() {
    var res = await S.sb.from('members').select('user_id,email,name,role').order('created_at', { ascending: true });
    if (res.error) throw toErr(res.error);
    S.members = (res.data || []).map(function (m) {
      return { userId: m.user_id, userName: m.name || m.email, userEmail: m.email, roles: [m.role] };
    });
    return S.members;
  }
  async function membersModal() {
    var m = await loadMembers();
    var box = el('div', 'position:fixed;inset:0;z-index:2147483200;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;padding:16px;font-family:system-ui,sans-serif');
    var managers = m.filter(isMgr).length;
    var rows = m.map(function (x, i) {
      var mgr = isMgr(x), me = x.userId === S.user.$id;
      var btn = S.isManager ? '<button data-i="' + i + '" style="border:1px solid #d1d5db;background:#fff;border-radius:8px;padding:6px 10px;font-size:12px;cursor:pointer">' + (mgr ? 'Jadikan Pemantau' : 'Jadikan Pengelola') + '</button>' : '';
      return '<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;padding:10px 0;border-bottom:1px solid #e5e7eb"><div><div style="font-weight:600;font-size:14px">' + esc(x.userName || x.userEmail) + (me ? ' (Anda)' : '') + '</div><div style="font-size:12px;color:#6b7280">' + esc(x.userEmail) + ' · ' + (mgr ? 'Pengelola' : 'Pemantau') + '</div></div>' + btn + '</div>';
    }).join('');
    box.innerHTML = '<div style="background:#fff;color:#111827;border-radius:16px;padding:20px;max-width:440px;width:100%"><div style="display:flex;justify-content:space-between;align-items:center"><b style="font-size:16px">Anggota rumah tangga</b><button id="alf-x" style="border:0;background:none;font-size:20px;cursor:pointer">×</button></div>' + rows +
      '<div style="font-size:12px;color:#6b7280;margin-top:10px">' + (S.isManager ? 'Pengelola dapat mengubah data. Pemantau hanya melihat. Harus selalu ada minimal satu Pengelola. Akun baru dibuat di Supabase (Authentication &gt; Users).' : 'Hanya Pengelola yang dapat mengubah peran.') + '</div>' +
      '<button id="alf-out" style="' + BTN + ';background:#6b7280">Keluar dari akun ini</button></div>';
    document.body.appendChild(box);
    box.querySelector('#alf-x').onclick = function () { box.remove(); };
    box.querySelector('#alf-out').onclick = S.logout;
    box.querySelectorAll('button[data-i]').forEach(function (b) {
      b.onclick = async function () {
        var x = m[+b.getAttribute('data-i')], mgr = isMgr(x);
        if (mgr && managers <= 1) { alert('Tidak bisa: harus ada minimal satu Pengelola.'); return; }
        if (mgr && x.userId === S.user.$id && !confirm('Anda akan menurunkan diri sendiri menjadi Pemantau dan tidak bisa mengubah data lagi. Lanjutkan?')) return;
        b.disabled = true;
        try {
          var res = await S.sb.from('members').update({ role: mgr ? 'pemantau' : 'pengelola' }).eq('user_id', x.userId).select('user_id');
          if (res.error) throw toErr(res.error);
          if (!res.data || !res.data.length) throw new Error('Perubahan ditolak oleh izin database.');
          if (x.userId === S.user.$id) location.reload(); else { box.remove(); membersModal(); }
        } catch (e) { b.disabled = false; alert('Gagal mengubah peran: ' + (e.message || e)); }
      };
    });
  }

  /* Tombol/menu yang mengubah data disembunyikan untuk Pemantau (server tetap menolak penulisan walau tombolnya lolos). */
  var RO_HIDE = ['showAddAccountForm', 'showAddAssetForm', 'showAddBillForm', 'showAddDebtForm', 'showAddIncomeScheduleForm', 'showAddInvestmentForm',
    'openBudgetModal', 'openEfSettingsModal', 'openFiTargetModal', 'openGoalEditor', 'promptSellInvestment', 'promptUpdateInvestment',
    'payBill', 'payDebtPrompt', 'receiveIncomePrompt', 'promptUpdateGoal', 'promptDecreaseGoal', 'promptUpdateAssetValue', 'applyAutoAssetValue',
    'confirmDeleteAsset', 'confirmDeleteBill', 'confirmDeleteDebt', 'confirmDeleteGoal', 'confirmDeleteIncomeSchedule', 'confirmDeleteInvestment',
    'confirmDeleteMarketWatch', 'confirmDeleteAccount', 'confirmDeleteTrx', 'startEditTrx', 'historyDeleteSelected', 'historyDetailDelete',
    'historyDetailEdit', 'toggleHistorySelect', 'gsSave', 'gsDelete', 'toggleIntegrationState', 'toggleAssetIntegrationState',
    'onCategoryColorChange_', 'openCategoryColorsModal', 'onEfModeChange', 'saveEfManualExpense', 'saveEfTarget', 'saveLiquidTypes', 'saveSettings',
    'saveCurrencySetting', 'declareLevel5Purpose', 'disableAutoPayTriggerBtn', 'enableAutoPayTriggerBtn', 'restoreBackupFromFile',
    'submitAddAccount', 'submitAddAsset', 'submitAddBill', 'submitAddDebt', 'submitAddIncomeSchedule', 'submitAddInvestment', 'submitAddMarketWatch',
    'submitBudgetModal', 'submitEditAccount', 'submitEditInv', 'submitFiTarget', 'submitInvDetail', 'submitPayAutoBill', 'submitPayBill',
    'submitPayDebt', 'submitQuickBar', 'submitReceiveIncome', 'submitScanReview', 'submitSellInv', 'submitTransaction', 'toggleAccMenu', 'toggleBudgetMenu'];
  function readOnlyCss() {
    var sel = [];
    RO_HIDE.forEach(function (f) {
      ['onclick', 'onchange', 'onsubmit'].forEach(function (a) { sel.push('body.alf-ro [' + a + '*="' + f + '("]'); });
    });
    sel.push('body.alf-ro [onclick*="switchTab(\'transaction\')"]');
    sel.push('body.alf-ro #market-add-btn');
    return sel.join(',') + '{display:none!important}';
  }
  function injectChrome() {
    /* Dialog anggota & peran dibuka dari Menu > Pengaturan (tidak ada lagi tombol melayang). */
    window.alfOpenMembers = function () { membersModal().catch(function (e) { alert(e.message || e); }); };
    if (!S.canWrite) {
      document.body.classList.add('alf-ro');
      var st = document.createElement('style');
      st.textContent = readOnlyCss();
      document.head.appendChild(st);
      var t = el('div', 'position:fixed;top:6px;left:50%;transform:translateX(-50%);z-index:2147483100;background:#f59e0b;color:#fff;font:700 11px/1 system-ui,sans-serif;padding:6px 12px;border-radius:999px;pointer-events:none', 'MODE PEMANTAU · hanya lihat');
      document.body.appendChild(t);
    }
  }

  /* ---------- alur mulai ---------- */
  async function afterLogin(resolve) {
    // Layar muat (splash) milik halaman sudah tampil: jangan menimpanya dengan kartu putih (itu yang membuat layar berkedip).
    if (document.getElementById('alf-splash')) hideOverlay(); else showOverlay('<div style="text-align:center;font-weight:600">Memuat data…</div>');
    var pre = S.pre; S.pre = null;
    var pMembers = pre ? pre.members : loadMembers();
    var pReload = pre ? pre.reload : S.reload();   // data dimuat bersamaan dengan pengecekan anggota
    pReload.catch(function () {});
    var ms = await pMembers;
    var me = ms.filter(function (x) { return x.userId === S.user.$id; })[0];
    if (!me) throw new Error('Akun ini belum menjadi anggota rumah tangga. Jalankan supabase/schema.sql (bagian pengisian anggota) atau minta Pengelola menambahkan Anda.');
    S.isManager = isMgr(me); S.canWrite = S.isManager;
    var last = null; try { last = localStorage.getItem('alf_last_uid'); localStorage.setItem('alf_last_uid', S.user.$id); } catch (e) {}
    if (last && last !== S.user.$id) { clearStale(); location.reload(); return new Promise(function () {}); }
    await pReload;
    hideOverlay(); injectChrome(); resolve();
    document.addEventListener('visibilitychange', function () {
      if (document.hidden || S.pending() || Date.now() - S.loadedAt < 60000) return;
      S.reload().then(function () { window.AlfBackend && window.AlfBackend.reset(); window.alfInvalidate && window.alfInvalidate(); window.loadDashboardData && window.loadDashboardData(); }).catch(function () {});
    });
    document.addEventListener('click', function (ev) {
      var t = ev.target && ev.target.closest && ev.target.closest('#btn-refresh'); if (!t || S.pending()) return;
      ev.stopImmediatePropagation(); ev.preventDefault();
      S.reload().then(function () { window.AlfBackend && window.AlfBackend.reset(); window.alfInvalidate && window.alfInvalidate(); window.loadDashboardData && window.loadDashboardData(); });
    }, true);
  }
  var domReady = new Promise(function (r) { if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', r); else r(); });
  function setUser(u) { S.user = u ? { $id: u.id, email: u.email || '' } : null; }
  /* Persiapan awal: berjalan begitu berkas ini dimuat, paralel dengan pemuatan halaman -- tidak menunggu halaman selesai.
     SDK, sesi, anggota, dan data berjalan lebih awal dan bersamaan. */
  function earlyBoot() {
    if (!configured()) return null;
    try { var l = document.createElement('link'); l.rel = 'preconnect'; l.href = new URL(cfg.supabaseUrl).origin; l.crossOrigin = ''; document.head.appendChild(l); } catch (e) {}
    return (async function () {
      await ensureSdk();
      S.sb = window.supabase.createClient(cfg.supabaseUrl, cfg.supabaseAnonKey, {
        auth: { persistSession: true, autoRefreshToken: true, detectSessionInUrl: false }
      });
      var s = null;
      try { s = (await S.sb.auth.getSession()).data.session; } catch (e) { s = null; }
      setUser(s && s.user);
      if (S.user) {
        S.pre = { members: loadMembers(), reload: S.reload() };
        S.pre.members.catch(function () {}); S.pre.reload.catch(function () {});
      }
    })();
  }
  var bootP = earlyBoot(); if (bootP) bootP.catch(function () {});
  S.start = function () {
    return new Promise(function (resolve) {
      (async function () {
        await domReady;
        if (!configured()) {
          showOverlay('<div style="font-size:18px;font-weight:700">Konfigurasi belum diisi</div><p style="font-size:13px;color:#4b5563;line-height:1.5">Buka berkas <code>config.js</code> di repositori ini lalu isi <b>supabaseUrl</b> dan <b>supabaseAnonKey</b> dari proyek Supabase Anda (lihat SETUP_SUPABASE.md).</p>');
          return;
        }
        try {
          await bootP;   // SDK, klien Supabase, sesi, dan pemuatan data sudah dimulai lebih awal (lihat earlyBoot)
          var finish = function () { return afterLogin(resolve).catch(function (e) { fail(e); }); };
          function fail(e) {
            var c = e && e.coll ? ' (koleksi "' + e.coll + '")' : '';
            var hint = e && (e.code === '42P01' || /app_rows|members/.test(e.message || '')) && /does not exist|Could not find/i.test(e.message || '') ? ' Tabel belum dibuat: jalankan supabase/schema.sql di SQL Editor.' : '';
            showOverlay('<div style="font-size:16px;font-weight:700">Tidak bisa memuat data</div><p style="font-size:13px;color:#4b5563">' + esc((e && e.message) || e) + esc(c) + esc(hint) + '</p><button id="alf-r" style="' + BTN + '">Coba lagi</button><button id="alf-o" style="' + BTN + ';background:#6b7280">Keluar</button>')
              .querySelector('#alf-r').onclick = function () { location.reload(); };
            overlay.querySelector('#alf-o').onclick = S.logout;
          }
          if (S.user) return finish();
          loginForm(async function (email, pw) {
            var r = await S.sb.auth.signInWithPassword({ email: email, password: pw });
            if (r.error) throw new Error(loginMessage(r.error));
            setUser(r.data.user); await finish();
          });
        } catch (e) { showOverlay('<div style="font-size:16px;font-weight:700">Gagal memulai</div><p style="font-size:13px;color:#4b5563">' + esc(e.message || e) + '</p>'); }
      })();
    });
  };
})();
