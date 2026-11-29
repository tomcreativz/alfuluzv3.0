/* Alfuluz Pro -- lapisan Appwrite: login, salinan data di memori, antrean simpan, anggota & peran. */
(function () {
  'use strict';
  var cfg = window.ALF_CONFIG || {};
  var COLLS = ['transactions', 'accounts', 'categories', 'goals', 'bills', 'investments', 'debts', 'recurring_incomes',
    'assets', 'watchlist', 'budgets', 'household_settings', 'health_history', 'networth_history', 'props', 'user_props'];
  var USER_COLL = 'user_props';
  var SDK_URLS = ['https://cdn.jsdelivr.net/npm/appwrite@16.0.2/dist/iife/sdk.js', 'https://unpkg.com/appwrite@16.0.2/dist/iife/sdk.js', 'https://cdn.jsdelivr.net/npm/appwrite@16.0.2'];
  var MAX_DATA = 99000;

  var S = window.AlfStore = {
    rowsMap: {}, nextPos: {}, queue: new Map(), canWrite: false, isManager: false, user: null, members: [],
    loadedAt: 0, flushing: false, timer: null, account: null, databases: null, teams: null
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
  async function persist(row, coll) {
    var db = cfg.databaseId, A = window.Appwrite;
    if (row.del) { if (row.id) { try { await S.databases.deleteDocument(db, coll, row.id); } catch (e) { if (e.code !== 404) throw e; } row.id = null; } return; }
    if (blank(row.cells)) { if (row.id) { var old = row.id; row.id = null; try { await S.databases.deleteDocument(db, coll, old); } catch (e) { if (e.code !== 404) { row.id = old; throw e; } } } return; }
    var data = encode(row.cells);
    if (data.length > MAX_DATA) throw new Error('Data satu baris terlalu besar (' + data.length + ' karakter). Kecilkan gambar.');
    var payload = { pos: row.pos, data: data };
    if (row.id) {
      try { await S.databases.updateDocument(db, coll, row.id, payload); return; }
      catch (e) { if (e.code !== 404) throw e; row.id = null; }
    }
    payload.createdBy = S.user.$id;
    var perms;
    if (coll === USER_COLL) { var u = A.Role.user(S.user.$id); perms = [A.Permission.read(u), A.Permission.update(u), A.Permission.delete(u)]; }
    var d = await S.databases.createDocument(db, coll, A.ID.unique(), payload, perms);
    row.id = d.$id;
  }
  async function flush() {
    if (S.flushing || !S.queue.size) return;
    S.flushing = true; setStatus('saving');
    try {
      while (S.queue.size) {
        var batch = Array.from(S.queue.entries()).slice(0, 4);
        batch.forEach(function (b) { S.queue.delete(b[0]); });
        var res = await Promise.all(batch.map(function (b) { return persist(b[0], b[1]).then(function () { return null; }, function (e) { return { row: b[0], coll: b[1], e: e }; }); }));
        var failed = res.filter(Boolean);
        if (failed.length) { failed.forEach(function (f) { S.queue.set(f.row, f.coll); }); throw failed[0].e; }
      }
      S.flushing = false; setStatus('saved');
    } catch (e) { S.flushing = false; setStatus('error', e); schedule(5000); }
  }
  window.addEventListener('beforeunload', function (e) { if (S.pending()) { e.preventDefault(); e.returnValue = ''; } });

  /* ---------- muat data ---------- */
  // Satu halaman data; bila kena batas permintaan (429) ditunggu sebentar lalu diulang.
  async function listPage(coll, queries) {
    for (var attempt = 0; ; attempt++) {
      try { return await S.databases.listDocuments(cfg.databaseId, coll, queries); }
      catch (e) {
        if (e && e.code === 429 && attempt < 3) { await new Promise(function (r) { setTimeout(r, 800 * (attempt + 1)); }); continue; }
        throw e;
      }
    }
  }
  // Halaman pertama dulu (memberi tahu total), sisanya diambil bersamaan -- bukan satu per satu.
  async function listAll(coll) {
    var Q = window.Appwrite.Query, PAGE = 100;
    var first = await listPage(coll, [Q.limit(PAGE)]);
    var out = first.documents.slice();
    var total = typeof first.total === 'number' ? first.total : out.length;
    if (first.documents.length < PAGE || total <= PAGE) return out;
    var jobs = [];
    for (var off = PAGE; off < total; off += PAGE) jobs.push(listPage(coll, [Q.limit(PAGE), Q.offset(off)]));
    (await Promise.all(jobs)).forEach(function (r) { out.push.apply(out, r.documents); });
    return out;
  }
  S.reload = async function () {
    var lists = await Promise.all(COLLS.map(function (c) {
      return listAll(c).catch(function (e) { e.coll = c; throw e; });
    }));
    COLLS.forEach(function (c, i) {
      var docs = lists[i].sort(function (a, b) { return (a.pos || 0) - (b.pos || 0); });
      S.rowsMap[c] = docs.map(function (d) { return { id: d.$id, cells: decode(d.data), pos: d.pos || 0 }; });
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
    return ['endpoint', 'projectId', 'databaseId', 'teamId'].every(function (k) { return cfg[k] && String(cfg[k]).indexOf('<') === -1; });
  }
  function loadScript(url) { return new Promise(function (res, rej) { var s = document.createElement('script'); s.src = url; s.onload = res; s.onerror = rej; document.head.appendChild(s); }); }
  async function ensureSdk() {
    for (var i = 0; i < SDK_URLS.length && !window.Appwrite; i++) { try { await loadScript(SDK_URLS[i]); } catch (e) { /* coba URL berikutnya */ } }
    if (!window.Appwrite) throw new Error('SDK Appwrite gagal dimuat dari CDN. Periksa koneksi internet.');
  }
  function clearStale() { try { Object.keys(localStorage).filter(function (k) { return k.indexOf('alfBundle:') === 0; }).forEach(function (k) { localStorage.removeItem(k); }); } catch (e) {} }

  S.logout = async function () {
    try { await S.account.deleteSession('current'); } catch (e) {}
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

  /* ---------- anggota & peran ---------- */
  function isMgr(m) { return m.roles.indexOf('pengelola') !== -1 || m.roles.indexOf('owner') !== -1; }
  async function loadMembers() {
    var r = await S.teams.listMemberships(cfg.teamId); S.members = r.memberships || []; return S.members;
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
      '<div style="font-size:12px;color:#6b7280;margin-top:10px">' + (S.isManager ? 'Pengelola dapat mengubah data. Pemantau hanya melihat. Harus selalu ada minimal satu Pengelola.' : 'Hanya Pengelola yang dapat mengubah peran.') + '</div>' +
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
          await S.teams.updateMembership(cfg.teamId, x.$id, mgr ? ['pemantau'] : ['owner', 'pengelola']);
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
    if (!me) throw new Error('Akun ini belum menjadi anggota rumah tangga. Minta Pengelola menambahkan Anda ke Team.');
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
  /* Persiapan awal: berjalan begitu berkas ini dimuat, paralel dengan pemuatan halaman -- tidak menunggu halaman selesai.
     Urutan lama (satu per satu): halaman -> SDK -> sesi -> anggota -> data. Sekarang SDK, sesi, anggota, dan data berjalan lebih awal dan bersamaan. */
  function earlyBoot() {
    if (!configured()) return null;
    try { var l = document.createElement('link'); l.rel = 'preconnect'; l.href = new URL(cfg.endpoint).origin; l.crossOrigin = ''; document.head.appendChild(l); } catch (e) {}
    return (async function () {
      await ensureSdk();
      var A = window.Appwrite, client = new A.Client().setEndpoint(cfg.endpoint).setProject(cfg.projectId);
      S.account = new A.Account(client); S.databases = new A.Databases(client); S.teams = new A.Teams(client);
      try { S.user = await S.account.get(); } catch (e) { S.user = null; }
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
          showOverlay('<div style="font-size:18px;font-weight:700">Konfigurasi belum diisi</div><p style="font-size:13px;color:#4b5563;line-height:1.5">Buka berkas <code>config.js</code> di repositori ini lalu isi <b>endpoint</b>, <b>projectId</b>, dan <b>teamId</b> dari proyek Appwrite Anda (lihat SETUP_APPWRITE.md).</p>');
          return;
        }
        try {
          await bootP;   // SDK, klien Appwrite, sesi, dan pemuatan data sudah dimulai lebih awal (lihat earlyBoot)
          var finish = function () { return afterLogin(resolve).catch(function (e) { fail(e); }); };
          function fail(e) {
            var c = e && e.coll ? ' (koleksi "' + e.coll + '" belum dibuat)' : '';
            showOverlay('<div style="font-size:16px;font-weight:700">Tidak bisa memuat data</div><p style="font-size:13px;color:#4b5563">' + esc((e && e.message) || e) + esc(c) + '</p><button id="alf-r" style="' + BTN + '">Coba lagi</button><button id="alf-o" style="' + BTN + ';background:#6b7280">Keluar</button>')
              .querySelector('#alf-r').onclick = function () { location.reload(); };
            overlay.querySelector('#alf-o').onclick = S.logout;
          }
          if (S.user) return finish();
          loginForm(async function (email, pw) {
            await (S.account.createEmailPasswordSession || S.account.createEmailSession).call(S.account, email, pw);
            S.user = await S.account.get(); await finish();
          });
        } catch (e) { showOverlay('<div style="font-size:16px;font-weight:700">Gagal memulai</div><p style="font-size:13px;color:#4b5563">' + esc(e.message || e) + '</p>'); }
      })();
    });
  };
})();
