/* Pengganti google.script.run. Dipanggil frontend persis seperti di Apps Script. */
(function () {
  'use strict';
  var READ = /^(get|is)[A-Z]/;
  // Fungsi non-baca yang tetap boleh dipakai Pemantau (hanya menyentuh pengaturan pribadi / tidak menulis data bersama).
  var VIEWER_OK = {};
  ['saveAppLanguage', 'saveAppTheme', 'saveUserName', 'saveFuluzAiKey', 'deleteFuluzAiKey', 'clearChatHistory', 'deleteChatHistoryItem',
    'markNotificationsRead', 'clearNotifications', 'saveNotificationPrefs', 'askFuluzAI', 'generateFinancialPrediction', 'scanReceipt',
    'parseQuickEntry', 'fuluzChat', 'convertCurrency', 'exportAllData', 'refreshMarketPrices'].forEach(function (n) { VIEWER_OK[n] = 1; });
  // Pekerjaan latar yang menulis data: dilewati untuk Pemantau.
  var VIEWER_SKIP = { processAutoPayBills: { success: true, processed: 0, names: [] }, recordDailySnapshots: { success: true } };

  window.AlfReady = window.AlfStore.start();
  var busy = 0;
  window.alfBusy = function () { return busy; };   // dipakai layar muat: tunggu sampai semua panggilan data selesai

  function call(name, args) {
    return window.AlfReady.then(function () {
      var S = window.AlfStore;
      if (!S.canWrite) {
        if (VIEWER_SKIP[name]) return JSON.parse(JSON.stringify(VIEWER_SKIP[name]));
        if (!READ.test(name) && !VIEWER_OK[name]) throw new Error('Akun Pemantau hanya dapat melihat data.');
      }
      var v = window.AlfBackend.call(name, args);
      // Fungsi backend boleh async (AI, kurs, harga pasar): tunggu hasilnya, baru salin.
      return Promise.resolve(v).then(function (r) { return r === undefined ? undefined : JSON.parse(JSON.stringify(r)); });
    });
  }
  function defaultFail(e) { try { console.error('Backend error:', e); } catch (x) {} }
  function builder(ok, fail, uo) {
    return new Proxy({}, {
      get: function (_, name) {
        if (name === 'withSuccessHandler') return function (f) { return builder(f, fail, uo); };
        if (name === 'withFailureHandler') return function (f) { return builder(ok, f, uo); };
        if (name === 'withUserObject') return function (o) { return builder(ok, fail, o); };
        if (typeof name !== 'string') return undefined;
        return function () {
          var args = Array.prototype.slice.call(arguments);
          busy++;
          // setTimeout: beri napas ke UI antar panggilan (eksekusi backend sinkron).
          setTimeout(function () {
            call(name, args).then(function (v) { busy--; if (ok) ok(v, uo); }, function (e) {
              busy--;
              var err = e instanceof Error ? e : new Error(String(e));
              try { (fail || defaultFail)(err, uo); } catch (x) { console.error(x); }
            });
          }, 0);
        };
      }
    });
  }
  window.google = window.google || {};
  window.google.script = { run: builder(null, null, undefined), host: { close: function () {} } };
})();
