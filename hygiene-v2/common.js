/**
 * 衛生チェック v2 — 共通部品（common.js）
 * 端末保存・日付・通信・本人確認（セッション優先、切れたら LIFF の IDトークン）。
 * LIFF SDK は必要になったときだけ読み込む（セッションが生きていれば読み込まない＝速い）。
 */
(function () {
  'use strict';
  var C = window.HYG_CONFIG;
  var H = window.HYG = { state: { shopKey: null } };

  // ---------- 端末保存（使えない環境でも落ちないように） ----------
  H.ls = {
    get: function (k) { try { var v = localStorage.getItem(k); return v ? JSON.parse(v) : null; } catch (e) { return null; } },
    set: function (k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* 容量超過などは無視 */ } },
    del: function (k) { try { localStorage.removeItem(k); } catch (e) { /* noop */ } }
  };

  H.esc = function (s) {
    return String(s === null || s === undefined ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  };

  // ---------- 日付（yyyy-MM-dd 文字列で扱う） ----------
  H.today = function () { return new Date(Date.now() + C.TZ_OFFSET_MIN * 60000).toISOString().slice(0, 10); };
  H.addDays = function (d, n) { var t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); };
  H.addMonths = function (ym, n) {
    var y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7)) - 1 + n;
    return new Date(Date.UTC(y, m, 1)).toISOString().slice(0, 7);
  };
  H.wd = function (d) { return '日月火水木金土'.charAt(new Date(d + 'T00:00:00Z').getUTCDay()); };
  H.fmtMD = function (d) { return Number(d.slice(5, 7)) + '/' + Number(d.slice(8, 10)) + '(' + H.wd(d) + ')'; };
  H.fmtYm = function (ym) { return ym.slice(0, 4) + '年' + Number(ym.slice(5, 7)) + '月'; };
  H.validDate = function (s) { return /^\d{4}-\d{2}-\d{2}$/.test(s || ''); };
  H.validYm = function (s) { return /^\d{4}-\d{2}$/.test(s || ''); };
  H.daysBetween = function (a, b) { return Math.round((Date.parse(b + 'T00:00:00Z') - Date.parse(a + 'T00:00:00Z')) / 864e5); };

  H.rangeText = function (t) {
    var hasMin = t.min !== '' && t.min !== null && t.min !== undefined;
    var hasMax = t.max !== '' && t.max !== null && t.max !== undefined;
    if (hasMin && hasMax) return t.min + '〜' + t.max + '℃';
    if (hasMax) return t.max + '℃以下';
    if (hasMin) return t.min + '℃以上';
    return '基準未設定';
  };
  H.isOut = function (v, min, max) {
    if (v === '' || v === null || v === undefined) return false;
    v = Number(v);
    return (min !== '' && min !== null && min !== undefined && v < min) || (max !== '' && max !== null && max !== undefined && v > max);
  };

  // ---------- 店舗キー（ShopConfig方式：?shop= → sessionStorage → バトン） ----------
  // 【現場合わせ 2026-12-28】入口キーは ShopConfig と同じ tenchoShopKeyV1（M10001 または M10001-S001）。
  // GAS の SHOP_KEY に合わせて M10001-S001 形式へ正規化する。店舗未指定ならバトンの storeId、それもなければ S001。
  H.baton = function () {
    try { var raw = sessionStorage.getItem(C.BATON_KEY); return raw ? JSON.parse(raw) : null; } catch (e) { return null; }
  };
  H.shopKey = function () {
    var raw = null;
    var m = location.search.match(/[?&]shop=([^&]+)/);
    if (m) raw = decodeURIComponent(m[1]);
    if (!raw) { try { raw = sessionStorage.getItem('tenchoShopKeyV1'); } catch (e) { /* noop */ } }
    if (!raw) raw = H.ls.get('hyg:lastShop');
    var mm = /^(M\d+)(?:-(S\d+))?$/.exec(String(raw || ''));
    var op = mm ? mm[1] : 'M10001';
    var store = mm && mm[2] ? mm[2] : null;
    if (!store) {
      var b = H.baton();
      if (b && b[C.BATON_SHOP_FIELD]) store = String(b[C.BATON_SHOP_FIELD]);
    }
    if (!store) store = 'S001';
    try { sessionStorage.setItem('tenchoShopKeyV1', op + '-' + store); } catch (e) { /* noop */ }
    return op + '-' + store;
  };

  // ---------- APIのURL（shops.json を引き、端末に覚える） ----------
  H.apiUrl = function (shopKey) {
    if (C.API_URL_OVERRIDE) return Promise.resolve(C.API_URL_OVERRIDE);
    var key = 'hyg:api:' + shopKey, c = H.ls.get(key);
    var fetchIt = function () {
      return fetch(C.SHOPS_JSON_URL, { cache: 'no-cache' }).then(function (r) { return r.json(); }).then(function (j) {
        var url = C.resolveApiUrl(j, shopKey, C.API_APP_KEY);
        if (!url) throw Object.assign(new Error('この店舗の衛生チェックが見つかりません（' + shopKey + '）'), { code: 'NO_API' });
        H.ls.set(key, { url: url, at: Date.now() });
        return url;
      });
    };
    if (c && c.url) {
      if (Date.now() - c.at > C.SHOPS_CACHE_MS) fetchIt().catch(function () { /* 裏で更新。失敗は無視 */ });
      return Promise.resolve(c.url);
    }
    return fetchIt();
  };

  // ---------- LIFF（必要なときだけ） ----------
  var liffP = null;
  H.inLine = function () { return /Line\//i.test(navigator.userAgent); };
  H.liff = function () {
    if (!liffP) {
      liffP = new Promise(function (resolve, reject) {
        if (!C.LIFF_ID) { reject(new Error('LIFF_ID が未設定です')); return; }
        var go = function () { window.liff.init({ liffId: C.LIFF_ID }).then(function () { resolve(window.liff); }, reject); };
        if (window.liff) { go(); return; }
        var s = document.createElement('script');
        s.src = C.LIFF_SDK;
        s.onload = go;
        s.onerror = function () { reject(new Error('LINEの部品を読み込めませんでした')); };
        document.head.appendChild(s);
      });
      liffP.catch(function () { liffP = null; });
    }
    return liffP;
  };
  H.idToken = function (relogin) {
    return H.liff().then(function (l) {
      if (!l.isLoggedIn() || relogin) {
        if (relogin && l.isLoggedIn()) l.logout();
        l.login({ redirectUri: location.href });
        return new Promise(function () { /* 画面遷移するので解決しない */ });
      }
      var t = l.getIDToken();
      if (!t) throw new Error('LINEの本人確認ができませんでした');
      return t;
    });
  };

  // ---------- セッション（GASが署名した短期の通行証） ----------
  var sessKey = function (shop) { return 'hyg:sess:' + shop; };
  H.getSession = function (shop) {
    var s = H.ls.get(sessKey(shop));
    if (!s || !s.token) return null;
    if (s.exp * 1000 - Date.now() < C.SESSION_MARGIN_SEC * 1000) return null;
    return s;
  };
  H.saveSession = function (shop, tok) {
    try {
      var b = tok.split('.')[0].replace(/-/g, '+').replace(/_/g, '/');
      b += '==='.slice((b.length + 3) % 4);
      var p = JSON.parse(atob(b));
      H.ls.set(sessKey(shop), { token: tok, exp: p.exp });
    } catch (e) { /* noop */ }
  };
  H.clearSession = function (shop) { H.ls.del(sessKey(shop)); };

  // ---------- 通信 ----------
  H.post = function (url, obj, timeout) {
    var ctl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    var tm = setTimeout(function () { if (ctl) ctl.abort(); }, timeout);
    // Content-Type を付けない＝単純リクエスト（プリフライトなし）
    return fetch(url, { method: 'POST', body: JSON.stringify(obj), redirect: 'follow', signal: ctl ? ctl.signal : undefined })
      .then(function (r) {
        if (!r.ok) throw Object.assign(new Error('通信に失敗しました（' + r.status + '）'), { code: 'NETWORK' });
        return r.json().catch(function () { throw Object.assign(new Error('サーバーの応答を読めませんでした'), { code: 'SERVER' }); });
      }, function (e) {
        if (e && e.name === 'AbortError') throw Object.assign(new Error('通信がタイムアウトしました'), { code: 'TIMEOUT' });
        throw Object.assign(new Error('通信できませんでした'), { code: 'NETWORK' });
      })
      .finally(function () { clearTimeout(tm); });
  };

  /** 本人確認つきのAPI呼び出し。opt.read=true なら通信失敗時に自動で再試行 */
  H.call = function (action, data, opt) {
    opt = opt || {};
    var shop = H.state.shopKey, relogin = false, usedIdToken = false, attempt = 0;
    return H.apiUrl(shop).then(function (url) {
      var once = function () {
        attempt++;
        if (attempt > 4) return Promise.reject(Object.assign(new Error('本人確認に失敗しました。ポータルから開き直してください'), { code: 'AUTH' }));
        var s = usedIdToken ? null : H.getSession(shop);
        var authP = s ? Promise.resolve({ session: s.token })
          : H.idToken(relogin).then(function (t) { usedIdToken = true; return { idToken: t }; });
        return authP.then(function (auth) {
          var body = Object.assign({ action: action, shopKey: shop }, auth, data || {});
          return H.post(url, body, C.TIMEOUT_MS).then(function (res) {
            if (res.session) H.saveSession(shop, res.session);
            if (res.ok) return res.data;
            if (res.error === 'SESSION_EXPIRED') {
              H.clearSession(shop);
              if (auth.idToken) relogin = true;  // IDトークン自体が古い → LINEに取り直させる
              return once();
            }
            throw Object.assign(new Error(res.message || res.error), { code: res.error });
          }, function (e) {
            if (opt.read && attempt <= C.READ_RETRY) return once();
            throw e;
          });
        });
      };
      return once();
    });
  };
})();
