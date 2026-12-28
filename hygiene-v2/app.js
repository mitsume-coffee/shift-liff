/**
 * 衛生チェック v2 — 画面（app.js）
 *
 * 表示の流れ: 端末の前回データで即表示 → 裏で init（1往復）→ 差し替え。
 * 保存の流れ: 画面を先に更新 → 送信待ちキュー（端末保存）→ 順に送信。電波が悪くても入力は失われない。
 * 画面: 今日のチェック（対話／リスト）・月の一覧・温度管理表・計画（閲覧／編集）・帳票
 */
(function () {
  'use strict';
  var C = window.HYG_CONFIG, H = window.HYG, S = H.state;
  Object.assign(S, {
    me: null, shop: null, settings: {}, today: H.today(), date: H.today(), day: null,
    mode: C.DEFAULT_MODE, pending: [], wizIdx: -1, ngOpen: {}, drafts: {},
    planEdit: null, targetEdit: null, reviewDraft: {}, monthFresh: {}, loading: {}
  });
  var view, deferred = false;

  var $ = function (s) { return document.querySelector(s); };
  var esc = H.esc;
  var k = function (s) { return 'hyg:' + S.shopKey + ':' + s; };

  // ================= 起動 =================
  function boot() {
    view = $('#view');
    document.title = C.MENU_NAME;
    $('#title').textContent = C.MENU_NAME;
    $('#backPortal').href = C.PORTAL_URL;
    S.shopKey = H.shopKey();
    if (!S.shopKey) {
      view.innerHTML = '<div class="card">店舗を特定できませんでした。<a href="' + esc(C.PORTAL_URL) + '">ポータル</a>から開いてください。</div>';
      return;
    }
    H.ls.set('hyg:lastShop', S.shopKey);
    S.mode = H.ls.get(k('mode')) || C.DEFAULT_MODE;
    S.pending = H.ls.get(k('pending')) || [];

    var cached = H.ls.get(k('init'));
    if (cached) applyInit(cached, true);

    view.addEventListener('click', onClick);
    view.addEventListener('change', onChange);
    view.addEventListener('input', onInput);
    view.addEventListener('focusout', function () {
      setTimeout(function () { if (deferred && !editingNow()) { deferred = false; render(false); } }, 0);
    });
    $('#banner').addEventListener('click', function (e) { if (e.target.getAttribute('data-act') === 'retry') flush(); });
    window.addEventListener('hashchange', function () { render(true); });
    window.addEventListener('online', flush);

    render(true);
    updateBanner();
    var pre = /liff\.state=/.test(location.search) ? H.liff().catch(function () {}) : Promise.resolve();
    pre.then(function () { refreshInit(); flush(); });
  }

  function refreshInit() {
    setSync('更新中…');
    return H.call('init', { date: S.date }, { read: true }).then(function (d) {
      H.ls.set(k('init'), d);
      applyInit(d, false);
      setSync('');
      render(false);
    }, function (e) { setSync(''); showError(e); });
  }

  function applyInit(d, stale) {
    S.me = stale ? null : d.me;      // 権限は最新の応答だけを信じる（古い端末データで編集ボタンを出さない）
    S.cachedMe = d.me;
    S.shop = d.shop;
    S.settings = d.settings || {};
    if (!stale) S.today = d.today;
    var printTab = document.querySelector('[data-tab="print"]');
    if (printTab) printTab.style.display = (d.me && d.me.canPrint === false) ? 'none' : '';
    if (d.day && d.day.date === S.date) {
      S.day = d.day;
      S.day._stale = !!stale;
      if (!stale) cacheDay(d.day);
      overlayPending(S.day);
    }
  }

  // ================= 画面の切り替え =================
  function parseRoute() {
    var h = location.hash.replace(/^#\/?/, ''), p = h.split('?'), q = {};
    (p[1] || '').split('&').forEach(function (kv) {
      if (!kv) return;
      var a = kv.split('=');
      q[decodeURIComponent(a[0])] = decodeURIComponent(a[1] || '');
    });
    return { name: p[0] || 'today', q: q };
  }
  function go(name, q) {
    var qs = Object.keys(q || {}).filter(function (x) { return q[x]; }).map(function (x) { return x + '=' + encodeURIComponent(q[x]); }).join('&');
    location.hash = '#/' + name + (qs ? '?' + qs : '');
  }
  function editingNow() {
    var a = document.activeElement;
    if (!a || !view.contains(a)) return false;
    return a.tagName === 'TEXTAREA' || a.tagName === 'SELECT' || (a.tagName === 'INPUT' && ['text', 'number', ''].indexOf(a.type) >= 0);
  }
  function setView(html) {
    if (editingNow()) { deferred = true; return; }
    view.innerHTML = html;
  }
  function render(force) {
    if (force && editingNow()) document.activeElement.blur();
    else if (!force && editingNow()) { deferred = true; return; }
    var r = parseRoute();
    document.querySelectorAll('#tabs a').forEach(function (a) { a.classList.toggle('on', a.getAttribute('data-tab') === r.name); });
    if (r.name === 'today') return renderToday(r.q.d);
    if (r.name === 'month' || r.name === 'temps') return renderMonth(r.q.ym, r.name);
    if (r.name === 'plan') return renderPlan();
    if (r.name === 'print') return renderPrint();
    go('today');
  }

  // ================= 今日のチェック =================
  function renderToday(d) {
    var date = H.validDate(d) ? d : S.today;
    if (date > S.today) date = S.today;
    if (S.date !== date) { S.date = date; S.wizIdx = -1; S.ngOpen = {}; S.drafts = {}; }
    if (!S.day || S.day.date !== date) {
      var c = H.ls.get(k('day:' + date));
      S.day = c || null;
      if (S.day) { S.day._stale = true; overlayPending(S.day); }
      loadDay(date);
    }
    drawToday();
  }

  function loadDay(date) {
    if (!S.me || S.loading['day:' + date]) return;  // init 前は init が当日分を返す
    S.loading['day:' + date] = true;
    H.call('day', { date: date }, { read: true }).then(function (d) {
      S.loading['day:' + date] = false;
      cacheDay(d);
      if (S.date === d.date) { S.day = d; overlayPending(S.day); if (parseRoute().name === 'today') render(false); }
    }, function (e) { S.loading['day:' + date] = false; showError(e); });
  }

  function cacheDay(d) {
    H.ls.set(k('day:' + d.date), d);
    var idx = (H.ls.get(k('dayIdx')) || []).filter(function (x) { return x !== d.date; });
    idx.unshift(d.date);
    idx.slice(7).forEach(function (x) { H.ls.del(k('day:' + x)); });
    H.ls.set(k('dayIdx'), idx.slice(0, 7));
  }

  function me() { return S.me || S.cachedMe || {}; }
  function readOnly() {
    // 本人確認の完了を待たずに前回の権限で入力を受け付ける（送信時にサーバーが改めて権限を確かめる）
    var m = S.me || S.cachedMe;
    if (!m) return true;
    if (m.canManage) return false;
    return H.daysBetween(S.date, S.today) > m.backdateDays;
  }

  function progress(d) {
    var ch = d.records.checks, done = 0, ng = 0, slots = 0, tdone = 0;
    d.items.forEach(function (it) { var r = ch[it.itemId]; if (r && r.result) { done++; if (r.result === '×') ng++; } });
    d.targets.forEach(function (t) {
      for (var s = 1; s <= t.times; s++) {
        slots++;
        var r = d.records.temps[t.targetId + '#' + s];
        if (r && r.value !== '' && r.value !== null && r.value !== undefined) tdone++;
      }
    });
    var all = d.items.length + slots;
    return { done: done, total: d.items.length, ng: ng, slots: slots, tdone: tdone, pct: all ? Math.round((done + tdone) / all * 100) : 0 };
  }

  function dayBar(date) {
    var hol = S.day && S.day.date === date && S.day.holiday;
    return '<div class="daybar">' +
      '<button class="nav" data-act="day" data-d="' + H.addDays(date, -1) + '" aria-label="前日">‹</button>' +
      '<input type="date" id="dpick" value="' + date + '" max="' + S.today + '">' +
      '<button class="nav" data-act="day" data-d="' + H.addDays(date, 1) + '"' + (date >= S.today ? ' disabled' : '') + ' aria-label="翌日">›</button>' +
      '<span class="dlabel">' + H.fmtMD(date) + '</span>' +
      (date === S.today ? '<span class="badge g">今日</span>' : '') + (hol ? '<span class="badge">休業日</span>' : '') +
      '</div>';
  }

  function drawToday() {
    var d = S.day, date = S.date, h = dayBar(date);
    if (!d) { setView(h + '<div class="card muted">読み込み中…</div>'); return; }
    var p = progress(d);
    h += '<div class="card prog' + (d._stale ? ' stale' : '') + '"><div class="prow"><div>' +
      '<span class="num">' + p.done + '/' + p.total + '</span> <span class="sub">チェック完了</span>' +
      (p.slots ? '<span class="sub">　温度 ' + p.tdone + '/' + p.slots + '</span>' : '') +
      (p.ng ? '　<span class="ngc">問題あり ' + p.ng + '件</span>' : '') +
      '</div><div class="seg" role="group" aria-label="入力の形式">' +
      '<button data-act="mode" data-m="wizard"' + (S.mode === 'wizard' ? ' class="on"' : '') + '>対話</button>' +
      '<button data-act="mode" data-m="list"' + (S.mode === 'list' ? ' class="on"' : '') + '>リスト</button>' +
      '</div></div><div class="bar"><i style="width:' + p.pct + '%"></i></div></div>';
    if (S.me && !S.me.canManage && H.daysBetween(date, S.today) > S.me.backdateDays) {
      h += '<div class="card muted">' + S.me.backdateDays + '日より前の記録は' + esc(S.me.manageRole) + '以上の方が修正できます（閲覧のみ）。</div>';
    }
    if (!d.items.length && !d.targets.length) {
      h += '<div class="card">計画がまだ登録されていません。' + (me().canManage ? '「計画」タブから登録してください。' : esc(me().manageRole || '副店長') + '以上の方に登録を依頼してください。') + '</div>';
    } else {
      h += S.mode === 'wizard' ? wizardHtml(d) : listHtml(d);
    }
    setView(h);
  }

  function itemNoMap(d) { var m = {}; d.items.forEach(function (it, i) { m[it.itemId] = i + 1; }); return m; }

  function planDl(it) {
    var rows = [['いつ', it.when], ['どのように', it.how], ['問題があったときは', it.onProblem]];
    if (it.kind === '重要') rows.unshift(['メニュー', it.menus]);
    return '<dl class="plan">' + rows.filter(function (r) { return r[1]; }).map(function (r) {
      return '<dt>' + r[0] + '</dt><dd>' + esc(r[1]) + '</dd>';
    }).join('') + '</dl>';
  }

  function stat(r) {
    if (r && r.result === '○') return '<span class="st ok">○ 済</span>';
    if (r && r.result === '×') return '<span class="st ng">× 問題あり</span>';
    return '<span class="st none">未</span>';
  }
  function meta(r) { return r && r.result ? '<div class="meta">実施：' + esc(r.by) + '　' + esc(r.at) + '</div>' : ''; }

  function ngBox(id, rec, ro) {
    var dr = S.drafts[id] || { issue: (rec && rec.issue) || '', action: (rec && rec.action) || '' };
    return '<div class="ngbox">' +
      '<label>特記事項（内容）<span class="req">必須</span><textarea rows="2" data-draft="issue" data-item="' + id + '"' + (ro ? ' readonly' : '') + '>' + esc(dr.issue) + '</textarea></label>' +
      '<label>対応<textarea rows="2" data-draft="action" data-item="' + id + '"' + (ro ? ' readonly' : '') + '>' + esc(dr.action) + '</textarea></label>' +
      (ro ? '' : '<div><button class="btn pri" data-act="saveNg" data-item="' + id + '">「問題あり」で保存</button></div>') +
      '</div>';
  }

  function linkedTargets(it, d) { return d.targets.filter(function (t) { return t.checkItemId === it.itemId; }); }
  function unlinkedTargets(d) {
    var ids = {};
    d.items.forEach(function (it) { ids[it.itemId] = true; });
    return d.targets.filter(function (t) { return !t.checkItemId || !ids[t.checkItemId]; });
  }

  function tempRows(t, d, ro) {
    var h = '';
    for (var s = 1; s <= t.times; s++) {
      var r = d.records.temps[t.targetId + '#' + s] || {};
      var v = (r.value === '' || r.value === null || r.value === undefined) ? '' : r.value;
      var out = H.isOut(v, t.min, t.max);
      h += '<div class="trow' + (out ? ' out' : '') + '"><label>' + esc(t.name) + (t.times > 1 ? ' ' + s + '回目' : '') +
        '<small>' + H.rangeText(t) + '</small></label><span class="tin"><input type="number" inputmode="decimal" step="0.1" data-temp="' +
        t.targetId + '" data-slot="' + s + '" value="' + esc(v) + '"' + (ro ? ' readonly' : '') + ' aria-label="' + esc(t.name) + 'の温度">℃</span>' +
        (out ? '<span class="warnchip">基準外</span>' : '') + '</div>';
    }
    return h;
  }

  function listHtml(d) {
    var ro = readOnly(), no = itemNoMap(d), h = '';
    [['一般', '一般的衛生管理'], ['重要', '重要管理']].forEach(function (g) {
      var arr = d.items.filter(function (it) { return it.kind === g[0]; });
      if (!arr.length) return;
      h += '<h2 class="sec">' + g[1] + '</h2>';
      arr.forEach(function (it) {
        var id = it.itemId, r = d.records.checks[id] || {};
        var open = S.ngOpen[id] || r.result === '×';
        var lt = linkedTargets(it, d);
        h += '<section class="card item' + (r.result === '×' ? ' is-ng' : '') + '">' +
          '<div class="ihead"><span class="ino">' + no[id] + '</span><span class="iname">' + esc(it.name) +
          (it.group ? ' <small>' + esc(it.group) + '</small>' : '') + '</span>' + stat(r) + '</div>' +
          '<details><summary>実施内容</summary>' + planDl(it) + '</details>' +
          (ro ? '' : '<div class="rbtns"><button class="rb ok' + (r.result === '○' ? ' on' : '') + '" data-act="ok" data-item="' + id + '">○ 問題なし</button>' +
            '<button class="rb ng' + (r.result === '×' ? ' on' : '') + '" data-act="ng" data-item="' + id + '">× 問題あり</button></div>') +
          (open ? ngBox(id, r, ro) : '') +
          (lt.length ? '<div style="margin-top:8px">' + lt.map(function (t) { return tempRows(t, d, ro); }).join('') + '</div>' : '') +
          meta(r) + '</section>';
      });
    });
    var un = unlinkedTargets(d);
    if (un.length) h += '<h2 class="sec">温度記録</h2><div class="card">' + un.map(function (t) { return tempRows(t, d, ro); }).join('') + '</div>';
    return h;
  }

  // ---------- 対話形式 ----------
  function wizSeq(d) {
    var seq = d.items.map(function (it) { return { type: 'item', it: it }; });
    var un = unlinkedTargets(d);
    if (un.length) seq.push({ type: 'temps', targets: un });
    return seq;
  }
  function slotsDone(targets, d) {
    return targets.every(function (t) {
      for (var s = 1; s <= t.times; s++) {
        var r = d.records.temps[t.targetId + '#' + s];
        if (!r || r.value === '' || r.value === null || r.value === undefined) return false;
      }
      return true;
    });
  }
  function stepDone(st, d) {
    if (st.type === 'temps') return slotsDone(st.targets, d);
    var r = d.records.checks[st.it.itemId];
    return !!(r && r.result) && slotsDone(linkedTargets(st.it, d), d);
  }
  function wizardHtml(d) {
    var seq = wizSeq(d), ro = readOnly();
    if (S.wizIdx < 0) {
      S.wizIdx = seq.length;
      for (var i = 0; i < seq.length; i++) { if (!stepDone(seq[i], d)) { S.wizIdx = i; break; } }
    }
    if (S.wizIdx >= seq.length) {
      var p = progress(d);
      return '<div class="card wiz done"><h2>すべて記録しました</h2><p>チェック ' + p.done + '/' + p.total +
        (p.slots ? '・温度 ' + p.tdone + '/' + p.slots : '') + (p.ng ? '・問題あり ' + p.ng + '件' : '') + '</p>' +
        '<div class="btnrow" style="justify-content:center"><button class="btn" data-act="wgo" data-i="0">最初から見直す</button>' +
        '<button class="btn" data-act="mode" data-m="list">リストで確認</button></div></div>';
    }
    var st = seq[S.wizIdx];
    var h = '<div class="card wiz"><div class="wstep">' + (S.wizIdx + 1) + ' / ' + seq.length + '</div>';
    if (st.type === 'item') {
      var it = st.it, r = d.records.checks[it.itemId] || {};
      h += '<div class="wkind">' + (it.kind === '重要' ? '重要管理' + (it.group ? '・' + esc(it.group) : '') : '一般的衛生管理') + '</div>' +
        '<h2 class="wname">' + esc(it.name) + '</h2>' + planDl(it) +
        linkedTargets(it, d).map(function (t) { return tempRows(t, d, ro); }).join('') +
        '<p class="wq">実施内容どおりにできましたか？</p>';
      if (!ro) {
        h += '<div class="wbtns"><button class="wb yes' + (r.result === '○' ? ' on' : '') + '" data-act="wyes" data-item="' + it.itemId + '">はい</button>' +
          '<button class="wb no' + (r.result === '×' ? ' on' : '') + '" data-act="ng" data-item="' + it.itemId + '">いいえ</button></div>';
      }
      if (S.ngOpen[it.itemId] || r.result === '×') h += ngBox(it.itemId, r, ro);
      h += meta(r);
    } else {
      h += '<div class="wkind">温度</div><h2 class="wname">温度記録</h2>' +
        st.targets.map(function (t) { return tempRows(t, d, ro); }).join('') +
        '<div class="btnrow"><button class="btn pri" data-act="wnext">記録して次へ</button></div>';
    }
    h += '<div class="wnav"><button class="btn sub" data-act="wprev"' + (S.wizIdx === 0 ? ' disabled' : '') + '>‹ 前へ</button>' +
      '<button class="btn sub" data-act="wnext">次へ ›</button></div></div>';
    return h;
  }

  // ---------- 保存（先に画面へ反映し、送信待ちキューへ） ----------
  function findItem(id) { return (S.day.items || []).filter(function (it) { return it.itemId === id; })[0]; }

  function saveCheck(id, result, issue, action) {
    if (readOnly()) return false;
    var it = findItem(id);
    if (!it) return false;
    if (result === '×' && !String(issue || '').trim()) { toast('特記事項（内容）を入力してください'); return false; }
    if (result !== '×') { issue = ''; action = ''; }
    S.day.records.checks[id] = { result: result, issue: issue, action: action, by: me().name || '', at: '送信中' };
    enqueue({ date: S.day.date, checks: [{ itemId: id, result: result, issue: issue, action: action }], temps: [] });
    return true;
  }

  function saveTemp(tid, slot, raw) {
    if (readOnly()) return;
    raw = String(raw).trim();
    var v = raw === '' ? '' : Number(raw);
    if (raw !== '' && !isFinite(v)) { toast('温度は数値で入力してください'); return; }
    var cur = S.day.records.temps[tid + '#' + slot];
    if (cur && String(cur.value) === String(v)) return;
    S.day.records.temps[tid + '#' + slot] = { value: v, by: me().name || '', at: '送信中' };
    enqueue({ date: S.day.date, checks: [], temps: [{ targetId: tid, slot: slot, value: v }] });
  }

  function enqueue(b) {
    b.id = Date.now() + '-' + Math.random().toString(36).slice(2, 7);
    S.pending.push(b);
    H.ls.set(k('pending'), S.pending);
    delete S.monthFresh[b.date.slice(0, 7)];
    updateBanner();
    flush();
  }

  function overlayPending(day) {
    S.pending.filter(function (b) { return b.date === day.date; }).forEach(function (b) {
      b.checks.forEach(function (c) { day.records.checks[c.itemId] = { result: c.result, issue: c.issue, action: c.action, by: me().name || '', at: '未送信' }; });
      b.temps.forEach(function (t) { day.records.temps[t.targetId + '#' + t.slot] = { value: t.value, by: me().name || '', at: '未送信' }; });
    });
  }

  var flushing = false;
  function flush() {
    if (flushing || !S.pending.length) return;
    flushing = true;
    var next = function () {
      if (!S.pending.length) { flushing = false; updateBanner(); return; }
      var b = S.pending[0];
      H.call('saveBatch', { date: b.date, checks: b.checks, temps: b.temps }).then(function (r) {
        S.pending.shift();
        H.ls.set(k('pending'), S.pending);
        if (S.day && S.day.date === r.date) {
          S.day.records = r.records;
          S.day._stale = false;
          overlayPending(S.day);
          cacheDay(S.day);
          if (parseRoute().name === 'today') render(false);
        }
        next();
      }, function (e) {
        if (e.code === 'TIMEOUT' || e.code === 'NETWORK' || e.code === 'BUSY') {
          // 保存は記録IDで上書きするので、再送しても二重にならない
          flushing = false; updateBanner(); return;
        }
        S.pending.shift();
        H.ls.set(k('pending'), S.pending);
        showError(e);
        if (S.day && S.day.date === b.date) { S.day = null; renderToday(b.date); }
        next();
      });
    };
    next();
  }

  // ================= 月の一覧・温度管理表 =================
  function monthBar(ym, mode) {
    var cur = S.today.slice(0, 7);
    return '<div class="daybar">' +
      '<button class="nav" data-act="ym" data-ym="' + H.addMonths(ym, -1) + '" data-mode="' + mode + '" aria-label="前月">‹</button>' +
      '<input type="month" id="ympick" data-mode="' + mode + '" value="' + ym + '" max="' + cur + '">' +
      '<button class="nav" data-act="ym" data-ym="' + H.addMonths(ym, 1) + '" data-mode="' + mode + '"' + (ym >= cur ? ' disabled' : '') + ' aria-label="翌月">›</button>' +
      '<span class="dlabel">' + H.fmtYm(ym) + '</span></div>';
  }

  function renderMonth(ym, mode) {
    ym = H.validYm(ym) ? ym : S.today.slice(0, 7);
    var c = H.ls.get(k('month:' + ym));
    if (c) drawMonth(c, mode, true);
    else setView(monthBar(ym, mode) + '<div class="card muted">読み込み中…</div>');
    if (!S.me || S.loading['month:' + ym]) return;
    if (S.monthFresh[ym] && Date.now() - S.monthFresh[ym] < C.MONTH_FRESH_MS) { if (c) drawMonth(c, mode, false); return; }
    S.loading['month:' + ym] = true;
    H.call('month', { ym: ym }, { read: true }).then(function (d) {
      S.loading['month:' + ym] = false;
      S.monthFresh[ym] = Date.now();
      cacheMonth(d);
      var r = parseRoute();
      if ((r.name === 'month' || r.name === 'temps') && (H.validYm(r.q.ym) ? r.q.ym : S.today.slice(0, 7)) === ym) drawMonth(d, r.name, false);
    }, function (e) { S.loading['month:' + ym] = false; showError(e); });
  }

  function cacheMonth(d) {
    H.ls.set(k('month:' + d.ym), d);
    var idx = (H.ls.get(k('monthIdx')) || []).filter(function (x) { return x !== d.ym; });
    idx.unshift(d.ym);
    idx.slice(3).forEach(function (x) { H.ls.del(k('month:' + x)); });
    H.ls.set(k('monthIdx'), idx.slice(0, 3));
  }

  function tempCols(d) {
    var cols = [];
    d.targets.forEach(function (t) { for (var s = 1; s <= t.times; s++) cols.push({ t: t, s: s }); });
    return cols;
  }

  function drawMonth(d, mode, stale) {
    var h = monthBar(d.ym, mode);
    h += '<div class="' + (stale ? 'stale' : '') + '">';
    h += mode === 'month' ? monthGrid(d) + ngList(d) + reviewHtml(d) : tempGrid(d);
    h += '</div>';
    setView(h);
  }

  function monthGrid(d) {
    var items = d.items, tc = tempCols(d);
    var h = '<div class="gridwrap"><table class="grid"><tr><th class="sticky">日</th>' +
      items.map(function (it, i) { return '<th title="' + esc(it.name) + '">' + (i + 1) + '</th>'; }).join('') +
      tc.map(function (c) { return '<th title="' + esc(c.t.name) + '">' + esc(c.t.name.slice(0, 4)) + (c.t.times > 1 ? c.s : '') + '</th>'; }).join('') +
      '<th>済</th></tr>';
    d.days.forEach(function (date) {
      var ch = d.checks[date] || {}, tp = d.temps[date] || {};
      var hol = d.holidays.indexOf(date) >= 0, fut = date > d.today;
      var cnt = items.filter(function (it) { return ch[it.itemId] && ch[it.itemId].r; }).length;
      h += '<tr class="' + (hol ? 'hol ' : '') + (fut ? 'fut' : '') + '"' + (fut ? '' : ' data-act="openDay" data-d="' + date + '"') + '>' +
        '<td class="sticky">' + Number(date.slice(8)) + '(' + H.wd(date) + ')' + (hol ? ' 休' : '') + '</td>' +
        items.map(function (it) {
          var r = ch[it.itemId];
          if (!r || !r.r) return '<td></td>';
          return r.r === '×' ? '<td class="ng">×</td>' : '<td class="ok">○</td>';
        }).join('') +
        tc.map(function (c) {
          var r = tp[c.t.targetId + '#' + c.s];
          if (!r || r.v === '' || r.v === null) return '<td></td>';
          return '<td class="' + (r.o ? 'out' : '') + '">' + esc(r.v) + '</td>';
        }).join('') +
        '<td>' + (fut ? '' : cnt + '/' + items.length) + '</td></tr>';
    });
    h += '</table></div>';
    h += '<div class="legend">' + items.map(function (it, i) { return '<span><b>' + (i + 1) + '</b> ' + esc(it.name) + (it.extra ? '（旧項目）' : '') + '</span>'; }).join('') + '</div>';
    return h;
  }

  function ngList(d) {
    var rows = [];
    var names = {};
    d.items.forEach(function (it) { names[it.itemId] = it.name; });
    d.days.forEach(function (date) {
      var ch = d.checks[date] || {};
      Object.keys(ch).forEach(function (id) {
        if (ch[id].r === '×') rows.push('<tr><td>' + H.fmtMD(date) + '</td><td>' + esc(names[id] || id) + '</td><td>' + esc(ch[id].i) + '</td><td>' + esc(ch[id].a) + '</td><td>' + esc(ch[id].by) + '</td></tr>');
      });
    });
    if (!rows.length) return '<div class="card muted">この月の「問題あり」はありません。</div>';
    return '<div class="card"><h2>特記事項（問題あり ' + rows.length + '件）</h2><table class="list"><tr><th>日付</th><th>項目</th><th>内容</th><th>対応</th><th>実施者</th></tr>' + rows.join('') + '</table></div>';
  }

  function reviewFields(d) {
    var f = (d.reviewFields || []).slice();
    Object.keys(d.review || {}).forEach(function (x) { if (f.indexOf(x) < 0) f.push(x); });
    return f;
  }

  function reviewHtml(d) {
    var can = !!(S.me && d.canEditReview);
    var h = '<div class="card form"><h2>月次振り返り</h2>';
    reviewFields(d).forEach(function (f) {
      var r = d.review[f] || {};
      var draftKey = d.ym + '|' + f;
      var val = S.reviewDraft[draftKey] !== undefined ? S.reviewDraft[draftKey] : (r.text || '');
      h += '<label>' + esc(f) + (can ? '<textarea rows="3" data-review="' + esc(f) + '" data-ym="' + d.ym + '">' + esc(val) + '</textarea>'
        : '<div style="white-space:pre-wrap;font-weight:400">' + (r.text ? esc(r.text) : '<span class="muted">未記入</span>') + '</div>') + '</label>' +
        (r.by ? '<div class="meta">記入：' + esc(r.by) + '　' + esc(r.at) + '</div>' : '');
    });
    if (can) h += '<div class="btnrow"><button class="btn pri" data-act="saveReview" data-ym="' + d.ym + '">振り返りを保存</button></div>';
    else h += '<div class="meta">記入は' + esc(me().manageRole || '副店長') + '以上の方が行います。</div>';
    return h + '</div>';
  }

  function tempGrid(d) {
    var tc = tempCols(d);
    if (!tc.length) return '<div class="card">温度管理対象がまだ登録されていません。' + (me().canManage ? '「計画」タブの「温度管理対象を編集」から登録してください。' : '') + '</div>';
    var h = '<div class="gridwrap"><table class="grid"><tr><th class="sticky">日</th>' +
      tc.map(function (c) { return '<th>' + esc(c.t.name) + (c.t.times > 1 ? '<br>' + c.s + '回目' : '') + '<br><span class="muted">' + H.rangeText(c.t) + '</span></th>'; }).join('') + '</tr>';
    d.days.forEach(function (date) {
      var tp = d.temps[date] || {}, hol = d.holidays.indexOf(date) >= 0, fut = date > d.today;
      h += '<tr class="' + (hol ? 'hol ' : '') + (fut ? 'fut' : '') + '"' + (fut ? '' : ' data-act="openDay" data-d="' + date + '"') + '><td class="sticky">' +
        Number(date.slice(8)) + '(' + H.wd(date) + ')' + (hol ? ' 休' : '') + '</td>' +
        tc.map(function (c) {
          var r = tp[c.t.targetId + '#' + c.s];
          if (!r || r.v === '' || r.v === null) return '<td></td>';
          return '<td class="' + (r.o ? 'out' : '') + '">' + esc(r.v) + (r.o ? ' ※' : '') + '</td>';
        }).join('') + '</tr>';
    });
    return h + '</table></div><div class="legend"><span>黄色・※＝基準外（記録は有効です）</span><span>行を押すとその日の入力へ</span></div>';
  }

  // ================= 計画 =================
  function renderPlan() {
    if (S.planEdit) return drawPlanEdit();
    if (S.targetEdit) return drawTargetEdit();
    var c = H.ls.get(k('plan'));
    if (c) drawPlan(c);
    else setView('<div class="card muted">読み込み中…</div>');
    if (!S.me || S.loading.plan) return;
    S.loading.plan = true;
    H.call('planGet', {}, { read: true }).then(function (d) {
      S.loading.plan = false;
      H.ls.set(k('plan'), d);
      if (parseRoute().name === 'plan' && !S.planEdit && !S.targetEdit) drawPlan(d);
    }, function (e) { S.loading.plan = false; showError(e); });
  }

  function drawPlan(d) {
    var v = d.current, can = !!(S.me && d.canManage);
    var h = '<div class="card"><h2>衛生管理計画</h2>' +
      (v ? '<div>' + esc(v.verId) + '（施行日 ' + esc(v.effectiveFrom) + '）' + (v.note ? '　' + esc(v.note) : '') + '</div>' : '<div class="muted">まだ登録されていません。</div>') +
      (can ? '<div class="btnrow"><button class="btn pri" data-act="planEdit">計画を編集</button><button class="btn" data-act="targetEdit">温度管理対象を編集</button></div>' : '') +
      '</div>';
    [['一般', '一般的衛生管理'], ['重要', '重要管理']].forEach(function (g) {
      var arr = d.items.filter(function (it) { return it.kind === g[0]; });
      if (!arr.length) return;
      h += '<h2 class="sec">' + g[1] + '</h2>';
      arr.forEach(function (it) {
        h += '<div class="card"><div class="iname">' + esc(it.name) + (it.group ? ' <small>' + esc(it.group) + '</small>' : '') + '</div>' + planDl(it) + '</div>';
      });
    });
    h += '<h2 class="sec">温度管理対象</h2><div class="card">';
    var act = d.targets.filter(function (t) { return t.active; });
    h += act.length ? '<table class="list"><tr><th>名称</th><th>種類</th><th>基準</th><th>回数/日</th></tr>' + act.map(function (t) {
      return '<tr><td>' + esc(t.name) + '</td><td>' + esc(t.type) + '</td><td>' + H.rangeText(t) + '</td><td>' + t.times + '</td></tr>';
    }).join('') + '</table>' : '<span class="muted">未登録</span>';
    h += '</div>';
    if (d.versions.length) {
      h += '<details class="card"><summary>版の履歴（' + d.versions.length + '）</summary><table class="list"><tr><th>版</th><th>施行日</th><th>作成</th><th>メモ</th></tr>' +
        d.versions.slice().reverse().map(function (x) {
          return '<tr><td>' + esc(x.verId) + '</td><td>' + esc(x.effectiveFrom) + '</td><td>' + esc(x.createdBy) + ' ' + esc(x.createdAt) + '</td><td>' + esc(x.note) + '</td></tr>';
        }).join('') + '</table></details>';
    }
    setView(h);
  }

  function drawPlanEdit() {
    var e = S.planEdit;
    var h = '<div class="card form"><h2>計画を編集</h2><p class="muted">保存すると新しい版になります。過去の記録は当時の版のまま残ります。</p>' +
      '<label>施行日<input type="date" data-pe="effectiveFrom" value="' + esc(e.effectiveFrom) + '"></label>' +
      '<label>メモ（変更理由など）<input type="text" data-pe="note" value="' + esc(e.note) + '"></label></div>';
    e.items.forEach(function (it, i) {
      var crit = it.kind === '重要';
      h += '<div class="card form pitem' + (crit ? ' crit' : '') + '">' +
        '<div class="tools"><button class="btn sub" data-act="piUp" data-i="' + i + '"' + (i === 0 ? ' disabled' : '') + '>↑</button>' +
        '<button class="btn sub" data-act="piDown" data-i="' + i + '"' + (i === e.items.length - 1 ? ' disabled' : '') + '>↓</button>' +
        '<button class="btn sub" data-act="piDel" data-i="' + i + '">削除</button></div>' +
        '<label>種別<select data-pi="' + i + '" data-f="kind"><option value="一般"' + (crit ? '' : ' selected') + '>一般的衛生管理</option><option value="重要"' + (crit ? ' selected' : '') + '>重要管理</option></select></label>' +
        (crit ? '<label>グループ<input type="text" data-pi="' + i + '" data-f="group" value="' + esc(it.group) + '"></label>' : '') +
        '<label>項目名<input type="text" data-pi="' + i + '" data-f="name" value="' + esc(it.name) + '"></label>' +
        (crit ? '<label>メニュー<textarea rows="2" data-pi="' + i + '" data-f="menus">' + esc(it.menus) + '</textarea></label>' : '') +
        '<label>いつ<textarea rows="2" data-pi="' + i + '" data-f="when">' + esc(it.when) + '</textarea></label>' +
        '<label>どのように' + (crit ? '（チェック方法）' : '') + '<textarea rows="2" data-pi="' + i + '" data-f="how">' + esc(it.how) + '</textarea></label>' +
        '<label>問題があったときは<textarea rows="2" data-pi="' + i + '" data-f="onProblem">' + esc(it.onProblem) + '</textarea></label></div>';
    });
    h += '<div class="btnrow"><button class="btn" data-act="piAdd" data-kind="一般">＋ 一般的衛生管理の項目</button><button class="btn" data-act="piAdd" data-kind="重要">＋ 重要管理の項目</button></div>' +
      '<div class="btnrow"><button class="btn pri" data-act="planSave">新しい版として保存</button><button class="btn sub" data-act="editCancel">やめる</button></div>';
    setView(h);
  }

  function drawTargetEdit() {
    var e = S.targetEdit, plan = H.ls.get(k('plan')) || { items: [], maxTargets: 20, maxSlots: 3 };
    var activeN = e.targets.filter(function (t) { return t.active !== false; }).length;
    var h = '<div class="card"><h2>温度管理対象を編集</h2><p class="muted">有効な対象は' + plan.maxTargets + '件まで。使わなくなった対象は削除せず「有効」を外してください（過去の記録の名称が残ります）。基準値は空欄でも構いません（範囲外は警告のみで、記録は妨げません）。</p></div>';
    e.targets.forEach(function (t, i) {
      var opts = '<option value="">（なし：温度記録として単独で入力）</option>' + plan.items.map(function (it) {
        return '<option value="' + esc(it.itemId) + '"' + (t.checkItemId === it.itemId ? ' selected' : '') + '>' + esc(it.name) + '</option>';
      }).join('');
      var types = C.TARGET_TYPES.map(function (x) { return '<option' + (t.type === x ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('');
      var times = '';
      for (var n = 1; n <= plan.maxSlots; n++) times += '<option value="' + n + '"' + (Number(t.times) === n ? ' selected' : '') + '>' + n + '回</option>';
      h += '<div class="card form pitem"><div class="tools">' +
        '<button class="btn sub" data-act="tUp" data-i="' + i + '"' + (i === 0 ? ' disabled' : '') + '>↑</button>' +
        '<button class="btn sub" data-act="tDown" data-i="' + i + '"' + (i === e.targets.length - 1 ? ' disabled' : '') + '>↓</button></div>' +
        '<div class="trow-edit">' +
        '<label class="full">名称<input type="text" data-ti="' + i + '" data-f="name" value="' + esc(t.name) + '"></label>' +
        '<label>種類<select data-ti="' + i + '" data-f="type">' + types + '</select></label>' +
        '<label>1日の回数<select data-ti="' + i + '" data-f="times">' + times + '</select></label>' +
        '<label>下限（℃）<input type="number" inputmode="decimal" step="0.1" data-ti="' + i + '" data-f="min" value="' + esc(t.min) + '"></label>' +
        '<label>上限（℃）<input type="number" inputmode="decimal" step="0.1" data-ti="' + i + '" data-f="max" value="' + esc(t.max) + '"></label>' +
        '<label class="full">関連するチェック項目<select data-ti="' + i + '" data-f="checkItemId">' + opts + '</select></label>' +
        '<label><span><input type="checkbox" data-ti="' + i + '" data-f="active"' + (t.active !== false ? ' checked' : '') + '> 有効</span></label>' +
        '</div></div>';
    });
    h += '<div class="btnrow"><button class="btn" data-act="tAdd"' + (activeN >= plan.maxTargets ? ' disabled' : '') + '>＋ 温度管理対象を追加</button></div>' +
      '<div class="btnrow"><button class="btn pri" data-act="targetsSave">保存</button><button class="btn sub" data-act="editCancel">やめる</button></div>';
    setView(h);
  }

  // ================= 帳票 =================
  function renderPrint() {
    if (S.me && !S.me.canPrint) { setView('<div class="card">帳票を出力する権限がありません。</div>'); return; }
    var ym = S.today.slice(0, 7);
    setView('<div class="card form"><h2>帳票出力</h2>' +
      '<label>帳票<select id="prep"><option value="check">実施記録表</option><option value="temp">温度管理表</option><option value="plan">計画書</option></select></label>' +
      '<label>対象月<input type="month" id="pym" value="' + ym + '" max="' + ym + '"></label>' +
      '<div class="btnrow"><button class="btn pri" data-act="print"' + (S.me ? '' : ' disabled') + '>印刷用ページを開く</button></div>' +
      '<p class="muted">印刷用ページは外部ブラウザで開きます（LINEの中では印刷できないため）。PDFにするときは印刷画面で「PDFに保存」を選んでください。リンクの有効時間は約10分です。</p></div>');
  }

  function doPrint() {
    var rep = $('#prep').value, ym = $('#pym').value || S.today.slice(0, 7);
    var inLine = H.inLine();
    var w = inLine ? null : window.open('about:blank', '_blank');  // ポップアップ抑止を避けるため先に開く
    H.call('printTicket', { report: rep, ym: ym }).then(function (d) {
      return H.apiUrl(S.shopKey).then(function (api) {
        var url = new URL(C.PRINT_PAGE, location.href).href + '#api=' + encodeURIComponent(api) + '&t=' + encodeURIComponent(d.ticket);
        if (inLine) return H.liff().then(function (l) { l.openWindow({ url: url, external: true }); }, function () { location.href = url; });
        if (w) w.location.href = url; else location.href = url;
      });
    }).catch(function (e) { if (w) w.close(); showError(e); });
  }

  // ================= 操作 =================
  function onClick(ev) {
    var el = ev.target.closest('[data-act]');
    if (!el || !view.contains(el)) return;
    var act = el.getAttribute('data-act'), id = el.getAttribute('data-item'), i = Number(el.getAttribute('data-i'));
    switch (act) {
      case 'day': go('today', { d: el.getAttribute('data-d') }); break;
      case 'mode':
        S.mode = el.getAttribute('data-m'); H.ls.set(k('mode'), S.mode); S.wizIdx = -1; render(true); break;
      case 'ok':
        if (saveCheck(id, '○', '', '')) { delete S.ngOpen[id]; delete S.drafts[id]; render(true); } break;
      case 'ng':
        S.ngOpen[id] = true;
        render(true);
        var ta = view.querySelector('textarea[data-draft="issue"][data-item="' + id + '"]');
        if (ta) ta.focus();
        break;
      case 'saveNg': {
        var rec = S.day.records.checks[id] || {};
        var dr = S.drafts[id] || { issue: rec.issue || '', action: rec.action || '' };
        if (saveCheck(id, '×', dr.issue, dr.action)) {
          delete S.drafts[id];
          if (S.mode === 'wizard') S.wizIdx++;
          render(true);
        }
        break;
      }
      case 'wyes': if (saveCheck(id, '○', '', '')) { delete S.ngOpen[id]; S.wizIdx++; render(true); } break;
      case 'wnext': S.wizIdx++; render(true); break;
      case 'wprev': S.wizIdx = Math.max(0, S.wizIdx - 1); render(true); break;
      case 'wgo': S.wizIdx = i; render(true); break;
      case 'openDay': go('today', { d: el.getAttribute('data-d') }); break;
      case 'ym': go(el.getAttribute('data-mode'), { ym: el.getAttribute('data-ym') }); break;
      case 'saveReview': saveReview(el.getAttribute('data-ym')); break;
      case 'planEdit': {
        var p = H.ls.get(k('plan'));
        S.planEdit = { effectiveFrom: S.today, note: '', items: JSON.parse(JSON.stringify(p.items || [])) };
        render(true); break;
      }
      case 'targetEdit': {
        var p2 = H.ls.get(k('plan'));
        S.targetEdit = { targets: JSON.parse(JSON.stringify((p2.targets || []).filter(function (t) { return t.active; }))) };
        render(true); break;
      }
      case 'editCancel': S.planEdit = null; S.targetEdit = null; render(true); break;
      case 'piAdd': S.planEdit.items.push({ itemId: '', kind: el.getAttribute('data-kind'), group: '', name: '', when: '', how: '', onProblem: '', menus: '' }); render(true); break;
      case 'piDel': if (confirmSoft('この項目を新しい版から外します')) { S.planEdit.items.splice(i, 1); render(true); } break;
      case 'piUp': swap(S.planEdit.items, i, i - 1); render(true); break;
      case 'piDown': swap(S.planEdit.items, i, i + 1); render(true); break;
      case 'planSave': savePlan(); break;
      case 'tAdd': S.targetEdit.targets.push({ targetId: '', name: '', type: C.TARGET_TYPES[0], min: '', max: '', times: 1, checkItemId: '', active: true }); render(true); break;
      case 'tUp': swap(S.targetEdit.targets, i, i - 1); render(true); break;
      case 'tDown': swap(S.targetEdit.targets, i, i + 1); render(true); break;
      case 'targetsSave': saveTargets(); break;
      case 'print': doPrint(); break;
    }
  }

  function onChange(ev) {
    var t = ev.target;
    if (t.id === 'dpick' && H.validDate(t.value)) { go('today', { d: t.value }); return; }
    if (t.id === 'ympick' && H.validYm(t.value)) { go(t.getAttribute('data-mode'), { ym: t.value }); return; }
    if (t.hasAttribute('data-temp')) {
      var tid = t.getAttribute('data-temp');
      saveTemp(tid, Number(t.getAttribute('data-slot')), t.value);
      // 続けて次の温度を入力できるよう、全体の描き直しは入力が終わってから（その場では警告色だけ切り替える）
      var tg0 = (S.day.targets || []).filter(function (x) { return x.targetId === tid; })[0];
      var row = t.closest('.trow');
      if (tg0 && row) row.classList.toggle('out', H.isOut(t.value === '' ? '' : Number(t.value), tg0.min, tg0.max));
      render(false);
      return;
    }
    if (t.hasAttribute('data-pi') && t.getAttribute('data-f') === 'kind') {
      S.planEdit.items[Number(t.getAttribute('data-pi'))].kind = t.value;
      render(true);
      return;
    }
    if (t.hasAttribute('data-ti')) {
      var tg = S.targetEdit.targets[Number(t.getAttribute('data-ti'))], f = t.getAttribute('data-f');
      tg[f] = f === 'active' ? t.checked : (f === 'times' ? Number(t.value) : t.value);
      if (f === 'active') render(true);
    }
  }

  function onInput(ev) {
    var t = ev.target;
    if (t.hasAttribute('data-draft')) {
      var id = t.getAttribute('data-item');
      var rec = (S.day && S.day.records.checks[id]) || {};
      S.drafts[id] = S.drafts[id] || { issue: rec.issue || '', action: rec.action || '' };
      S.drafts[id][t.getAttribute('data-draft')] = t.value;
    } else if (t.hasAttribute('data-review')) {
      S.reviewDraft[t.getAttribute('data-ym') + '|' + t.getAttribute('data-review')] = t.value;
    } else if (t.hasAttribute('data-pi')) {
      S.planEdit.items[Number(t.getAttribute('data-pi'))][t.getAttribute('data-f')] = t.value;
    } else if (t.hasAttribute('data-pe')) {
      S.planEdit[t.getAttribute('data-pe')] = t.value;
    } else if (t.hasAttribute('data-ti') && t.type !== 'checkbox') {
      S.targetEdit.targets[Number(t.getAttribute('data-ti'))][t.getAttribute('data-f')] = t.value;
    }
  }

  function swap(a, i, j) { if (j < 0 || j >= a.length) return; var x = a[i]; a[i] = a[j]; a[j] = x; }
  function confirmSoft(msg) { return window.confirm ? window.confirm(msg + '。よろしいですか？') : true; }

  function saveReview(ym) {
    var c = H.ls.get(k('month:' + ym)) || {};
    var fields = {};
    reviewFields(c).forEach(function (f) {
      var key = ym + '|' + f;
      if (S.reviewDraft[key] !== undefined) fields[f] = S.reviewDraft[key];
    });
    if (!Object.keys(fields).length) { toast('変更がありません'); return; }
    setSync('保存中…');
    H.call('saveReview', { ym: ym, fields: fields }).then(function (d) {
      Object.keys(fields).forEach(function (f) { delete S.reviewDraft[ym + '|' + f]; });
      cacheMonth(d);
      S.monthFresh[ym] = Date.now();
      setSync('');
      toast('振り返りを保存しました');
      render(true);
    }, function (e) { setSync(''); showError(e); });
  }

  function savePlan() {
    var e = S.planEdit;
    var empty = e.items.filter(function (it) { return !String(it.name || '').trim(); }).length;
    if (empty) { toast('項目名が空の項目があります'); return; }
    if (!e.items.length) { toast('項目が1つもありません'); return; }
    setSync('保存中…');
    H.call('planSave', { items: e.items, effectiveFrom: e.effectiveFrom, note: e.note }).then(function (d) {
      H.ls.set(k('plan'), d);
      S.planEdit = null;
      afterPlanChange('計画を保存しました（' + (d.current ? d.current.verId : '') + '）');
    }, function (er) { setSync(''); showError(er); });
  }

  function saveTargets() {
    var ts = S.targetEdit.targets;
    if (ts.some(function (t) { return !String(t.name || '').trim(); })) { toast('名称が空の対象があります'); return; }
    setSync('保存中…');
    H.call('targetsSave', { targets: ts }).then(function (d) {
      H.ls.set(k('plan'), d);
      S.targetEdit = null;
      afterPlanChange('温度管理対象を保存しました');
    }, function (er) { setSync(''); showError(er); });
  }

  function afterPlanChange(msg) {
    setSync('');
    toast(msg);
    S.day = null;
    S.monthFresh = {};
    (H.ls.get(k('dayIdx')) || []).forEach(function (x) { H.ls.del(k('day:' + x)); });
    render(true);
    refreshInit();
  }

  // ================= 表示の小物 =================
  function setSync(t) { $('#sync').textContent = t; }

  function updateBanner() {
    var b = $('#banner'), n = S.pending.length;
    if (!n) { b.hidden = true; b.innerHTML = ''; return; }
    b.hidden = false;
    b.innerHTML = '<span>未送信 ' + n + '件（入力は端末に保存されています）</span><button class="btn" data-act="retry">再送</button>';
  }

  var toastTimer = null;
  function toast(msg) {
    var t = $('#toast');
    t.textContent = msg;
    t.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { t.hidden = true; }, 3500);
  }

  function showError(e) {
    var msg = (e && e.message) || 'エラーが発生しました';
    if (e && (e.code === 'NOT_EMPLOYEE' || e.code === 'FORBIDDEN' || e.code === 'SHOP_MISMATCH' || e.code === 'NO_API')) {
      setView('<div class="card">' + esc(msg) + '<div class="btnrow"><a class="btn" href="' + esc(C.PORTAL_URL) + '">ポータルへ</a></div></div>');
      return;
    }
    toast(msg);
  }

  boot();
})();
