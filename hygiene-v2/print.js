/**
 * 衛生チェック v2 — 帳票（print.js）
 * アプリの「帳票」で発行した短時間チケットで開く（LINE外のブラウザでも開ける）。
 * チケットは URL の # 以降に入れて送られ、読み取ったらアドレス欄から消す。
 */
(function () {
  'use strict';
  var C = window.HYG_CONFIG, H = window.HYG, esc = H.esc;
  var root = document.getElementById('doc');
  document.getElementById('btnPrint').addEventListener('click', function () { window.print(); });

  var q = {};
  location.hash.replace(/^#/, '').split('&').forEach(function (kv) {
    var a = kv.split('=');
    if (a[0]) q[a[0]] = decodeURIComponent(a[1] || '');
  });
  try { history.replaceState(null, '', location.pathname); } catch (e) { /* noop */ }

  if (!q.api || !q.t) {
    root.innerHTML = '<p>リンクが正しくありません。アプリの「帳票」から開き直してください。</p>';
    return;
  }
  H.post(q.api, { action: 'print', ticket: q.t }, C.TIMEOUT_MS * 2).then(function (res) {
    if (!res.ok) throw new Error(res.message || res.error);
    draw(res.data);
  }).catch(function (e) {
    root.innerHTML = '<p>' + esc(e.message) + '</p><p class="muted">リンクの有効時間（約10分）を過ぎた場合は、アプリの「帳票」から開き直してください。</p>';
  });

  var TITLES = { plan: '衛生管理計画書', check: '衛生管理 実施記録表', temp: '温度管理表' };

  function header(d, extra) {
    return '<div class="ph"><h1>' + TITLES[d.report] + '</h1><div class="pm">' +
      '<div>事業者：<b>' + esc(d.shop.bizName || '') + '</b>　店舗：<b>' + esc(d.shop.shopName || d.shop.shopKey) + '</b></div>' +
      (extra || '') +
      '<div>出力日時：' + esc(d.generatedAt) + '</div></div></div>';
  }
  function verText(v) { return v ? esc(v.verId) + '（施行日 ' + esc(v.effectiveFrom) + '）' : '未登録'; }

  function draw(d) {
    document.title = TITLES[d.report] + '_' + (d.shop.shopName || d.shop.shopKey) + '_' + d.ym;  // PDF保存時のファイル名になる
    document.getElementById('pageStyle').textContent = '@page { size: A4 ' + (d.report === 'plan' ? 'portrait' : 'landscape') + '; margin: 10mm; }';
    if (d.report === 'plan') root.innerHTML = planDoc(d);
    else if (d.report === 'check') root.innerHTML = checkDoc(d);
    else root.innerHTML = tempDoc(d);
  }

  function planDoc(d) {
    var gen = d.items.filter(function (it) { return it.kind === '一般'; });
    var crit = d.items.filter(function (it) { return it.kind === '重要'; });
    var h = header(d, '<div>計画：' + verText(d.version) + '</div>');
    h += '<h2>一般的衛生管理</h2><table class="plan"><tr><th style="width:4%">No</th><th style="width:16%">項目</th><th style="width:20%">いつ</th><th style="width:30%">どのように</th><th>問題があったときは</th></tr>' +
      gen.map(function (it, i) {
        return '<tr><td>' + (i + 1) + '</td><td>' + esc(it.name) + '</td><td>' + esc(it.when) + '</td><td>' + esc(it.how) + '</td><td>' + esc(it.onProblem) + '</td></tr>';
      }).join('') + '</table>';
    if (crit.length) {
      h += '<h2>重要管理</h2><table class="plan"><tr><th style="width:12%">グループ</th><th style="width:14%">項目</th><th style="width:18%">メニュー</th><th style="width:22%">チェック方法</th><th style="width:14%">いつ</th><th>問題があったときは</th></tr>' +
        crit.map(function (it) {
          return '<tr><td>' + esc(it.group) + '</td><td>' + esc(it.name) + '</td><td>' + esc(it.menus) + '</td><td>' + esc(it.how) + '</td><td>' + esc(it.when) + '</td><td>' + esc(it.onProblem) + '</td></tr>';
        }).join('') + '</table>';
    }
    if (d.targets.length) {
      h += '<h2>温度管理対象</h2><table><tr><th>名称</th><th>種類</th><th>基準</th><th>1日の記録回数</th></tr>' +
        d.targets.map(function (t) { return '<tr><td>' + esc(t.name) + '</td><td>' + esc(t.type) + '</td><td>' + H.rangeText(t) + '</td><td>' + t.times + '</td></tr>'; }).join('') + '</table>';
    }
    return h;
  }

  function tempCols(d) {
    var cols = [];
    d.targets.forEach(function (t) { for (var s = 1; s <= t.times; s++) cols.push({ t: t, s: s }); });
    return cols;
  }

  function checkDoc(d) {
    var items = d.items, tc = tempCols(d);
    var h = header(d, '<div>対象：' + H.fmtYm(d.ym) + '　計画：' + verText(d.version) + '</div>');
    h += '<table class="grid"><tr><th>日</th>' + items.map(function (it, i) { return '<th>' + (i + 1) + '</th>'; }).join('') +
      tc.map(function (c) { return '<th>' + esc(c.t.name) + (c.t.times > 1 ? c.s : '') + '<br>℃</th>'; }).join('') + '</tr>';
    d.days.forEach(function (date) {
      var ch = d.checks[date] || {}, tp = d.temps[date] || {}, hol = d.holidays.indexOf(date) >= 0;
      h += '<tr class="' + (hol ? 'hol' : '') + '"><td class="day">' + Number(date.slice(8)) + '(' + H.wd(date) + ')' + (hol ? ' 休' : '') + '</td>' +
        items.map(function (it) {
          var r = ch[it.itemId];
          if (!r || !r.r) return '<td></td>';
          return r.r === '×' ? '<td class="ng">×</td>' : '<td>○</td>';
        }).join('') +
        tc.map(function (c) {
          var r = tp[c.t.targetId + '#' + c.s];
          if (!r || r.v === '' || r.v === null) return '<td></td>';
          return '<td class="' + (r.o ? 'out' : '') + '">' + esc(r.v) + (r.o ? '※' : '') + '</td>';
        }).join('') + '</tr>';
    });
    h += '</table>';
    h += '<div class="legend">' + items.map(function (it, i) { return '<span>' + (i + 1) + '. ' + esc(it.name) + '</span>'; }).join('') +
      '<span>○＝問題なし　×＝問題あり　※＝温度基準外　休＝定休日・特別休日</span></div>';

    var names = {}, ng = [];
    items.forEach(function (it) { names[it.itemId] = it.name; });
    d.days.forEach(function (date) {
      var ch = d.checks[date] || {};
      Object.keys(ch).forEach(function (id) { if (ch[id].r === '×') ng.push({ date: date, id: id, r: ch[id] }); });
    });
    h += '<h2>特記事項（問題あり）</h2>';
    h += ng.length ? '<table><tr><th style="width:9%">日付</th><th style="width:16%">項目</th><th>内容</th><th>対応</th><th style="width:10%">実施者</th></tr>' +
      ng.map(function (x) { return '<tr><td>' + H.fmtMD(x.date) + '</td><td>' + esc(names[x.id] || x.id) + '</td><td>' + esc(x.r.i) + '</td><td>' + esc(x.r.a) + '</td><td>' + esc(x.r.by) + '</td></tr>'; }).join('') + '</table>'
      : '<p>この月の「問題あり」はありません。</p>';

    var fields = (d.reviewFields || []).slice();
    Object.keys(d.review || {}).forEach(function (f) { if (fields.indexOf(f) < 0) fields.push(f); });
    h += '<h2>月次振り返り</h2>' + fields.map(function (f) {
      var r = d.review[f] || {};
      return '<div><b>' + esc(f) + '</b>' + (r.by ? '<span class="muted">（記入：' + esc(r.by) + ' ' + esc(r.at) + '）</span>' : '') + '</div><div class="review">' + esc(r.text || '') + '</div>';
    }).join('');
    h += '<div class="foot">各記録の実施者・記録日時・修正履歴はシステム（事業者の Google アカウント内の衛生管理の冊）に保存されています。</div>';
    return h;
  }

  function tempDoc(d) {
    var tc = tempCols(d);
    var h = header(d, '<div>対象：' + H.fmtYm(d.ym) + '</div>');
    if (!tc.length) return h + '<p>温度管理対象が登録されていません。</p>';
    h += '<table class="grid"><tr><th>日</th>' + tc.map(function (c) {
      return '<th>' + esc(c.t.name) + (c.t.times > 1 ? '（' + c.s + '回目）' : '') + '<br><span class="muted">' + H.rangeText(c.t) + '</span></th>';
    }).join('') + '<th>記録者</th></tr>';
    d.days.forEach(function (date) {
      var tp = d.temps[date] || {}, hol = d.holidays.indexOf(date) >= 0, by = {};
      h += '<tr class="' + (hol ? 'hol' : '') + '"><td class="day">' + Number(date.slice(8)) + '(' + H.wd(date) + ')' + (hol ? ' 休' : '') + '</td>' +
        tc.map(function (c) {
          var r = tp[c.t.targetId + '#' + c.s];
          if (!r || r.v === '' || r.v === null) return '<td></td>';
          if (r.by) by[r.by] = true;
          return '<td class="' + (r.o ? 'out' : '') + '">' + esc(r.v) + (r.o ? '※' : '') + '</td>';
        }).join('') + '<td>' + esc(Object.keys(by).join('・')) + '</td></tr>';
    });
    h += '</table><div class="legend"><span>単位：℃</span><span>※＝基準外（記録時点の基準で判定）</span><span>休＝定休日・特別休日</span></div>';
    return h;
  }
})();
