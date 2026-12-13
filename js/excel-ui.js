/* excel-ui.js — Book の状態を Excel 風の画面として描画する（入力は受け取らない） */
(function (root) {
  'use strict';
  var XL = root.XL, ROW_H = XL.ROW_H, HEAD_W = XL.HEAD_W, MAXR = XL.MAXR, MAXC = XL.MAXC;

  function h(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  var wcache = new Map();
  function tw(text, bold) {
    var k = (bold ? 'b' : 'n') + text, v = wcache.get(k);
    if (v === undefined) { v = XL.measure(text, bold); if (wcache.size > 4000) wcache.clear(); wcache.set(k, v); }
    return v;
  }

  function View(el) {
    this.el = el;
    el.innerHTML =
      '<div class="xl">' +
      '<div class="xl-title"></div><div class="xl-tabs"></div><div class="xl-ribbon"></div><div class="xl-fbar"></div>' +
      '<div class="xl-gridwrap"><div class="xl-grid"></div><div class="xl-dialog"></div><div class="xl-toast"></div></div>' +
      '<div class="xl-sheets"></div><div class="xl-status"></div></div>';
    this.q = function (c) { return el.querySelector(c); };
    this.onMouse = null;
    var self = this;
    el.addEventListener('mousedown', function (e) { e.preventDefault(); if (self.onMouse) self.onMouse(e); });
    el.addEventListener('contextmenu', function (e) { e.preventDefault(); });
  }

  View.prototype.render = function (book, opts) {
    opts = opts || {};
    var sh = book.sh, s = sh.sel, grid = this.q('.xl-grid');
    var gw = grid.clientWidth || 980, gh = grid.clientHeight || 420;
    book.view.rows = Math.max(3, Math.floor((gh - ROW_H) / ROW_H));
    book.view.width = gw;
    if (opts.ensure) book.scrollTo(s.fullCol ? sh.scrollR : s.r, s.fullRow ? sh.scrollC : s.c);

    this.q('.xl-title').innerHTML = this.titleHTML(book);
    this.q('.xl-tabs').innerHTML = this.tabsHTML(book);
    this.q('.xl-ribbon').innerHTML = this.ribbonHTML(book);
    this.q('.xl-fbar').innerHTML = this.fbarHTML(book);
    grid.innerHTML = this.gridHTML(book, opts, gw, gh);
    this.q('.xl-dialog').innerHTML = this.dialogHTML(book);
    this.q('.xl-sheets').innerHTML = this.sheetsHTML(book);
    this.q('.xl-status').innerHTML = this.statusHTML(book);
    var t = this.q('.xl-toast');
    if (book.toast) { t.textContent = book.toast.text; t.className = 'xl-toast show'; } else t.className = 'xl-toast';
  };

  View.prototype.titleHTML = function (book) {
    return '<span class="xl-logo">▦</span><span class="xl-autosave">自動保存 <i></i></span>' +
      '<span class="xl-fname">' + h(book.fileName) + (book.saved ? ' <em>・保存済み</em>' : ' <em class="dirty">・未保存の変更あり</em>') + '</span>' +
      '<span class="xl-search">🔍 検索</span><span class="xl-win">— ▢ ✕</span>';
  };

  View.prototype.tabsHTML = function (book) {
    var kt = book.keytip, showTips = kt && !kt.tab;
    return XL.RIBBON.map(function (t) {
      return '<span class="xl-tab' + (t.id === book.ribbonTab ? ' on' : '') + (t.id === 'file' ? ' file' : '') + '">' + h(t.label) +
        (showTips ? '<b class="kt">' + t.tip + '</b>' : '') + '</span>';
    }).join('');
  };

  View.prototype.ribbonHTML = function (book) {
    var kt = book.keytip, tab = book.tabDef(book.ribbonTab), inTab = kt && kt.tab === tab.id;
    if (!tab.groups.length) return '<div class="xl-rempty">（このタブは練習対象外です）</div>';
    return tab.groups.map(function (g) {
      var items = g.items.map(function (it) {
        var tip = '';
        if (inTab && !kt.menu && it.tip.indexOf(kt.prefix) === 0) tip = '<b class="kt">' + it.tip + '</b>';
        var menu = '';
        if (inTab && kt.menu === it) {
          menu = '<div class="xl-menu">' + it.menu.map(function (m) {
            return '<div class="xl-mi' + (m.cmd ? '' : ' off') + '"><b class="kt in">' + m.tip + '</b>' + h(m.label) + '</div>';
          }).join('') + '</div>';
        }
        return '<div class="xl-btn' + (it.big ? ' big' : '') + (it.cmd || it.menu ? '' : ' off') + '">' +
          '<span class="ic ' + (it.cls || '') + '">' + h(it.icon || '') + '</span><span class="lb">' + h(it.label) + (it.menu ? ' ▾' : '') + '</span>' + tip + menu + '</div>';
      }).join('');
      return '<div class="xl-group"><div class="xl-items">' + items + '</div><div class="xl-glabel">' + h(g.label) + '</div></div>';
    }).join('');
  };

  View.prototype.fbarHTML = function (book) {
    var s = book.sh.sel, txt = book.mode === 'ready' ? book.raw(s.r, s.c) : book.edit.text;
    return '<span class="xl-name">' + XL.a1(s.r, s.c) + '</span><span class="xl-fx">' + (book.mode === 'ready' ? '' : '<i>✕</i><i>✓</i>') + '<i class="fx">fx</i></span>' +
      '<span class="xl-ftext">' + h(txt) + '</span>';
  };

  function rect(g, rows, cols, xs, ys, sh) {
    var i1 = -1, i2 = -1, j1 = -1, j2 = -1, i, j;
    for (i = 0; i < rows.length; i++) if (rows[i] >= g.r1 && rows[i] <= g.r2) { if (i1 < 0) i1 = i; i2 = i; }
    for (j = 0; j < cols.length; j++) if (cols[j] >= g.c1 && cols[j] <= g.c2) { if (j1 < 0) j1 = j; j2 = j; }
    if (i1 < 0 || j1 < 0) return null;
    return { x: xs[j1], y: ys[i1], w: xs[j2] + sh.width(cols[j2]) - xs[j1], h: ys[i2] + ROW_H - ys[i1],
      endVisible: rows[i2] === g.r2 && cols[j2] === g.c2, fullCol: g.r1 === 1 && g.r2 === MAXR, fullRow: g.c1 === 1 && g.c2 === MAXC };
  }

  View.prototype.gridHTML = function (book, opts, gw, gh) {
    var sh = book.sh, s = sh.sel, rows = book.visibleRows(), cols = book.visibleCols(sh.scrollC).cols;
    var xs = [], x = HEAD_W, ys = [], i, j, out = [];
    for (j = 0; j < cols.length; j++) { xs.push(x); x += sh.width(cols[j]); }
    for (i = 0; i < rows.length; i++) ys.push(ROW_H + i * ROW_H);
    var fr = sh.freeze ? sh.freeze.r : 0, fc = sh.freeze ? sh.freeze.c : 0;
    var gridC = sh.gridlines ? '#e1e1e1' : 'transparent';
    function bd(r, c) { var q = sh.get(r, c); return (q && q.fmt && q.fmt.bd) || null; }

    // 見出し
    out.push('<div class="hd corner" style="left:0;top:0;width:' + HEAD_W + 'px"></div>');
    for (j = 0; j < cols.length; j++) {
      var c = cols[j], cin = c >= s.c1 && c <= s.c2;
      var hidNext = sh.hiddenCols[c + 1] ? ' hidn' : '';
      out.push('<div class="hd ch' + (cin ? (s.fullCol ? ' full' : ' in') : '') + hidNext + (c === fc ? ' frz' : '') + '" style="left:' + xs[j] + 'px;top:0;width:' + sh.width(c) + 'px">' + XL.colName(c) + '</div>');
    }
    for (i = 0; i < rows.length; i++) {
      var r = rows[i], rin = r >= s.r1 && r <= s.r2;
      out.push('<div class="hd rh' + (rin ? (s.fullRow ? ' full' : ' in') : '') + (sh.hiddenRows[r + 1] ? ' hidn' : '') + (r === fr ? ' frz' : '') + '" style="left:0;top:' + ys[i] + 'px;width:' + HEAD_W + 'px">' + r + '</div>');
    }

    // セル
    var multi = book.isMulti();
    for (i = 0; i < rows.length; i++) {
      r = rows[i];
      var cover = 0; // 左のセルからあふれた文字がかぶっている幅
      for (j = 0; j < cols.length; j++) {
        c = cols[j];
        var cell = sh.get(r, c), w = sh.width(c), fmt = (cell && cell.fmt) || null, has = sh.has(r, c);
        var cls = 'c', st = 'left:' + xs[j] + 'px;top:' + ys[i] + 'px;width:' + w + 'px;', inner = '';
        var insel = r >= s.r1 && r <= s.r2 && c >= s.c1 && c <= s.c2, isActive = r === s.r && c === s.c;
        if (insel && multi && !isActive) cls += ' s';
        var fill = fmt && fmt.fill, rc = fill || gridC, bc = fill || gridC;
        var b0 = bd(r, c), bBelow = bd(r + 1, c), bRight = bd(r, c + 1);
        if ((b0 && b0.b) || (bBelow && bBelow.t)) bc = '#222';
        if ((b0 && b0.r) || (bRight && bRight.l)) rc = '#222';
        if (cover > 0 && !has) { rc = bc === '#222' ? rc : (rc === '#222' ? rc : 'transparent'); }
        var shadow = [];
        if (b0 && b0.t && (i === 0 || rows[i - 1] !== r - 1)) shadow.push('inset 0 1px 0 #222');
        if (b0 && b0.l && (j === 0 || cols[j - 1] !== c - 1)) shadow.push('inset 1px 0 0 #222');
        if (fill) st += 'background:' + fill + ';';
        st += 'border-right-color:' + rc + ';border-bottom-color:' + bc + ';';
        if (r === fr) st += 'border-bottom-color:#8a8a8a;';
        if (c === fc) st += 'border-right-color:#8a8a8a;';
        if (shadow.length) st += 'box-shadow:' + shadow.join(',') + ';';
        cover = Math.max(0, cover - w);
        if (has) {
          var v = book.value(r, c), text = book.display(r, c), isNum = typeof v === 'number', bold = !!(fmt && fmt.b);
          var al = (fmt && fmt.al) || (isNum ? 'r' : (typeof v === 'string' && /^#[A-Z0-9\/]+[!?]$/.test(v) ? 'c' : 'l'));
          var pad = 6, need = tw(text, bold) + pad, tcls = 't' + (bold ? ' b' : '') + (fmt && fmt.i ? ' i' : '') + (fmt && fmt.u ? ' u' : '');
          var hasFilter = sh.filter && sh.filter.r === r && c >= sh.filter.c1 && c <= sh.filter.c2;
          if (isNum && need > w) { text = new Array(Math.max(1, Math.floor((w - 4) / tw('#', bold))) + 1).join('#'); al = 'l'; }
          else if (!isNum && al === 'l' && need > w) {
            // 右の空セルへはみ出す
            var extra = need - w, jj = j + 1, room = 0;
            while (jj < cols.length && extra > room && !sh.has(r, cols[jj]) && cols[jj] === cols[jj - 1] + 1) { room += sh.width(cols[jj]); jj++; }
            if (room > 0 && !hasFilter) { cls += ' ov'; cover = Math.min(extra, room); if (rc !== '#222' && !fill) st += 'border-right-color:transparent;'; }
          }
          if (fmt && fmt.color) tcls += '" style="color:' + fmt.color;
          inner = '<span class="' + tcls + '">' + h(text).replace(/\n/g, ' ') + '</span>';
          cls += ' a' + al;
          if (hasFilter) inner += '<i class="flt">▾</i>';
        } else if (sh.filter && sh.filter.r === r && c >= sh.filter.c1 && c <= sh.filter.c2) inner = '<i class="flt">▾</i>';
        out.push('<div class="' + cls + '" style="' + st + '">' + inner + '</div>');
      }
    }

    // ウィンドウ枠固定の線
    if (fr) { var fi = rows.indexOf(fr); if (fi >= 0) out.push('<div class="frzline h" style="top:' + (ys[fi] + ROW_H - 1) + 'px"></div>'); }
    if (fc) { var fj = cols.indexOf(fc); if (fj >= 0) out.push('<div class="frzline v" style="left:' + (xs[fj] + sh.width(fc) - 1) + 'px"></div>'); }

    // 目標（ミッションのゴール位置）
    if (opts.ghost) {
      var gg = XL.parseRange(opts.ghost), gr = rect(gg, rows, cols, xs, ys, sh);
      if (gr) {
        var gy = gr.fullCol ? 0 : gr.y, gx = gr.fullRow ? 0 : gr.x;
        out.push('<div class="ghost" style="left:' + gx + 'px;top:' + gy + 'px;width:' + (gr.x + gr.w - gx) + 'px;height:' + (gr.y + gr.h - gy) + 'px"><em>目標</em></div>');
      }
    }
    // コピー範囲（点線）
    if (book.clip && book.clip.sheet === book.active) {
      var cr = rect(book.clip, rows, cols, xs, ys, sh);
      if (cr) out.push('<div class="ants" style="left:' + (cr.x - 1) + 'px;top:' + (cr.y - 1) + 'px;width:' + (cr.w + 1) + 'px;height:' + (cr.h + 1) + 'px"></div>');
    }
    // 数式の入力中に、矢印キーで指しているセル（点線）
    var pr0 = book.pointRange && book.pointRange();
    if (pr0) {
      var pr = rect(pr0, rows, cols, xs, ys, sh);
      if (pr) out.push('<div class="ants point" style="left:' + (pr.x - 1) + 'px;top:' + (pr.y - 1) + 'px;width:' + (pr.w + 1) + 'px;height:' + (pr.h + 1) + 'px"></div>');
    }
    // 選択枠
    var sr = rect(s, rows, cols, xs, ys, sh);
    if (sr) {
      out.push('<div class="selbox" style="left:' + (sr.x - 2) + 'px;top:' + (sr.y - 2) + 'px;width:' + (sr.w + 3) + 'px;height:' + (sr.h + 3) + 'px"></div>');
      if (sr.endVisible && book.mode === 'ready') out.push('<div class="handle" style="left:' + (sr.x + sr.w - 4) + 'px;top:' + (sr.y + sr.h - 4) + 'px"></div>');
    }
    // 入力中のセル
    if (book.mode !== 'ready') {
      var ai = rows.indexOf(s.r), aj = cols.indexOf(s.c);
      if (ai >= 0 && aj >= 0) {
        var e = book.edit, ew = Math.max(sh.width(s.c) + 1, tw(e.text) + 16);
        out.push('<div class="editbox" style="left:' + (xs[aj] - 1) + 'px;top:' + (ys[ai] - 1) + 'px;min-width:' + ew + 'px">' +
          h(e.text.slice(0, e.caret)) + '<i class="caret"></i>' + h(e.text.slice(e.caret)) + '</div>');
      }
    }
    return out.join('');
  };

  View.prototype.dialogHTML = function (book) {
    var d = book.dialog;
    if (!d || d.type === 'rename') return '';
    function radio(list, idx, tips) {
      return list.map(function (it, i) {
        return '<div class="dl-row' + (i === idx ? ' on' : '') + '"><span class="rd">' + (i === idx ? '◉' : '○') + '</span>' + h(it.label) +
          (tips && it.tip ? '（<u>' + it.tip + '</u>）' : '') + (it.sample ? '<span class="smp">例: ' + h(it.sample) + '</span>' : '') + '</div>';
      }).join('');
    }
    var foot = '<div class="dl-foot"><span class="dl-ok">OK <small>Enter</small></span><span class="dl-cancel">キャンセル <small>Esc</small></span></div>';
    if (d.type === 'palette') {
      return '<div class="dl palette"><div class="dl-title">塗りつぶしの色 <small>← → で選んで Enter（簡易版）</small></div><div class="sw-row">' +
        XL.PALETTE.map(function (p, i) { return '<span class="sw' + (i === d.idx ? ' on' : '') + (p.v ? '' : ' none') + '" style="background:' + (p.v || '#fff') + '" title="' + h(p.name) + '"></span>'; }).join('') +
        '</div><div class="sw-name">' + h(XL.PALETTE[d.idx].name) + '</div></div>';
    }
    if (d.type === 'format') {
      return '<div class="dl"><div class="dl-title">セルの書式設定 <small>（簡易版）</small></div>' +
        '<div class="dl-tabs"><span class="on">表示形式</span><span>配置</span><span>フォント</span><span>罫線</span><span>塗りつぶし</span></div>' +
        '<div class="dl-sub">分類（↑ ↓ で選択）</div>' + radio(XL.FORMAT_LIST, d.idx, false) + foot + '</div>';
    }
    if (d.type === 'pasteSpecial') return '<div class="dl"><div class="dl-title">形式を選択して貼り付け</div><div class="dl-sub">貼り付け（文字キーで選択）</div>' + radio(XL.PASTE_LIST, d.idx, true) + foot + '</div>';
    if (d.type === 'insert') return '<div class="dl"><div class="dl-title">挿入</div>' + radio(XL.INSERT_LIST, d.idx, true) + foot + '</div>';
    if (d.type === 'delete') return '<div class="dl"><div class="dl-title">削除</div>' + radio(XL.DELETE_LIST, d.idx, true) + foot + '</div>';
    return '';
  };

  View.prototype.sheetsHTML = function (book) {
    var d = book.dialog;
    return '<span class="nav">◀ ▶</span>' + book.sheets.map(function (sh, i) {
      var on = i === book.active;
      if (on && d && d.type === 'rename') return '<span class="st on ren"><span class="' + (d.fresh ? 'selall' : '') + '">' + h(d.text) + '</span><i class="caret"></i></span>';
      return '<span class="st' + (on ? ' on' : '') + '">' + h(sh.name) + '</span>';
    }).join('') + '<span class="plus">＋</span>';
  };

  View.prototype.statusHTML = function (book) {
    var left = book.mode === 'enter' ? (book.edit && book.edit.point ? '参照' : '入力') : book.mode === 'edit' ? '編集' : '準備完了';
    if (book.mode === 'ready' && book.clip) left = 'コピー先を選択し、Enter キーを押すか、貼り付けを選択します。';
    if (book.keytip) left = 'キーヒント表示中（Esc で戻る）';
    var st = book.stats(), right = '';
    if (st) {
      if (st.avg !== null) right += '<span>平均: ' + XL.formatValue(Math.round(st.avg * 100) / 100, { nf: 'comma', dec: Number.isInteger(st.avg) ? 0 : 1 }) + '</span>';
      right += '<span>データの個数: ' + st.count + '</span>';
      if (st.sum !== null) right += '<span>合計: ' + XL.formatValue(st.sum, { nf: 'comma', dec: Number.isInteger(st.sum) ? 0 : 2 }) + '</span>';
    }
    return '<span class="l">' + left + '</span><span class="r">' + right + '<span class="zoom">▭ ─●─ 100%</span></span>';
  };

  root.XLUI = { View: View, esc: h };
})(typeof window !== 'undefined' ? window : globalThis);
