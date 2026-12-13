/* ppt-ui.js — Deck の状態を PowerPoint 風の画面として描画する。キー入力は受け取らない（図形のクリックだけ onPick で知らせる） */
(function (root) {
  'use strict';
  var PP = root.PP, SW = PP.SW, SH = PP.SH;
  function h(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function n2(v) { return Math.round(v * 100) / 100; }
  function box(b) { return 'left:' + n2(b.x) + 'px;top:' + n2(b.y) + 'px;width:' + n2(b.w) + 'px;height:' + n2(b.h) + 'px;'; }
  var HANDLES = [[0, 0], [50, 0], [100, 0], [0, 50], [100, 50], [0, 100], [50, 100], [100, 100]];

  function textHTML(sh, ed, o) {
    if (!ed && !PP.hasText(sh)) return o.editor && PP.PROMPT[sh.kind] ? '<div class="pp-p ph">' + PP.PROMPT[sh.kind] + '</div>' : '';
    var bl = sh.kind === 'body';
    return sh.text.map(function (p, i) {
      var t;
      if (ed && ed.all) t = '<span class="selall">' + h(p.t) + '</span>' + (i === ed.p ? '<i class="caret"></i>' : '');
      else if (ed && i === ed.p) t = h(p.t.slice(0, ed.o)) + '<i class="caret"></i>' + h(p.t.slice(ed.o));
      else t = h(p.t);
      return '<div class="pp-p' + (bl ? ' bl lv' + p.lv : '') + '">' + (t || '&#8203;') + '</div>';
    }).join('');
  }
  function shapeHTML(deck, sh, o) {
    var st = sh.st, ed = o.editor && deck.mode === 'text' && deck.edit && deck.edit.id === sh.id ? deck.edit : null;
    var id = o.editor ? ' data-id="' + sh.id + '"' : '', rot = sh.rot ? 'transform:rotate(' + sh.rot + 'deg);' : '';
    if (sh.kind === 'line' || sh.kind === 'arrow')
      return '<div class="pp-sh ln' + (sh.kind === 'arrow' ? ' arrow' : '') + '"' + id + ' style="left:' + n2(sh.x) + 'px;top:' + n2(sh.y - 1.5) + 'px;width:' + n2(sh.w) + 'px;color:' + st.line + ';' + rot + '"><i></i></div>';
    var css = box(sh) + rot, cls = 'pp-sh ' + sh.kind + ' a' + (st.al || 'l');
    if (st.fill && st.fill !== 'none') css += 'background:' + st.fill + ';';
    if (sh.kind === 'chev') { var n = n2(Math.min(26, sh.h / 2)); css += 'clip-path:polygon(0 0,calc(100% - ' + n + 'px) 0,100% 50%,calc(100% - ' + n + 'px) 100%,0 100%,' + n + 'px 50%);'; }
    else if (st.line && st.line !== 'none') css += 'border:1.5px solid ' + st.line + ';';
    css += 'color:' + st.color + ';font-size:' + st.size + 'px;' + (st.b ? 'font-weight:700;' : '') + (st.i ? 'font-style:italic;' : '') + (st.u ? 'text-decoration:underline;' : '');
    if (o.editor && !ed && !PP.hasText(sh) && PP.PROMPT[sh.kind]) cls += ' empty';
    return '<div class="' + cls + '"' + id + ' style="' + css + '"><div class="tx">' + textHTML(sh, ed, o) + '</div></div>';
  }
  function selHTML(deck) {
    return deck.selUnits().map(function (u) {
      var one = u.ids.length === 1 ? deck.shape(u.ids[0]) : null, b = deck.bounds(u.ids), ln = one && (one.kind === 'line' || one.kind === 'arrow');
      var hs = (ln ? [[0, 50], [100, 50]] : HANDLES).map(function (p) { return '<i style="left:' + p[0] + '%;top:' + p[1] + '%"></i>'; }).join('');
      return '<div class="pp-sel' + (deck.mode === 'text' ? ' text' : '') + (ln ? ' ln' : '') + '" style="' + box(b) + (one && one.rot ? 'transform:rotate(' + one.rot + 'deg);' : '') + '">' + hs + '</div>';
    }).join('');
  }
  // o.k=縮尺 / o.editor=編集画面（選択枠・入力カーソル・目標の枠を描く。サムネイルと発表中は描かない）
  function slideHTML(deck, idx, o) {
    var s = deck.slides[idx], out = ['<div class="pp-slide' + (o.editor && deck.grid ? ' grid' : '') + '" style="transform:scale(' + o.k + ');--u:' + n2(1 / o.k) + 'px">'];
    s.shapes.forEach(function (sh) { out.push(shapeHTML(deck, sh, o)); });
    if (o.editor) {
      if (deck.guides) out.push('<div class="pp-guide h"></div><div class="pp-guide v"></div>');
      (o.ghost || []).forEach(function (g) { if (g.slide === undefined || g.slide === idx) out.push('<div class="ghost" style="' + box(g) + '"><em>' + h(g.label || '目標') + '</em></div>'); });
      out.push(selHTML(deck));
    }
    out.push('</div>');
    return out.join('');
  }

  function View(el) {
    this.el = el;
    el.innerHTML = '<div class="xl pp"><div class="xl-title"></div><div class="xl-tabs"></div><div class="xl-ribbon"></div>' +
      '<div class="pp-body"><div class="pp-thumbs"></div><div class="pp-canvas"><div class="pp-stage"></div><div class="xl-toast"></div></div></div>' +
      '<div class="xl-status"></div><div class="pp-show"></div></div>';
    this.q = function (c) { return el.querySelector(c); };
    this.onMouse = null; this.onPick = null;
    var self = this;
    el.addEventListener('mousedown', function (e) {
      e.preventDefault();
      var onSlide = e.target.closest && e.target.closest('.pp-canvas'), t = onSlide && e.target.closest('[data-id]');
      if (onSlide && self.onPick) self.onPick(t ? t.dataset.id : null, e.shiftKey || e.ctrlKey, e);
      else if (self.onMouse) self.onMouse(e);
    });
    el.addEventListener('contextmenu', function (e) { e.preventDefault(); });
  }

  View.prototype.render = function (deck, opts) {
    opts = opts || {};
    var win = this.q('.xl'), cv = this.q('.pp-canvas'), cw = cv.clientWidth || 900, ch = cv.clientHeight || 420;
    var k = Math.max(0.2, Math.min((cw - 30) / SW, (ch - 22) / SH));
    deck.view.scale = k;
    win.classList.toggle('mouse', !!opts.mouse);
    this.q('.xl-title').innerHTML = '<span class="xl-logo">▣</span><span class="xl-autosave">自動保存 <i></i></span>' +
      '<span class="xl-fname">' + h(deck.fileName) + (deck.saved ? ' <em>・保存済み</em>' : ' <em class="dirty">・未保存の変更あり</em>') + '</span><span class="xl-search">🔍 検索</span><span class="xl-win">— ▢ ✕</span>';
    this.q('.xl-tabs').innerHTML = this.tabsHTML(deck);
    this.q('.xl-ribbon').innerHTML = this.ribbonHTML(deck);
    var th = this.q('.pp-thumbs'), tw = Math.max(80, (th.clientWidth || 150) - 38);
    th.innerHTML = deck.slides.map(function (s, i) {
      return '<div class="pp-thumb' + (i === deck.cur ? ' on' : '') + '"><span class="n">' + (i + 1) + '</span><div class="mini" style="width:' + tw + 'px;height:' + n2(tw * SH / SW) + 'px">' + slideHTML(deck, i, { k: tw / SW }) + '</div></div>';
    }).join('');
    var on = th.querySelector('.pp-thumb.on');
    if (on) { if (on.offsetTop < th.scrollTop + 4) th.scrollTop = on.offsetTop - 8; else if (on.offsetTop + on.offsetHeight > th.scrollTop + th.clientHeight - 4) th.scrollTop = on.offsetTop + on.offsetHeight - th.clientHeight + 8; }
    var stage = this.q('.pp-stage');
    stage.style.width = n2(SW * k) + 'px'; stage.style.height = n2(SH * k) + 'px';
    stage.innerHTML = slideHTML(deck, deck.cur, { k: k, editor: true, ghost: opts.ghost });
    this.q('.xl-status').innerHTML = this.statusHTML(deck, k);
    var t = this.q('.xl-toast');
    if (deck.toast && !deck.show) { t.textContent = deck.toast.text; t.className = 'xl-toast show'; } else t.className = 'xl-toast';
    var sw = this.q('.pp-show');
    sw.className = 'pp-show' + (deck.show ? ' on' : '');
    sw.innerHTML = deck.show ? this.showHTML(deck, win.clientWidth || 1000, win.clientHeight || 560) : '';
  };

  View.prototype.tabsHTML = function (deck) {
    var kt = deck.keytip, tips = kt && !kt.tab;
    return PP.RIBBON.map(function (t) {
      return '<span class="xl-tab' + (t.id === deck.ribbonTab ? ' on' : '') + (t.id === 'file' ? ' file' : '') + '">' + h(t.label) + (tips ? '<b class="kt">' + t.tip + '</b>' : '') + '</span>';
    }).join('');
  };
  View.prototype.ribbonHTML = function (deck) {
    var kt = deck.keytip, tab = deck.tabDef(deck.ribbonTab), inTab = kt && kt.tab === tab.id;
    if (!tab.groups.length) return '<div class="xl-rempty">（このタブは練習対象外です）</div>';
    // 開いているメニュー。サブメニューが開いているあいだ、親のメニューのキーは効かないのでヒントを消す
    function menuHTML(list, isSub) {
      return '<div class="xl-menu' + (isSub ? ' sub' : '') + '">' + list.map(function (m) {
        var open = kt.sub === m;
        return '<div class="xl-mi' + (m.cmd || m.menu ? '' : ' off') + (m.sep ? ' sep' : '') + (open ? ' on' : '') + '"><b class="kt in' + (kt.sub && !isSub ? ' dim' : '') + '">' + m.tip + '</b>' + h(m.label) +
          (m.menu ? '<span class="arr">▸</span>' : '') + (open ? menuHTML(m.menu, true) : '') + '</div>';
      }).join('') + '</div>';
    }
    return tab.groups.map(function (g) {
      var items = g.items.map(function (it) {
        var tip = inTab && !kt.menu && it.tip.indexOf(kt.prefix) === 0 ? '<b class="kt">' + it.tip + '</b>' : '';
        return '<div class="xl-btn' + (it.big ? ' big' : '') + (it.cmd || it.menu ? '' : ' off') + '"><span class="ic ' + (it.cls || '') + '">' + h(it.icon || '') + '</span><span class="lb">' + h(it.label) + (it.menu ? ' ▾' : '') + '</span>' +
          tip + (inTab && kt.menu === it ? menuHTML(it.menu, false) : '') + '</div>';
      }).join('');
      return '<div class="xl-group"><div class="xl-items">' + items + '</div><div class="xl-glabel">' + h(g.label) + '</div></div>';
    }).join('');
  };
  View.prototype.statusHTML = function (deck, k) {
    var n = deck.selUnits().length, left = 'スライド ' + (deck.cur + 1) + ' / ' + deck.slides.length + '　　';
    if (deck.keytip) left += 'キーヒント表示中（Esc で戻る）';
    else if (deck.mode === 'text') left += '文字の編集中（Esc で図形の選択に戻る）';
    else left += n ? '図形を ' + n + ' つ選択中' : '図形は選んでいません';
    return '<span class="l">' + left + '</span><span class="r">' + (deck.guides ? '<span>ガイド</span>' : '') + (deck.grid ? '<span>グリッド線</span>' : '') + '<span>ノート</span><span class="zoom">▭ ─●─ ' + Math.round(k * 100) + '%</span></span>';
  };
  // スライド ショー（ウィンドウ全体を覆う）。左下の小さな表示は練習用の案内で、本物には出ない
  View.prototype.showHTML = function (deck, W, H) {
    var s = deck.show, k = Math.min(W / SW, H / SH), body;
    if (s.black) body = '<div class="blk ' + s.black + '"></div>';
    else if (s.end) body = '<div class="end">スライド ショーの最後です。次へ進むと終了します。</div>';
    else body = '<div class="pp-stage" style="left:' + n2((W - SW * k) / 2) + 'px;top:' + n2((H - SH * k) / 2) + 'px;width:' + n2(SW * k) + 'px;height:' + n2(SH * k) + 'px">' + slideHTML(deck, s.idx, { k: k }) + '</div>';
    return body + '<div class="info">スライド ショー　' + (s.end ? '最後まで来ました' : (s.idx + 1) + ' / ' + deck.slides.length) + (s.black ? '　' + (s.black === 'b' ? '黒い画面' : '白い画面') : '') + (s.num ? '　' + h(s.num) + ' → Enter で移動' : '') + '<span>Esc で終了</span></div>';
  };

  root.PPTUI = { View: View, slideHTML: slideHTML, esc: h };
})(typeof window !== 'undefined' ? window : globalThis);
