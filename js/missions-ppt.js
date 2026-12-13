/* missions-ppt.js — PowerPoint のショートカット図鑑と、場面つきの課題（ミッション）定義。形は missions-excel.js と同じ
   キー表記: {lbr} {rbr} は [ ]、{gt} {lt} は ＞ ＜（キーボード配列で場所が変わる）。打ち込む文字は半角英数だけ（日本語入力は使わない） */
(function (root) {
  'use strict';
  var PP = root.PP, KEYS = root.KEYS, W = PP.SW, H = PP.SH, N = PP.NUDGE;

  function RNG(seed) {
    var a = seed >>> 0;
    function next() { a |= 0; a = a + 0x6D2B79F5 | 0; var t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }
    return {
      next: next,
      int: function (lo, hi) { return lo + Math.floor(next() * (hi - lo + 1)); },
      pick: function (arr) { return arr[Math.floor(next() * arr.length)]; },
      shuffle: function (arr) { var o = arr.slice(); for (var i = o.length - 1; i > 0; i--) { var j = Math.floor(next() * (i + 1)); var t = o[i]; o[i] = o[j]; o[j] = t; } return o; }
    };
  }

  // ---------- スライドの素材 ----------
  var FLOW = ['現状分析', '課題整理', '施策立案', '実行計画', '効果検証', '定着支援'];
  var PLAN = ['新規開拓', '単価向上', '解約防止', '原価低減', '業務効率化', '人材育成'];
  var KPI = ['売上', '粗利', '客数', '客単価', '解約率', '在庫日数'];
  var HEADS = ['進め方', '全体像', '重点施策', '体制', 'スケジュール', '論点'];
  var LINES = [['市場は年 5% で拡大', '伸びているのは法人向け', '競合は 3 社に集約', '価格では勝てない'], ['売上は前年比 +8%', '客数が 12% 増えた', '客単価は横ばい', '粗利率は 2 pt 悪化'], ['第 1 四半期に要件を固める', '現場ヒアリングは 10 部門', '第 2 四半期に試験導入', '下期から全社展開']];
  var FILES = ['提案書_ドラフト.pptx', '中間報告_v2.pptx', 'キックオフ資料.pptx', '役員報告_0412.pptx', '施策一覧_共有用.pptx'];
  var WHO = ['マネージャー', '先輩', 'クライアント担当', '自分メモ'];
  var EMPH = { fill: '#1f3a7a', line: '#1f3a7a', color: '#ffffff', size: 20, al: 'c', b: true };
  var NOTE = { fill: '#fff2b3', line: '#d9b100', color: '#5a4700', size: 16, al: 'c' };
  var PANEL = { fill: '#e9edf4', line: '#aab4c6', color: '#1c2540', size: 18, al: 'c' };

  function base(d, t) { return d.add({ kind: 'title', x: 48, y: 22, w: 864, h: 56, text: t, st: { size: 26 } }); }
  function newSlide(d) { d.slides.push({ shapes: [] }); d.cur = d.slides.length - 1; }
  // 横一列の箱。o.dx / o.dy で 1 つずつずらせる
  function row(d, labels, o) {
    o = o || {}; var w = o.w || 156, h = o.h || 72, gap = o.gap === undefined ? 36 : o.gap, n = labels.length;
    var x0 = o.x === undefined ? Math.round((W - (n * w + (n - 1) * gap)) / 2 / N) * N : o.x, y = o.y === undefined ? 228 : o.y;
    return labels.map(function (t, i) { return d.add({ kind: o.kind || 'rect', x: x0 + i * (w + gap) + (o.dx ? o.dx[i] : 0), y: y + (o.dy ? o.dy[i] : 0), w: o.ws ? o.ws[i] : w, h: o.hs ? o.hs[i] : h, text: t, st: Object.assign({ size: 20 }, o.st || {}) }); });
  }
  // 縦に積んだ箱
  function stack(d, labels, o) {
    o = o || {}; var w = o.w || 300, h = o.h || 60, gap = o.gap === undefined ? 24 : o.gap, x = o.x === undefined ? 330 : o.x, y0 = o.y === undefined ? 108 : o.y;
    return labels.map(function (t, i) { return d.add({ kind: o.kind || 'rect', x: x + (o.dx ? o.dx[i] : 0), y: y0 + i * (h + gap) + (o.dy ? o.dy[i] : 0), w: o.ws ? o.ws[i] : w, h: h, text: t, st: Object.assign({ size: 20 }, o.st || {}) }); });
  }
  function slides(d, rng, n) {
    var heads = rng.shuffle(HEADS);
    for (var i = 0; i < n; i++) { if (i) newSlide(d); base(d, (i + 1) + '. ' + heads[i % heads.length]); row(d, rng.shuffle(i % 2 ? PLAN : FLOW).slice(0, 3), { y: 228 }); }
    d.cur = 0;
  }
  function bodyEdit(d, lines, k) {
    var b = d.add({ kind: 'body', x: 60, y: 96, w: 840, h: 400, text: lines, st: { size: 24 } });
    d.enterText(b.id, false); d.edit.p = k; d.edit.o = b.text[k].t.length;
    return b;
  }
  function offsets(rng, n, list) { return rng.shuffle(list).slice(0, n); }

  // ---------- ゴール判定の部品（元に戻す操作で図形の実体は入れ替わるので、必ず id で引き直す） ----------
  function ready(d) { return d.mode === 'ready' && !d.keytip && !d.show; }
  function eq(a, b) { return Math.abs(a - b) < 0.02; }
  function G(d, id) { return d.shape(id, true); }
  function ids(list) { return list.map(function (s) { return s.id; }); }
  function low(s) { return String(s).trim().toLowerCase(); }
  function selIs(d, idl) { return ready(d) && d.sel.length === idl.length && idl.every(function (id) { return d.sel.indexOf(id) >= 0; }); }
  function posIs(d, id, x, y) { var s = G(d, id); return !!s && eq(s.x, x) && eq(s.y, y); }
  function sizeIs(d, id, w, h) { var s = G(d, id); return !!s && eq(s.w, w) && eq(s.h, h); }
  function rectOf(s, label) { return { x: s.x, y: s.y, w: s.w, h: s.h, label: label }; }
  function now(d, idl) { return idl.map(function (id) { return G(d, id); }); }
  function allEq(list, fn) { return list.every(function (s) { return eq(fn(s), fn(list[0])); }); }
  // すき間がすべて同じ（重なっていない）か
  function gapsEq(list, axis) {
    var P = axis === 'h' ? 'x' : 'y', S = axis === 'h' ? 'w' : 'h', bs = list.slice().sort(function (a, b) { return a[P] - b[P]; }), g0 = bs[1][P] - bs[0][P] - bs[0][S];
    for (var i = 1; i < bs.length - 1; i++) if (Math.abs(bs[i + 1][P] - bs[i][P] - bs[i][S] - g0) > 0.05) return false;
    return g0 > 0;
  }
  function span(list) { var x1 = Math.min.apply(null, list.map(function (s) { return s.x; })), x2 = Math.max.apply(null, list.map(function (s) { return s.x + s.w; })), y1 = Math.min.apply(null, list.map(function (s) { return s.y; })), y2 = Math.max.apply(null, list.map(function (s) { return s.y + s.h; })); return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 }; }
  function sameG(list) { return !!list[0].g && list.every(function (s) { return s.g === list[0].g; }); }
  function zIds(d) { return d.slide.shapes.map(function (s) { return s.id; }).join(','); }
  function titleOf(d, i) { var t = d.slides[i] && d.slides[i].shapes.filter(function (s) { return s.kind === 'title'; })[0]; return t ? PP.plain(t) : ''; }

  // ---------- 項目定義 ----------
  var LEVELS = [
    { id: 1, name: '選ぶ・動かす', sub: 'マウスでつまむ前に、キーで選んで、キーで位置を決める' },
    { id: 2, name: '複製と編集', sub: '同じ形を増やす・戻す・ほかのスライドへ写す' },
    { id: 3, name: '文字', sub: '箱の中の文字を入れて、整える' },
    { id: 4, name: 'グループと重なり', sub: 'まとめる・前後を入れ替える・回す' },
    { id: 5, name: 'Alt で配置', sub: 'Alt → H → G → A。揃える・等間隔を、マウスなしで' },
    { id: 6, name: 'スライドと発表', sub: 'スライドを増やす・めくる・発表する' },
    { id: 7, name: '実戦コンボ', sub: '覚えた技をつなげて、スライドを仕上げる' }
  ];
  var ITEMS = [];
  function item(o) { ITEMS.push(o); }
  function M(o) { o.file = o.file || null; return o; }

  // ===== Lv1 選ぶ・動かす =====
  item({ id: 'p.tab', level: 1, title: '次の図形を選ぶ', keys: ['Tab'], mouse: 3,
    what: 'スライドの図形を、重なりの奥（先に置いたもの）から順に 1 つずつ選ぶ。Shift + Tab で逆回り。',
    when: '小さい図形や、重なって掴みにくい図形を選ぶとき。マウスで狙うより確実。',
    tip: 'タイトルの枠も順番に入る。何も選んでいないときの Tab は、いちばん奥の図形から。',
    variants: [
      function (rng) { var bs, k; return M({ prompt: '', keys: ['Tab'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.shuffle(FLOW).slice(0, 4); bs = ids(row(d, L, { w: 150, gap: 30 })); k = rng.int(0, 2); d.select([bs[k]]);
          this.prompt = '次は<b>「' + L[k + 1] + '」の箱</b>を直したい。いま選んでいるのは左隣。マウスに触らずに選び直して。'; this.ghost = [rectOf(G(d, bs[k + 1]), 'これを選ぶ')]; },
        goal: function (d) { return selIs(d, [bs[k + 1]]); } }); },
      function (rng) { var bs, k; return M({ prompt: '', keys: ['Shift+Tab'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.shuffle(PLAN).slice(0, 4); bs = ids(row(d, L, { w: 150, gap: 30 })); k = rng.int(1, 3); d.select([bs[k]]);
          this.prompt = '行きすぎた。<b>1 つ前の「' + L[k - 1] + '」</b>を選び直して。'; this.ghost = [rectOf(G(d, bs[k - 1]), 'これを選ぶ')]; },
        goal: function (d) { return selIs(d, [bs[k - 1]]); } }); },
      function (rng) { var bs; return M({ prompt: '', keys: ['Tab*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.shuffle(KPI).slice(0, 4); bs = ids(row(d, L, { w: 150, gap: 30 })); d.select([bs[0]]);
          this.prompt = '左端の箱を選んでいる。<b>2 つ先の「' + L[2] + '」</b>まで選択を送って。'; this.ghost = [rectOf(G(d, bs[2]), 'これを選ぶ')]; },
        goal: function (d) { return selIs(d, [bs[2]]); } }); }
    ] });
  item({ id: 'p.nudge', level: 1, title: '矢印キーで動かす', keys: ['{arrow}'], mouse: 5,
    what: '選んだ図形を、矢印キー 1 回で 1 目盛りずつ動かす。',
    when: 'あと少しだけ位置を直したいとき。マウスで引くと縦にも横にもぶれるが、矢印なら一方向にだけ動く。',
    tip: 'この道場では 1 回 = 6 pt。本物の動く幅は、グリッドの設定で変わる。',
    variants: [
      function (rng) { var id, tx, ty; return M({ prompt: '選んでいる箱だけ<b>左にずれている</b>。右へ 3 回分動かして、枠の位置にそろえて。', keys: ['Right*3'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }), k = rng.int(0, 2); id = bs[k].id; tx = bs[k].x; ty = bs[k].y; this.ghost = [rectOf(bs[k], 'ここへ')]; bs[k].x -= 3 * N; d.select([id]); },
        goal: function (d) { return ready(d) && posIs(d, id, tx, ty); } }); },
      function (rng) { var id, tx, ty; return M({ prompt: '選んでいる箱が<b>少し上に浮いている</b>。下へ 2 回分動かして、列にそろえて。', keys: ['Down*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(PLAN).slice(0, 4), { w: 150, gap: 30 }), k = rng.int(0, 3); id = bs[k].id; tx = bs[k].x; ty = bs[k].y; this.ghost = [rectOf(bs[k], 'ここへ')]; bs[k].y -= 2 * N; d.select([id]); },
        goal: function (d) { return ready(d) && posIs(d, id, tx, ty); } }); },
      function (rng) { var id, tx, ty; return M({ prompt: '付箋が箱にかぶっている。<b>左へ 2 回、上へ 2 回</b>動かして、枠の位置へ。', keys: ['Left*2', 'Up*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(KPI).slice(0, 3), { y: 270 }); var s = d.add({ kind: 'rect', x: 696, y: 132, w: 168, h: 54, text: '要確認', st: NOTE }); id = s.id; tx = s.x; ty = s.y; this.ghost = [rectOf(s, 'ここへ')]; s.x += 2 * N; s.y += 2 * N; d.select([id]); },
        goal: function (d) { return ready(d) && posIs(d, id, tx, ty); } }); }
    ] });
  item({ id: 'p.fine', level: 1, title: '少しだけ動かす（微調整）', keys: ['Ctrl+{arrow}'], mouse: 6,
    what: 'Ctrl を押しながら矢印キーで、ごく小さく動かす。',
    when: 'ほかの図形とわずかにずれているとき。普通の矢印では行きすぎる場面で使う。',
    tip: 'この道場では 1 回 = 1 pt。',
    variants: [
      function (rng) { var id, tx, ty; return M({ prompt: '選んでいる箱が、ほんの少しだけ<b>下にずれている</b>。細かく 2 回分、上へ。', keys: ['Ctrl+Up*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }), k = rng.int(0, 2); id = bs[k].id; tx = bs[k].x; ty = bs[k].y; this.ghost = [rectOf(bs[k], 'ここへ')]; bs[k].y += 2; d.select([id]); },
        goal: function (d) { return ready(d) && posIs(d, id, tx, ty); } }); },
      function (rng) { var id, tx, ty; return M({ prompt: '選んでいる箱が、ほんの少しだけ<b>左に寄っている</b>。細かく 3 回分、右へ。', keys: ['Ctrl+Right*3'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = stack(d, rng.shuffle(PLAN).slice(0, 4)), k = rng.int(0, 3); id = bs[k].id; tx = bs[k].x; ty = bs[k].y; this.ghost = [rectOf(bs[k], 'ここへ')]; bs[k].x -= 3; d.select([id]); },
        goal: function (d) { return ready(d) && posIs(d, id, tx, ty); } }); }
    ] });
  item({ id: 'p.resize', level: 1, title: 'キーで大きさを変える', keys: ['Shift+{arrow}'], mouse: 6,
    what: 'Shift を押しながら矢印キーで、図形を伸び縮みさせる。→ で幅が広がり、↑ で高さが増える（← と ↓ は縮む）。',
    when: '箱の幅や高さを、ほかの箱とそろえたいとき。',
    tip: '図形の中心は動かず、両側に伸び縮みする。',
    variants: [
      function (rng) { var id, w, h; return M({ prompt: '選んでいる箱だけ<b>幅が狭い</b>。ほかと同じ幅まで広げて（3 回分）。', keys: ['Shift+Right*3'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = stack(d, rng.shuffle(FLOW).slice(0, 4)), k = rng.int(0, 3), s = bs[k]; id = s.id; w = s.w; h = s.h; this.ghost = [rectOf(s, 'この幅に')]; s.w -= 3 * N; s.x += 1.5 * N; d.select([id]); },
        goal: function (d) { return ready(d) && sizeIs(d, id, w, h); } }); },
      function (rng) { var id, w, h; return M({ prompt: '文字が増えるので、選んでいる箱を<b>縦に 2 回分</b>高くして。', keys: ['Shift+Up*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54 }), k = rng.int(0, 2), s = bs[k]; id = s.id; w = s.w; h = s.h + 2 * N; this.ghost = [{ x: s.x, y: s.y - N, w: w, h: h, label: 'この高さに' }]; d.select([id]); },
        goal: function (d) { return ready(d) && sizeIs(d, id, w, h); } }); },
      function (rng) { var id, w, h; return M({ prompt: '選んでいる箱が<b>横に長すぎる</b>。2 回分、幅を縮めて。', keys: ['Shift+Left*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = stack(d, rng.shuffle(KPI).slice(0, 3), { gap: 36 }), k = rng.int(0, 2), s = bs[k]; id = s.id; w = s.w; h = s.h; this.ghost = [rectOf(s, 'この幅に')]; s.w += 2 * N; s.x -= N; d.select([id]); },
        goal: function (d) { return ready(d) && sizeIs(d, id, w, h); } }); }
    ] });
  item({ id: 'p.selall', level: 1, title: 'スライドの図形をすべて選ぶ', keys: ['Ctrl+A'], mouse: 4,
    what: 'いま開いているスライドの図形を、全部まとめて選ぶ。',
    when: '図全体を動かす・まとめてグループにする・一度に書式を変えるとき。',
    variants: [
      function (rng) { var n; return M({ prompt: 'この図をまるごと動かしたい。まず<b>全部の図形</b>を選んで。', keys: ['Ctrl+A'],
        setup: function (d) { row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 30, y: 180 }); d.add({ kind: 'rect', x: 132, y: 300, w: 690, h: 54, text: '全社プロジェクト', st: PANEL }); n = d.slide.shapes.length; },
        goal: function (d) { return ready(d) && d.sel.length === n && d.slide.shapes.length === n; } }); },
      function (rng) { var idl, ys; return M({ prompt: '図が全体に上へ寄っている。<b>全部まとめて、下へ 2 回分</b>動かして。', keys: ['Ctrl+A', 'Down*2'],
        setup: function (d) { var bs = row(d, rng.shuffle(PLAN).slice(0, 3), { y: 120, gap: 54 }); bs.push(d.add({ kind: 'rect', x: 162, y: 228, w: 630, h: 54, text: '共通の土台', st: PANEL })); idl = ids(bs); ys = bs.map(function (s) { return s.y + 2 * N; });
          this.ghost = [{ x: 150, y: 120 + 2 * N, w: 660, h: 162, label: 'ここへ' }]; },
        goal: function (d) { return ready(d) && now(d, idl).every(function (s, i) { return !!s && eq(s.y, ys[i]); }); } }); }
    ] });
  item({ id: 'p.esc', level: 1, title: '選択を外す / 文字の編集を抜ける', keys: ['Esc'], mouse: 3,
    what: '図形を選んでいるときは選択を外す。文字の編集中なら、図形そのものを選んだ状態に戻る。',
    when: '文字を打ち終えて、その箱ごと動かしたり複製したりしたいとき。マウスで枠線を狙わなくていい。',
    tip: '「文字を編集中」と「図形を選択中」では、同じキーでも効き方が変わる。迷ったら Esc で図形の選択に戻る。',
    variants: [
      function (rng) { var id; return M({ prompt: '文字は打ち終えた。このあと箱ごと動かしたいので、<b>箱そのものを選んだ状態</b>に戻して。', keys: ['Esc'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }); id = bs[rng.int(0, 2)].id; d.enterText(id, false); },
        goal: function (d) { return selIs(d, [id]); } }); },
      function (rng) { return M({ prompt: '図形を選んだままになっている。うっかり動かさないよう、<b>選択を外して</b>。', keys: ['Esc'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(PLAN).slice(0, 4), { w: 150, gap: 30 }); d.select(ids(bs).slice(0, rng.int(2, 4))); },
        goal: function (d) { return ready(d) && d.sel.length === 0; } }); }
    ] });
  item({ id: 'p.delete', level: 1, title: '図形を消す', keys: ['Delete'], mouse: 3,
    what: '選んでいる図形を消す。',
    when: '下書きのメモや、要らなくなった図形を片付けるとき。',
    tip: '文字の編集中に押すと、消えるのは文字だけ。図形ごと消すなら、先に Esc で図形の選択に戻る。',
    variants: [
      function (rng) { var id, n; return M({ prompt: '選んでいる<b>下書きのメモ</b>はもう要らない。消して。', keys: ['Delete'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }); id = d.add({ kind: 'rect', x: 660, y: 120, w: 216, h: 54, text: 'あとで数字を確認', st: NOTE }).id; n = d.slide.shapes.length; d.select([id]); },
        goal: function (d) { return ready(d) && !G(d, id) && d.slide.shapes.length === n - 1; } }); },
      function (rng) { var id, n; return M({ prompt: 'いま選んでいる箱の<b>次に置いたメモ</b>（黄色）が要らない。選び直して、消して。', keys: ['Tab', 'Delete'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(KPI).slice(0, 3), { gap: 54 }); id = d.add({ kind: 'rect', x: 366, y: 336, w: 228, h: 54, text: '仮の数字', st: NOTE }).id; n = d.slide.shapes.length; d.select([bs[2].id]); },
        goal: function (d) { return ready(d) && !G(d, id) && d.slide.shapes.length === n - 1; } }); }
    ] });

  // ===== Lv2 複製と編集 =====
  item({ id: 'p.dup', level: 2, title: '図形を複製する', keys: ['Ctrl+D'], mouse: 6,
    what: '選んだ図形を、少しずらした位置にもう 1 つ作る。コピーと貼り付けを 1 回で済ませる。',
    when: '同じ形の箱や矢印を増やすとき。大きさも書式もそろったまま増える。',
    variants: [
      function (rng) { var t, n; return M({ prompt: '同じ箱が<b>もう 1 つ</b>要る。複製して。', keys: ['Ctrl+D'],
        setup: function (d) { base(d, rng.pick(HEADS)); t = rng.pick(FLOW); var s = d.add({ kind: 'round', x: 120, y: 204, w: 216, h: 96, text: t, st: { size: 22 } }); n = d.slide.shapes.length; d.select([s.id]); },
        goal: function (d) { return ready(d) && d.slide.shapes.length === n + 1 && d.slide.shapes.filter(function (s) { return PP.plain(s) === t; }).length === 2; } }); },
      function (rng) { var n; return M({ prompt: '工程をつなぐ<b>矢印がもう 1 本</b>要る。複製して。', keys: ['Ctrl+D'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 90 }); var a = d.add({ kind: 'arrow', x: 303, y: 264, w: 72 }); n = d.slide.shapes.length; d.select([a.id]); },
        goal: function (d) { return ready(d) && d.slide.shapes.length === n + 1 && d.slide.shapes.filter(function (s) { return s.kind === 'arrow'; }).length === 2; } }); }
    ] });
  item({ id: 'p.duprepeat', level: 2, title: '同じ間隔で増やす', keys: ['Ctrl+D', '…', 'Ctrl+D'], mouse: 14, requires: ['p.dup'],
    what: '1 つ複製して位置を決めたあと、続けて Ctrl + D を押すと、同じ向き・同じ間隔で次々に増える。',
    when: '工程の箱や目盛りを、等間隔に並べて作るとき。',
    tip: '途中でほかの図形を選ぶと、間隔の記憶は消える。本物では複製のずれ幅が違うので、2 つ目の位置は目で合わせる。',
    variants: [
      function (rng) { var x0, y0, dx; return M({ prompt: '2 つ目まで置いた。<b>同じ間隔であと 2 つ</b>、右へ増やして。', keys: ['Ctrl+D*2'],
        setup: function (d) { base(d, 'スケジュール'); x0 = 84; y0 = 228; dx = rng.pick([186, 192, 198]); var a = d.add({ kind: 'chev', x: x0, y: y0, w: 168, h: 66, text: 'Phase' }); d.select([a.id]); d.cmd('duplicate'); var b = d.shape(d.sel[0]); b.x = x0 + dx; b.y = y0;
          this.ghost = [2, 3].map(function (i) { return { x: x0 + i * dx, y: y0, w: 168, h: 66, label: 'ここにも' }; }); },
        goal: function (d) { var cs = d.slide.shapes.filter(function (s) { return s.kind === 'chev'; }).sort(function (p, q) { return p.x - q.x; }); return ready(d) && cs.length === 4 && cs.every(function (s, i) { return eq(s.x, x0 + i * dx) && eq(s.y, y0); }); } }); },
      function (rng) { var x0, y0; return M({ prompt: 'ページ位置を示す<b>点を 4 つ</b>、同じ間隔で横に並べたい。1 つ複製して位置を決めたら、あとは複製を繰り返すだけ。', keys: ['Ctrl+D', 'Up*3', 'Right*5', 'Ctrl+D*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); x0 = rng.pick([360, 372, 384]); y0 = 330; var a = d.add({ kind: 'oval', x: x0, y: y0, w: 36, h: 36, st: { fill: '#2f5fc4', line: 'none' } }); d.select([a.id]);
          this.ghost = [1, 2, 3].map(function (i) { return { x: x0 + i * 48, y: y0, w: 36, h: 36, label: i === 1 ? '2 つ目はここ' : '' }; }); },
        goal: function (d) { var cs = d.slide.shapes.filter(function (s) { return s.kind === 'oval'; }).sort(function (p, q) { return p.x - q.x; }); return ready(d) && cs.length === 4 && cs.every(function (s, i) { return eq(s.x, x0 + i * 48) && eq(s.y, y0); }); } }); }
    ] });
  item({ id: 'p.undo', level: 2, title: '元に戻す', keys: ['Ctrl+Z'], mouse: 4,
    what: '直前の操作を取り消す。押すたびに 1 つずつさかのぼる。',
    when: 'うっかり動かした・消した・大きさを変えてしまったとき。直そうとせず、まず戻す。',
    variants: [
      function (rng) { var id, x, y; return M({ prompt: 'うっかり<b>箱を動かしてしまった</b>。元の位置に戻して。', keys: ['Ctrl+Z'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }), s = bs[rng.int(0, 2)]; id = s.id; x = s.x; y = s.y; this.ghost = [rectOf(s, '元の位置')]; d.select([id]); d.cmd('nudge', { dx: rng.pick([48, -42, 66]), dy: rng.pick([36, 54]) }); this.keepUndo = true; },
        goal: function (d) { return ready(d) && posIs(d, id, x, y); } }); },
      function (rng) { var id; return M({ prompt: '間違えて<b>箱を 1 つ消してしまった</b>。元に戻して。', keys: ['Ctrl+Z'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(PLAN).slice(0, 4), { w: 150, gap: 30 }), s = bs[rng.int(0, 3)]; id = s.id; this.ghost = [rectOf(s, 'ここにあった')]; d.select([id]); d.cmd('delete'); this.keepUndo = true; },
        goal: function (d) { return ready(d) && !!G(d, id); } }); },
      function (rng) { var id, x, y, w, h; return M({ prompt: '触っているうちに、箱の<b>大きさも位置も</b>変わってしまった。2 つ前の状態まで戻して。', keys: ['Ctrl+Z*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(KPI).slice(0, 3), { gap: 54 }), s = bs[rng.int(0, 2)]; id = s.id; x = s.x; y = s.y; w = s.w; h = s.h; this.ghost = [rectOf(s, '元の形')]; d.select([id]); d.cmd('resize', { dw: 48, dh: 0 }); d.cmd('nudge', { dx: 0, dy: 48 }); this.keepUndo = true; },
        goal: function (d) { return ready(d) && posIs(d, id, x, y) && sizeIs(d, id, w, h); } }); }
    ] });
  item({ id: 'p.redo', level: 2, title: 'やり直す（戻しすぎたとき）', keys: ['Ctrl+Y'], mouse: 4, requires: ['p.undo'],
    what: 'Ctrl + Z で取り消した操作を、もう一度やり直す。',
    when: '戻しすぎたとき。戻す前と見比べたいときにも使う。',
    variants: [
      function (rng) { var id, x, y; return M({ prompt: '1 つ戻したが、<b>さっきの移動は合っていた</b>。戻す前の状態にして。', keys: ['Ctrl+Y'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }), s = bs[rng.int(0, 2)]; id = s.id; d.select([id]); d.cmd('nudge', { dx: 0, dy: rng.pick([60, 78, 96]) }); x = s.x; y = s.y; this.ghost = [rectOf(s, '動かした先')]; d.undo(); this.keepUndo = true; },
        goal: function (d) { return ready(d) && posIs(d, id, x, y); } }); }
    ] });
  item({ id: 'p.copyslide', level: 2, title: '別のスライドの同じ位置に貼る', keys: ['Ctrl+C', 'PageDown', 'Ctrl+V'], mouse: 9,
    what: 'コピーした図形は、別のスライドでは元と同じ位置に貼り付く。',
    when: '「社外秘」の印やページの決まりごとを、ほかのスライドにも同じ場所で入れたいとき。',
    tip: '同じスライドの中で貼ると、少しずれた位置に入る（重なって見失わないため）。',
    variants: [
      function (rng) { var t = '社外秘', x, y; function has(sl) { return sl.shapes.some(function (s) { return PP.plain(s) === t && eq(s.x, x) && eq(s.y, y); }); } return M({ prompt: '選んでいる<b>「社外秘」の印</b>を、次のスライドにも同じ位置で入れて。', keys: ['Ctrl+C', 'PageDown', 'Ctrl+V'],
        setup: function (d) { slides(d, rng, 2); d.cur = 0; var s = d.add({ kind: 'rect', x: 786, y: 28, w: 120, h: 40, text: t, st: { fill: '#ffffff', line: '#c2362b', color: '#c2362b', size: 18, b: true } }); x = s.x; y = s.y; d.select([s.id]); },
        goal: function (d) { return ready(d) && has(d.slides[0]) && has(d.slides[1]); } }); },
      function (rng) { var t = 'Draft', x, y; function has(sl) { return sl.shapes.filter(function (s) { return PP.plain(s) === t && eq(s.x, x) && eq(s.y, y); }).length === 1; } return M({ prompt: '選んでいる<b>「Draft」の印</b>を、2 枚目と 3 枚目にも同じ位置で入れて。', keys: ['Ctrl+C', 'PageDown', 'Ctrl+V', 'PageDown', 'Ctrl+V'],
        setup: function (d) { slides(d, rng, 3); d.cur = 0; var s = d.add({ kind: 'rect', x: 798, y: 28, w: 108, h: 40, text: t, st: { fill: '#ffffff', line: '#8992a0', color: '#5b6472', size: 18, i: true } }); x = s.x; y = s.y; d.select([s.id]); },
        goal: function (d) { return ready(d) && d.slides.every(has); } }); }
    ] });
  item({ id: 'p.fmtcopy', level: 2, title: '書式だけをコピーして貼る', keys: ['Ctrl+Shift+C', '…', 'Ctrl+Shift+V'], mouse: 8,
    what: '図形の見た目（塗り・枠線・文字の書式）だけを写し取り、別の図形に貼る。中の文字は変わらない。',
    when: '強調した箱と同じ見た目に、ほかの箱もそろえたいとき。',
    tip: '一度コピーした書式は、何度でも続けて貼れる。',
    variants: [
      function (rng) { var a, b; return M({ prompt: '選んでいる<b>濃い色の箱と同じ見た目</b>を、右隣の箱にも付けて。文字はそのまま。', keys: ['Ctrl+Shift+C', 'Tab', 'Ctrl+Shift+V'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 30 }), k = rng.int(0, 2); bs[k].st = JSON.parse(JSON.stringify(EMPH)); a = bs[k].id; b = bs[k + 1].id; d.select([a]); this.ghost = [rectOf(bs[k + 1], 'ここに貼る')]; },
        goal: function (d) { return ready(d) && JSON.stringify(G(d, b).st) === JSON.stringify(EMPH) && JSON.stringify(G(d, a).st) === JSON.stringify(EMPH); } }); },
      function (rng) { var bs; return M({ prompt: '選んでいる<b>濃い色の箱と同じ見た目</b>を、右の 2 つにも付けて。', keys: ['Ctrl+Shift+C', 'Tab', 'Ctrl+Shift+V', 'Tab', 'Ctrl+Shift+V'],
        setup: function (d) { base(d, rng.pick(HEADS)); var r = row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54 }); r[0].st = JSON.parse(JSON.stringify(EMPH)); bs = ids(r); d.select([bs[0]]); this.ghost = [rectOf(r[1], 'ここと'), rectOf(r[2], 'ここ')]; },
        goal: function (d) { return ready(d) && now(d, bs).every(function (s) { return JSON.stringify(s.st) === JSON.stringify(EMPH); }); } }); }
    ] });
  item({ id: 'p.save', level: 2, title: '上書き保存', keys: ['Ctrl+S'], mouse: 4,
    what: 'いまの状態をファイルに保存する。',
    when: '区切りのたびに。人に見せる前・席を立つ前・大きく直す前。',
    variants: [
      function (rng) { return M({ prompt: 'ここまでの直しを<b>保存</b>しておいて。', keys: ['Ctrl+S'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 30 }); this.dirty = true; },
        goal: function (d) { return d.saved && d.saveCount > 0; } }); }
    ] });

  // ===== Lv3 文字 =====
  var SWAP = [['Q2', 'Q3'], ['2025', '2026'], ['v1', 'v2'], ['Plan A', 'Plan B'], ['Step 1', 'Step 2']];
  var TSWAP = [['Agenda', 'Summary'], ['Draft', 'Final'], ['Plan', 'Result']];
  var ADD = [['FY', '26'], ['Q', '4'], ['No.', '3'], ['Step ', '2'], ['Phase ', '3']];
  item({ id: 'p.enter', level: 3, title: '図形の文字を打ち替える', keys: ['Enter', '…', 'Esc'], mouse: 7, loose: true,
    what: '図形を選んで Enter を押すと、中の文字が全部選ばれる。そのまま打てば入れ替わり、Esc で図形の選択に戻る。',
    when: '複製した箱の文字を、次々に打ち替えていくとき。ダブルクリックで文字を選び直さなくていい。',
    tip: 'F2 でも同じように文字の編集に入れる。',
    variants: [
      function (rng) { var id, p; return M({ prompt: '', keys: [],
        setup: function (d) { base(d, rng.pick(HEADS)); p = rng.pick(SWAP); var bs = row(d, [p[0], rng.pick(FLOW), rng.pick(PLAN)], { gap: 54 }); id = bs[0].id; d.select([id]);
          this.prompt = '選んでいる箱の文字を<b>「' + p[1] + '」</b>に打ち替えて。終わったら箱の選択に戻す。'; this.keys = ['Enter', 'type:' + p[1], 'Esc']; },
        goal: function (d) { return ready(d) && low(d.plain(id)) === low(p[1]); } }); },
      function (rng) { var id, p; return M({ prompt: '', keys: [],
        setup: function (d) { p = rng.pick(TSWAP); id = base(d, p[0]).id; row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }); d.select([id]);
          this.prompt = '選んでいるタイトルを<b>「' + p[1] + '」</b>に打ち替えて。終わったら枠の選択に戻す。'; this.keys = ['Enter', 'type:' + p[1], 'Esc']; },
        goal: function (d) { return ready(d) && low(d.plain(id)) === low(p[1]); } }); }
    ] });
  item({ id: 'p.type', level: 3, title: '選んだまま打って、文字を足す', keys: ['…', 'Esc'], mouse: 6, loose: true,
    what: '図形を選んだ状態でそのまま打ち始めると、いまある文字の後ろに続けて入る。',
    when: '番号や単位を足すだけのとき。クリックして文字の末尾を狙わなくていい。',
    variants: [
      function (rng) { var id, p; return M({ prompt: '', keys: [],
        setup: function (d) { base(d, rng.pick(HEADS)); p = rng.pick(ADD); var bs = row(d, [rng.pick(KPI), p[0], rng.pick(PLAN)], { gap: 54 }); id = bs[1].id; d.select([id]);
          this.prompt = '選んでいる箱の文字の後ろに<b>「' + p[1] + '」</b>を足して、<b>「' + p[0] + p[1] + '」</b>に。終わったら箱の選択に戻す。'; this.keys = ['type:' + p[1], 'Esc']; },
        goal: function (d) { return ready(d) && low(d.plain(id)) === low(p[0] + p[1]); } }); }
    ] });
  item({ id: 'p.bold', level: 3, title: '太字にする', keys: ['Ctrl+B'], mouse: 4,
    what: '選んだ図形の文字を太字にする。もう一度押すと戻る。',
    when: '見出しや、いちばん伝えたい箱を目立たせるとき。',
    tip: '図形ごと選んでいれば、中の文字全体に効く。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる箱が結論。文字を<b>太字</b>にして。', keys: ['Ctrl+B'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54 }); id = bs[rng.int(0, 2)].id; d.select([id]); },
        goal: function (d) { return ready(d) && !!G(d, id).st.b; } }); },
      function (rng) { var idl; return M({ prompt: '選んでいる<b>3 つの見出し</b>を、まとめて太字にして。', keys: ['Ctrl+B'],
        setup: function (d) { base(d, rng.pick(HEADS)); var hs = row(d, rng.shuffle(KPI).slice(0, 3), { gap: 54, y: 132, h: 48, st: PANEL }); row(d, ['12.4 億', '3.1 億', '8,200'], { gap: 54, y: 198, h: 96, st: { size: 26 } }); idl = ids(hs); d.select(idl); },
        goal: function (d) { return ready(d) && now(d, idl).every(function (s) { return !!s.st.b; }); } }); }
    ] });
  item({ id: 'p.size', level: 3, title: '文字を大きく / 小さく', keys: ['Ctrl+Shift+{gt}'], mouse: 6,
    what: '文字のサイズを 1 段階ずつ大きくする。Ctrl + Shift + ＜ で小さくする。',
    when: 'サイズの一覧を開かずに、見た目を確かめながら決めたいとき。',
    tip: '18 → 20 → 24 → 28 → 32 のように、一覧にあるサイズの順に変わる。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる箱の文字が小さい。<b>2 段階</b>大きくして（18 → 24）。', keys: ['Ctrl+Shift+{gt}*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54, h: 90, st: { size: 18 } }); id = bs[rng.int(0, 2)].id; d.select([id]); },
        goal: function (d) { return ready(d) && G(d, id).st.size === 24; } }); },
      function (rng) { var id; return M({ prompt: '選んでいる箱だけ文字が大きすぎる。<b>1 段階</b>小さくして（24 → 20）。', keys: ['Ctrl+Shift+{lt}'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54, h: 90 }), s = bs[rng.int(0, 2)]; s.st.size = 24; id = s.id; d.select([id]); },
        goal: function (d) { return ready(d) && G(d, id).st.size === 20; } }); },
      function (rng) { var idl; return M({ prompt: '選んでいる<b>3 つの数字</b>を、まとめて 1 段階大きくして（24 → 28）。', keys: ['Ctrl+Shift+{gt}'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(KPI).slice(0, 3), { gap: 54, y: 132, h: 48, st: PANEL }); var ns = row(d, ['12.4 億', '3.1 億', '8,200'], { gap: 54, y: 198, h: 96, st: { size: 24 } }); idl = ids(ns); d.select(idl); },
        goal: function (d) { return ready(d) && now(d, idl).every(function (s) { return s.st.size === 28; }); } }); }
    ] });
  item({ id: 'p.align', level: 3, title: '文字を中央・左・右に揃える', keys: ['Ctrl+E'], mouse: 5,
    what: '図形の中の文字を中央に揃える。Ctrl + L で左、Ctrl + R で右。',
    when: '箱の中の文字の寄せ方をそろえるとき。数字は右、説明文は左が読みやすい。',
    tip: 'E は cEnter、L は Left、R は Right。図形どうしを揃える「配置」とは別もの（そちらは Lv5）。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる箱だけ、文字が左に寄っている。<b>中央</b>に揃えて。', keys: ['Ctrl+E'],
        setup: function (d) { base(d, rng.pick(HEADS)); var bs = row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54, w: 204 }), s = bs[rng.int(0, 2)]; s.st.al = 'l'; id = s.id; d.select([id]); },
        goal: function (d) { return ready(d) && G(d, id).st.al === 'c'; } }); },
      function (rng) { var idl; return M({ prompt: '選んでいる<b>金額の箱</b>は、桁が見比べやすいよう<b>右揃え</b>に。', keys: ['Ctrl+R'],
        setup: function (d) { base(d, rng.pick(HEADS)); stack(d, rng.shuffle(PLAN).slice(0, 3), { x: 150, w: 300, gap: 30, y: 132 }); var ns = stack(d, ['1,240', '86', '12,905'], { x: 480, w: 240, gap: 30, y: 132 }); idl = ids(ns); d.select(idl); },
        goal: function (d) { return ready(d) && now(d, idl).every(function (s) { return s.st.al === 'r'; }); } }); },
      function (rng) { var id; return M({ prompt: '選んでいる説明文が中央揃えで読みにくい。<b>左揃え</b>に。', keys: ['Ctrl+L'],
        setup: function (d) { base(d, rng.pick(HEADS)); var s = d.add({ kind: 'rect', x: 120, y: 156, w: 720, h: 210, text: rng.pick(LINES).slice(0, 3), st: { fill: '#ffffff', line: '#aab4c6', size: 22, al: 'c' } }); id = s.id; d.select([id]); },
        goal: function (d) { return ready(d) && G(d, id).st.al === 'l'; } }); }
    ] });
  item({ id: 'p.bullets', level: 3, title: '箇条書きを 1 段下げる / 上げる', keys: ['Alt+Shift+Right'], mouse: 6,
    what: 'カーソルのある行を、1 段下のレベル（字下げ）にする。Alt + Shift + ← で 1 段上げる。',
    when: '主張と、その根拠・補足の関係を、箇条書きの段差で見せるとき。',
    tip: '行の先頭にカーソルがあれば Tab（上げるのは Shift + Tab）でも同じ。',
    variants: [
      function (rng) { var id, k; return M({ prompt: '', keys: ['Alt+Shift+Right'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.pick(LINES); k = rng.int(1, 3); id = bodyEdit(d, L, k).id; this.prompt = 'カーソルのある <b>' + (k + 1) + ' 行目</b>は、上の行の補足。<b>1 段下げて</b>。'; },
        goal: function (d) { return G(d, id).text.map(function (p) { return p.lv; }).join('') === [0, 0, 0, 0].map(function (v, i) { return i === k ? 1 : 0; }).join(''); } }); },
      function (rng) { var id, k; return M({ prompt: '', keys: ['Alt+Shift+Left'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.pick(LINES).map(function (t) { return { t: t, lv: 0 }; }); k = rng.int(1, 3); L[k].lv = 1; id = bodyEdit(d, L, k).id; this.prompt = 'カーソルのある <b>' + (k + 1) + ' 行目</b>は補足ではなく、別の主張。<b>1 段上げて</b>ほかの行と並べて。'; },
        goal: function (d) { return G(d, id).text.every(function (p) { return p.lv === 0; }); } }); }
    ] });
  item({ id: 'p.moveline', level: 3, title: '箇条書きの行を上下に入れ替える', keys: ['Alt+Shift+Up'], mouse: 9,
    what: 'カーソルのある行を、1 つ上の行と入れ替える。Alt + Shift + ↓ で下へ。',
    when: '箇条書きの順番を、大事な順・時間の順に並べ直すとき。切り取って貼り直さなくていい。',
    variants: [
      function (rng) { var id, want; return M({ prompt: '', keys: ['Alt+Shift+Up'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.pick(LINES), k = rng.int(1, 3); id = bodyEdit(d, L, k).id; want = L.slice(); want[k] = L[k - 1]; want[k - 1] = L[k]; this.prompt = 'カーソルのある <b>' + (k + 1) + ' 行目</b>のほうが大事。<b>1 つ上</b>の行と入れ替えて。'; },
        goal: function (d) { return G(d, id).text.map(function (p) { return p.t; }).join('|') === want.join('|'); } }); },
      function (rng) { var id, want; return M({ prompt: 'カーソルのある <b>1 行目</b>は結論ではなく前置き。<b>2 つ下</b>へ送って。', keys: ['Alt+Shift+Down*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); var L = rng.pick(LINES); id = bodyEdit(d, L, 0).id; want = [L[1], L[2], L[0], L[3]]; },
        goal: function (d) { return G(d, id).text.map(function (p) { return p.t; }).join('|') === want.join('|'); } }); }
    ] });
  item({ id: 'p.nextph', level: 3, title: '次の入力枠へ移る', keys: ['Ctrl+Enter'], mouse: 4,
    what: 'タイトル → 本文のように、スライドの次の入力枠へカーソルを移す。最後の枠で押すと、新しいスライドができてそのタイトルに入る。',
    when: 'タイトルと本文を続けて打つとき。マウスに持ち替えずに、打ちながら次の枠へ進める。',
    variants: [
      function (rng) { var b; return M({ prompt: 'タイトルは打てた。続けて<b>本文の枠</b>へカーソルを移して。', keys: ['Ctrl+Enter'],
        setup: function (d) { var t = base(d, rng.pick(['Agenda', 'Summary', 'Next Steps'])); b = d.add({ kind: 'body', x: 60, y: 96, w: 840, h: 400, st: { size: 24 } }).id; d.enterText(t.id, false); this.ghost = [{ x: 60, y: 96, w: 840, h: 400, label: 'この枠へ' }]; },
        goal: function (d) { return d.mode === 'text' && !!d.edit && d.edit.id === b; } }); },
      function (rng) { var t; return M({ prompt: '新しいスライドを作ったところ。マウスに触らずに<b>タイトルの枠</b>へ入って、打てる状態にして。', keys: ['Ctrl+Enter'],
        setup: function (d) { slides(d, rng, 2); newSlide(d); t = d.add({ kind: 'title', x: 48, y: 22, w: 864, h: 56, st: { size: 26 } }).id; d.add({ kind: 'body', x: 60, y: 96, w: 840, h: 400, st: { size: 24 } }); this.ghost = [{ x: 48, y: 22, w: 864, h: 56, label: 'この枠へ' }]; },
        goal: function (d) { return d.mode === 'text' && !!d.edit && d.edit.id === t; } }); }
    ] });

  // ===== Lv4 グループと重なり =====
  function card(d, x, y, t, no) {
    return [d.add({ kind: 'round', x: x, y: y, w: 240, h: 150, st: { fill: '#f4f6fa', line: '#9aa7bd' } }), d.add({ kind: 'oval', x: x + 18, y: y + 18, w: 42, h: 42, text: String(no), st: { fill: '#1f3a7a', line: 'none', color: '#ffffff', size: 20, al: 'c', b: true } }), d.add({ kind: 'text', x: x + 66, y: y + 20, w: 162, h: 40, text: t, st: { size: 22, b: true, color: '#1c2540' } })];
  }
  item({ id: 'p.group', level: 4, title: 'グループにする', keys: ['Ctrl+G'], mouse: 7,
    what: '選んだ複数の図形を、1 つのまとまりにする。以後は 1 つの図形のように選べて、動かせる。',
    when: '箱・番号・見出しでできた部品を、形を崩さずに動かす・複製する・揃えるとき。',
    variants: [
      function (rng) { var idl; return M({ prompt: '選んでいる<b>箱・番号・見出し</b>を、ばらけないよう 1 つのまとまりにして。', keys: ['Ctrl+G'],
        setup: function (d) { base(d, rng.pick(HEADS)); idl = ids(card(d, rng.pick([90, 360, 630]), 180, rng.pick(PLAN), rng.int(1, 3))); d.select(idl); },
        goal: function (d) { return ready(d) && sameG(now(d, idl)); } }); },
      function (rng) { var idl; return M({ prompt: '選んでいる<b>工程の箱 4 つ</b>を、まとめて動かせるようグループにして。', keys: ['Ctrl+G'],
        setup: function (d) { base(d, rng.pick(HEADS)); idl = ids(row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 30, kind: 'chev' })); d.add({ kind: 'rect', x: 132, y: 330, w: 690, h: 48, text: '共通基盤', st: PANEL }); d.select(idl); },
        goal: function (d) { return ready(d) && sameG(now(d, idl)); } }); }
    ] });
  item({ id: 'p.ungroup', level: 4, title: 'グループを解除する', keys: ['Ctrl+Shift+G'], mouse: 7, requires: ['p.group'],
    what: 'グループをほどいて、ばらばらの図形に戻す。',
    when: 'まとまりの中の 1 つだけ、位置や大きさを直したいとき。',
    variants: [
      function (rng) { var idl; return M({ prompt: '選んでいるまとまりの中の番号だけ直したい。まず<b>グループをほどいて</b>。', keys: ['Ctrl+Shift+G'],
        setup: function (d) { base(d, rng.pick(HEADS)); idl = ids(card(d, rng.pick([90, 360, 630]), 180, rng.pick(PLAN), rng.int(1, 3))); d.select(idl); d.cmd('group'); },
        goal: function (d) { return ready(d) && now(d, idl).every(function (s) { return !s.g; }); } }); }
    ] });
  item({ id: 'p.front', level: 4, title: '最前面へ出す', keys: ['Ctrl+Shift+{rbr}'], mouse: 7,
    what: '選んだ図形を、重なりのいちばん手前に出す。',
    when: 'ほかの図形の下に隠れてしまった文字や印を、表に出すとき。',
    tip: '日本語配列のキーボードでは、本物の PowerPoint でこのキーの位置がずれることがある（未確認）。効かないときは Alt → H → G → R。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる<b>「重要」の印</b>が、箱の下に隠れている。いちばん手前に出して。', keys: ['Ctrl+Shift+{rbr}'],
        setup: function (d) { base(d, rng.pick(HEADS)); id = d.add({ kind: 'oval', x: 396, y: 132, w: 120, h: 66, text: '重要', st: { fill: '#c2362b', line: 'none', color: '#ffffff', size: 22, al: 'c', b: true } }).id; d.add({ kind: 'rect', x: 150, y: 168, w: 318, h: 180, text: rng.pick(PLAN), st: PANEL }); d.add({ kind: 'rect', x: 444, y: 168, w: 318, h: 180, text: rng.pick(FLOW), st: PANEL }); d.select([id]); },
        goal: function (d) { var s = d.slide.shapes; return ready(d) && s[s.length - 1].id === id; } }); },
      function (rng) { var id; return M({ prompt: '選んでいる<b>見出しの文字</b>が、あとから置いた帯と箱の下に入ってしまった。最前面へ。', keys: ['Ctrl+Shift+{rbr}'],
        setup: function (d) { id = d.add({ kind: 'text', x: 84, y: 150, w: 360, h: 48, text: rng.pick(HEADS) + 'のポイント', st: { size: 24, b: true, color: '#ffffff' } }).id; d.add({ kind: 'rect', x: 60, y: 138, w: 840, h: 72, st: { fill: '#1f3a7a', line: 'none' } }); row(d, rng.shuffle(KPI).slice(0, 3), { y: 180, gap: 54, h: 150 }); d.select([id]); },
        goal: function (d) { var s = d.slide.shapes; return ready(d) && s[s.length - 1].id === id; } }); }
    ] });
  item({ id: 'p.back', level: 4, title: '最背面へ送る', keys: ['Ctrl+Shift+{lbr}'], mouse: 7,
    what: '選んだ図形を、重なりのいちばん奥に送る。',
    when: 'あとから足した背景の帯や囲みが、手前の図形を隠してしまったとき。',
    tip: '日本語配列のキーボードでは、本物の PowerPoint でこのキーの位置がずれることがある（未確認）。効かないときは Alt → H → G → K。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる<b>背景の帯</b>が、箱を隠している。いちばん奥へ送って。', keys: ['Ctrl+Shift+{lbr}'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 30 }); id = d.add({ kind: 'rect', x: 96, y: 258, w: 768, h: 84, st: { fill: '#dfe6f2', line: 'none' } }).id; d.select([id]); },
        goal: function (d) { return ready(d) && d.slide.shapes[0].id === id; } }); },
      function (rng) { var id; return M({ prompt: '選んでいる<b>囲みの枠</b>を足したら、中の箱が見えなくなった。最背面へ。', keys: ['Ctrl+Shift+{lbr}'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54 }); id = d.add({ kind: 'round', x: 126, y: 192, w: 708, h: 144, st: { fill: '#fff7d6', line: '#d9b100' } }).id; d.select([id]); },
        goal: function (d) { return ready(d) && d.slide.shapes[0].id === id; } }); }
    ] });
  item({ id: 'p.forward', level: 4, title: '1 つだけ前へ / 後ろへ', keys: ['Ctrl+{rbr}'], mouse: 8,
    what: '選んだ図形を、重なりの順で 1 つだけ手前に出す。Ctrl + [ で 1 つ奥へ。',
    when: '3 枚以上重なっていて、あいだに差し込みたいとき。最前面・最背面では行きすぎる場面で使う。',
    tip: '日本語配列のキーボードでは、本物の PowerPoint でこのキーの位置がずれることがある（未確認）。Alt → H → G → F（前面へ）/ B（背面へ）でも同じ。',
    variants: [
      function (rng) { var want; return M({ prompt: '重なった 3 枚のうち、選んでいる<b>いちばん奥の 1 枚</b>を、<b>真ん中</b>に来るよう 1 つだけ前へ。', keys: ['Ctrl+{rbr}'],
        setup: function (d) { var L = rng.shuffle(PLAN).slice(0, 3), c = [0, 1, 2].map(function (i) { return d.add({ kind: 'rect', x: 240 + i * 96, y: 150 + i * 54, w: 300, h: 150, text: L[i], st: { fill: ['#dce6f7', '#fde9c8', '#d9efdd'][i], line: '#6f7c93', size: 22 } }); }); want = [c[1].id, c[0].id, c[2].id].join(','); d.select([c[0].id]); },
        goal: function (d) { return ready(d) && zIds(d) === want; } }); },
      function (rng) { var want; return M({ prompt: '重なった 3 枚のうち、選んでいる<b>いちばん手前の 1 枚</b>を、<b>真ん中</b>に来るよう 1 つだけ後ろへ。', keys: ['Ctrl+{lbr}'],
        setup: function (d) { var L = rng.shuffle(KPI).slice(0, 3), c = [0, 1, 2].map(function (i) { return d.add({ kind: 'rect', x: 240 + i * 96, y: 150 + i * 54, w: 300, h: 150, text: L[i], st: { fill: ['#dce6f7', '#fde9c8', '#d9efdd'][i], line: '#6f7c93', size: 22 } }); }); want = [c[0].id, c[2].id, c[1].id].join(','); d.select([c[2].id]); },
        goal: function (d) { return ready(d) && zIds(d) === want; } }); }
    ] });
  item({ id: 'p.rotate', level: 4, title: '15 度ずつ回す', keys: ['Alt+Right'], mouse: 7,
    what: '選んだ図形を、右回りに 15 度ずつ回す。Alt + ← で左回り。',
    when: '矢印や線の向きを、きりのいい角度に決めたいとき。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる矢印を、<b>右下がりの 45 度</b>に（右回りに 3 回分）。', keys: ['Alt+Right*3'],
        setup: function (d) { base(d, rng.pick(HEADS)); d.add({ kind: 'rect', x: 150, y: 132, w: 204, h: 72, text: rng.pick(FLOW), st: { size: 20 } }); d.add({ kind: 'rect', x: 606, y: 336, w: 204, h: 72, text: rng.pick(PLAN), st: { size: 20 } }); id = d.add({ kind: 'arrow', x: 384, y: 270, w: 192 }).id; d.select([id]); },
        goal: function (d) { return ready(d) && eq(G(d, id).rot, 45); } }); },
      function (rng) { var id; return M({ prompt: '選んでいる矢印を、<b>右上がりの 30 度</b>に（左回りに 2 回分）。', keys: ['Alt+Left*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); d.add({ kind: 'rect', x: 150, y: 318, w: 204, h: 72, text: rng.pick(KPI), st: { size: 20 } }); d.add({ kind: 'rect', x: 606, y: 174, w: 204, h: 72, text: rng.pick(KPI) + '↑', st: { size: 20 } }); id = d.add({ kind: 'arrow', x: 384, y: 282, w: 192 }).id; d.select([id]); },
        goal: function (d) { return ready(d) && eq(G(d, id).rot, 330); } }); }
    ] });

  // ===== Lv5 Alt で配置 =====
  // make: 図形を置いて配列で返す / check(今の図形, 最初の位置) でゴール判定。図形はすべて選んだ状態で始まる
  function alignV(letter, prompt, make, check) {
    return function (rng) { var idl, snap; return M({ prompt: prompt, keys: ['Alt', 'H', 'G', 'A', letter],
      setup: function (d) { var list = make(d, rng); idl = ids(list); snap = list.map(function (s) { return { x: s.x, y: s.y, w: s.w, h: s.h }; }); d.select(idl); },
      goal: function (d) { var l = now(d, idl); return ready(d) && l.every(Boolean) && check(l, snap); } }); };
  }
  function keepY(l, s) { return l.every(function (q, i) { return eq(q.y, s[i].y); }); }
  function keepX(l, s) { return l.every(function (q, i) { return eq(q.x, s[i].x); }); }
  var RAG = [0, 18, -24, 42, -12, 30];
  var ALIGN_WHAT = 'Alt → H（ホーム）→ G（配置）→ A（配置）と開いて、最後の 1 文字で揃え方を選ぶ。';
  item({ id: 'p.al.left', level: 5, title: '左端を揃える', keys: ['Alt', 'H', 'G', 'A', 'L'], mouse: 8,
    what: ALIGN_WHAT + 'L は Left。選んだ図形の左端が、いちばん左の図形にそろう。',
    when: '縦に並べた箱や文字の、左のラインをそろえるとき。目で合わせるより速くて正確。',
    tip: '図形を 1 つだけ選んでいるときは、スライドの端に対して揃う。',
    variants: [
      alignV('L', '縦に並んだ箱の<b>左端がばらばら</b>。いちばん左にそろえて（3 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return stack(d, rng.shuffle(FLOW).slice(0, 3), { x: 300, gap: 36, dx: offsets(rng, 3, RAG) }); },
        function (l, s) { var x = Math.min.apply(null, s.map(function (q) { return q.x; })); return l.every(function (q) { return eq(q.x, x); }) && keepY(l, s); }),
      alignV('L', '見出しの文字が<b>左右にずれている</b>。左端をそろえて（4 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return stack(d, rng.shuffle(PLAN).slice(0, 4), { kind: 'text', x: 150, w: 360, h: 48, gap: 30, y: 126, dx: offsets(rng, 4, RAG), st: { size: 22, b: true } }); },
        function (l, s) { var x = Math.min.apply(null, s.map(function (q) { return q.x; })); return l.every(function (q) { return eq(q.x, x); }) && keepY(l, s); })
    ] });
  item({ id: 'p.al.right', level: 5, title: '右端を揃える', keys: ['Alt', 'H', 'G', 'A', 'R'], mouse: 8,
    what: ALIGN_WHAT + 'R は Right。選んだ図形の右端が、いちばん右の図形にそろう。',
    when: '数字の箱や、右に寄せたい注記のラインをそろえるとき。',
    variants: [
      alignV('R', '数字の箱の<b>右端がばらばら</b>。いちばん右にそろえて（3 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return stack(d, ['1,240', '86', '12,905'], { x: 420, w: 240, gap: 36, dx: offsets(rng, 3, RAG), ws: [240, 204, 264], st: { al: 'r', size: 22 } }); },
        function (l, s) { var x = Math.max.apply(null, s.map(function (q) { return q.x + q.w; })); return l.every(function (q) { return eq(q.x + q.w, x); }) && keepY(l, s); })
    ] });
  item({ id: 'p.al.top', level: 5, title: '上端を揃える', keys: ['Alt', 'H', 'G', 'A', 'T'], mouse: 8,
    what: ALIGN_WHAT + 'T は Top。選んだ図形の上端が、いちばん上の図形にそろう。',
    when: '横に並べた箱の高さが、少しずつずれているとき。',
    variants: [
      alignV('T', '横に並んだ箱が<b>上下にがたついている</b>。上端をそろえて（4 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 30, dy: offsets(rng, 4, RAG) }); },
        function (l, s) { var y = Math.min.apply(null, s.map(function (q) { return q.y; })); return l.every(function (q) { return eq(q.y, y); }) && keepX(l, s); }),
      alignV('T', '高さの違う 3 枚のカード。<b>上のライン</b>をそろえて（3 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54, y: 150, hs: rng.shuffle([120, 162, 204]), dy: offsets(rng, 3, RAG) }); },
        function (l, s) { var y = Math.min.apply(null, s.map(function (q) { return q.y; })); return l.every(function (q) { return eq(q.y, y); }) && keepX(l, s); })
    ] });
  item({ id: 'p.al.bottom', level: 5, title: '下端を揃える', keys: ['Alt', 'H', 'G', 'A', 'B'], mouse: 8,
    what: ALIGN_WHAT + 'B は Bottom。選んだ図形の下端が、いちばん下の図形にそろう。',
    when: '棒グラフのように、高さの違う図形の足元をそろえるとき。',
    variants: [
      alignV('B', '図形で作った棒グラフ。<b>棒の足元</b>がそろっていない。下端をそろえて（4 本とも選択済み）。', function (d, rng) { base(d, rng.pick(KPI) + 'の推移'); return row(d, ['Q1', 'Q2', 'Q3', 'Q4'], { w: 96, gap: 48, y: 150, hs: rng.shuffle([120, 168, 216, 264]), dy: offsets(rng, 4, RAG), st: { fill: '#2f5fc4', line: 'none', color: '#ffffff', size: 18 } }); },
        function (l, s) { var y = Math.max.apply(null, s.map(function (q) { return q.y + q.h; })); return l.every(function (q) { return eq(q.y + q.h, y); }) && keepX(l, s); })
    ] });
  item({ id: 'p.al.center', level: 5, title: '左右の中央を揃える', keys: ['Alt', 'H', 'G', 'A', 'C'], mouse: 8,
    what: ALIGN_WHAT + 'C は Center。選んだ図形の左右の中心が、1 本の縦の線にそろう。',
    when: '幅の違う箱を縦に積むとき。1 つだけ選べば、スライドの真ん中に置ける。',
    variants: [
      alignV('C', '幅の違う箱を縦に積んだ。<b>左右の中心</b>を 1 本にそろえて（3 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return stack(d, rng.shuffle(FLOW).slice(0, 3), { x: 270, gap: 36, y: 126, ws: rng.shuffle([240, 324, 408]), dx: offsets(rng, 3, [0, 36, -30, 60]) }); },
        function (l, s) { var b = span(s), c = b.x + b.w / 2; return l.every(function (q) { return eq(q.x + q.w / 2, c); }) && keepY(l, s); }),
      alignV('C', '選んでいる結論の箱を、<b>スライドの左右の真ん中</b>に置いて。', function (d, rng) { base(d, rng.pick(HEADS)); var s = d.add({ kind: 'round', x: rng.pick([96, 150, 504, 558]), y: 210, w: 360, h: 108, text: '結論：' + rng.pick(PLAN) + 'に集中', st: JSON.parse(JSON.stringify(EMPH)) }); return [s]; },
        function (l, s) { return eq(l[0].x, (W - s[0].w) / 2) && keepY(l, s); })
    ] });
  item({ id: 'p.al.middle', level: 5, title: '上下の中央を揃える', keys: ['Alt', 'H', 'G', 'A', 'M'], mouse: 8,
    what: ALIGN_WHAT + 'M は Middle。選んだ図形の上下の中心が、1 本の横の線にそろう。',
    when: '高さの違う箱と矢印を、横一列に並べるとき。',
    variants: [
      alignV('M', '高さの違う箱が横に並んでいる。<b>上下の中心</b>を 1 本にそろえて（3 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54, y: 180, hs: rng.shuffle([72, 108, 144]), dy: offsets(rng, 3, [0, 30, -24, 48]) }); },
        function (l, s) { var b = span(s), c = b.y + b.h / 2; return l.every(function (q) { return eq(q.y + q.h / 2, c); }) && keepX(l, s); }),
      alignV('M', '選んでいる箱を、<b>スライドの上下の真ん中</b>に置いて。', function (d, rng) { var s = d.add({ kind: 'round', x: 300, y: rng.pick([60, 96, 330, 366]), w: 360, h: 108, text: rng.pick(FLOW), st: { size: 24 } }); return [s]; },
        function (l, s) { return eq(l[0].y, (H - s[0].h) / 2) && keepX(l, s); })
    ] });
  function uneven(rng, n) { var o = []; for (var i = 0; i < n; i++) o.push(i === 0 || i === n - 1 ? 0 : rng.pick([-24, -18, 18, 24])); if (n === 4 && o[1] === o[2]) o[2] = -o[2]; return o; }
  item({ id: 'p.dist.h', level: 5, title: '左右に等間隔で並べる', keys: ['Alt', 'H', 'G', 'A', 'H'], mouse: 9,
    what: ALIGN_WHAT + 'H は Horizontally。両端の図形はそのままに、あいだの図形を、すき間が同じになるよう置き直す。',
    when: '横に並べた箱のすき間をそろえるとき。3 つ以上選んで使う。',
    tip: '先に両端の 2 つの位置を決めてから使うと、全体の幅が思いどおりになる。',
    variants: [
      alignV('H', '横に並んだ箱の<b>すき間がばらばら</b>。等間隔にして（4 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 36, dx: uneven(rng, 4) }); },
        function (l, s) { return gapsEq(l, 'h') && eq(l[0].x, s[0].x) && eq(l[3].x, s[3].x) && keepY(l, s); }),
      alignV('H', '真ん中の箱が<b>片方に寄っている</b>。3 つを等間隔にして（3 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 60, dx: uneven(rng, 3) }); },
        function (l, s) { return gapsEq(l, 'h') && eq(l[0].x, s[0].x) && eq(l[2].x, s[2].x) && keepY(l, s); })
    ] });
  item({ id: 'p.dist.v', level: 5, title: '上下に等間隔で並べる', keys: ['Alt', 'H', 'G', 'A', 'V'], mouse: 9,
    what: ALIGN_WHAT + 'V は Vertically。上端と下端の図形はそのままに、あいだの図形を等間隔に置き直す。',
    when: '縦に並べた箱や行のすき間をそろえるとき。',
    variants: [
      alignV('V', '縦に並んだ箱の<b>すき間がばらばら</b>。等間隔にして（4 つとも選択済み）。', function (d, rng) { base(d, rng.pick(HEADS)); return stack(d, rng.shuffle(PLAN).slice(0, 4), { gap: 36, y: 102, dy: uneven(rng, 4) }); },
        function (l, s) { return gapsEq(l, 'v') && eq(l[0].y, s[0].y) && eq(l[3].y, s[3].y) && keepX(l, s); })
    ] });

  // ===== Lv6 スライドと発表 =====
  item({ id: 'p.newslide', level: 6, title: '新しいスライドを足す', keys: ['Ctrl+M'], mouse: 5,
    what: 'いま開いているスライドのすぐ後ろに、新しいスライドを 1 枚足す。',
    when: '次のページを書き始めるとき。',
    variants: [
      function (rng) { var n, k; return M({ prompt: '', keys: ['Ctrl+M'],
        setup: function (d) { n = rng.int(2, 4); slides(d, rng, n); k = rng.int(0, n - 1); d.cur = k; this.prompt = 'この ' + (k + 1) + ' 枚目のすぐ後ろに、<b>新しいスライド</b>を 1 枚足して。'; },
        goal: function (d) { return ready(d) && d.slides.length === n + 1 && d.cur === k + 1 && d.slide.shapes.length === 2 && !PP.hasText(d.slide.shapes[0]); } }); }
    ] });
  item({ id: 'p.dupslide', level: 6, title: 'スライドを複製する', keys: ['Ctrl+Shift+D'], mouse: 7,
    what: 'いま開いているスライドを、中身ごとすぐ後ろに複製する。',
    when: '同じ型のページをもう 1 枚作るとき。レイアウトを作り直さず、文字だけ打ち替えればいい。',
    tip: 'このキーは Microsoft の公式一覧では確かめられていない。効かないときは、左のサムネイルを選んで Ctrl + D。',
    variants: [
      function (rng) { var n, k, cnt; return M({ prompt: 'このページと<b>同じ型のスライドがもう 1 枚</b>要る。中身ごと複製して。', keys: ['Ctrl+Shift+D'],
        setup: function (d) { n = rng.int(2, 3); slides(d, rng, n); k = rng.int(0, n - 1); d.cur = k; cnt = d.slide.shapes.length; },
        goal: function (d) { return ready(d) && d.slides.length === n + 1 && d.cur === k + 1 && d.slide.shapes.length === cnt && titleOf(d, k) === titleOf(d, k + 1); } }); }
    ] });
  item({ id: 'p.page', level: 6, title: '前後のスライドへ移る', keys: ['PageDown'], mouse: 4,
    what: '次のスライドを開く。PageUp で前のスライドへ。',
    when: '資料を見直すとき。サムネイルをクリックしに行かなくていい。',
    tip: 'ノート PC では Fn + ↓ / ↑ のことが多い。',
    variants: [
      function (rng) { return M({ prompt: '<b>3 枚目</b>を見たい。そこまでめくって。', keys: ['PageDown*2'],
        setup: function (d) { slides(d, rng, 5); d.cur = 0; },
        goal: function (d) { return ready(d) && d.cur === 2; } }); },
      function (rng) { var k; return M({ prompt: '', keys: ['PageUp'],
        setup: function (d) { slides(d, rng, 5); k = rng.int(2, 3); d.cur = k; this.prompt = '1 枚前（' + k + ' 枚目）に戻って。'; },
        goal: function (d) { return ready(d) && d.cur === k - 1; } }); }
    ] });
  item({ id: 'p.show', level: 6, title: '最初から発表を始める', keys: ['F5'], mouse: 5,
    what: '1 枚目からスライド ショーを始める。',
    when: '会議の頭で、資料を映し始めるとき。',
    variants: [
      function (rng) { return M({ prompt: '会議が始まる。<b>1 枚目から</b>スライド ショーを始めて。', keys: ['F5'],
        setup: function (d) { slides(d, rng, 5); d.cur = rng.int(2, 4); },
        goal: function (d) { return !!d.show && d.show.idx === 0; } }); }
    ] });
  item({ id: 'p.showhere', level: 6, title: 'いまのスライドから発表を始める', keys: ['Shift+F5'], mouse: 6,
    what: 'いま開いているスライドから、スライド ショーを始める。',
    when: '途中のページの見え方を確かめるとき。中断した発表を、同じページから再開するとき。',
    variants: [
      function (rng) { var k; return M({ prompt: '', keys: ['Shift+F5'],
        setup: function (d) { slides(d, rng, 5); k = rng.int(1, 4); d.cur = k; this.prompt = 'この <b>' + (k + 1) + ' 枚目</b>が映したときにどう見えるか確かめたい。<b>このページから</b>スライド ショーを始めて。'; },
        goal: function (d) { return !!d.show && d.show.idx === k; } }); }
    ] });
  item({ id: 'p.shownav', level: 6, title: '発表中に進む / 戻る', keys: ['Enter'], mouse: 3, requires: ['p.show'],
    what: 'スライド ショー中に次へ進む（Space・N・→ でも同じ）。戻るのは P か ←。',
    when: '発表中。マウスを探さず、手元のキーで送る。',
    variants: [
      function (rng) { return M({ prompt: '発表中。<b>3 枚目</b>まで進めて。', keys: ['Enter*2'],
        setup: function (d) { slides(d, rng, 5); d.cmd('showStart'); },
        goal: function (d) { return !!d.show && !d.show.black && !d.show.end && d.show.idx === 2; } }); },
      function (rng) { var k; return M({ prompt: '発表中。「さっきのページをもう一度」と言われた。<b>1 枚戻して</b>。', keys: ['P'],
        setup: function (d) { slides(d, rng, 5); d.cmd('showStart'); k = rng.int(2, 4); d.show.idx = k; },
        goal: function (d) { return !!d.show && !d.show.black && d.show.idx === k - 1; } }); }
    ] });
  item({ id: 'p.jump', level: 6, title: '発表中に、番号でスライドへ飛ぶ', keys: ['type:番号', 'Enter'], mouse: 8, requires: ['p.show'],
    what: 'スライド ショー中に、スライドの番号を打って Enter を押すと、そのスライドへ直接飛ぶ。',
    when: '質疑で「◯ページをもう一度」と言われたとき。1 枚ずつ送らずに済む。',
    tip: '手元の印刷やメモに、スライド番号を振っておくと効く。',
    variants: [
      function (rng) { var t; return M({ prompt: '', keys: [],
        setup: function (d) { slides(d, rng, 6); d.cmd('showStart'); t = rng.int(4, 6); this.prompt = '発表中。質問が出た。<b>' + t + ' 枚目</b>へ直接飛んで。'; this.keys = [String(t), 'Enter']; },
        goal: function (d) { return !!d.show && !d.show.black && !d.show.num && d.show.idx === t - 1; } }); },
      function (rng) { var t; return M({ prompt: '', keys: [],
        setup: function (d) { slides(d, rng, 6); d.cmd('showStart'); d.show.idx = 5; t = rng.int(1, 2); this.prompt = '最後のページまで来た。<b>' + t + ' 枚目</b>に戻って、もう一度見せて。'; this.keys = [String(t), 'Enter']; },
        goal: function (d) { return !!d.show && !d.show.black && !d.show.num && d.show.idx === t - 1; } }); }
    ] });
  item({ id: 'p.black', level: 6, title: '発表中に画面を黒くする', keys: ['B'], mouse: 6, requires: ['p.show'],
    what: 'スライド ショー中に、画面を真っ黒にする。もう一度押すと元のスライドに戻る。W なら白い画面。',
    when: '議論に集中してほしいとき。話が資料から離れたとき。',
    variants: [
      function (rng) { return M({ prompt: '発表中。資料から離れて議論したい。<b>画面を黒く</b>して。', keys: ['B'],
        setup: function (d) { slides(d, rng, 5); d.cmd('showStart'); d.show.idx = rng.int(1, 3); },
        goal: function (d) { return !!d.show && d.show.black === 'b'; } }); },
      function (rng) { var k; return M({ prompt: '議論が終わった。黒い画面から、<b>元のスライド</b>に戻して。', keys: ['B'],
        setup: function (d) { slides(d, rng, 5); d.cmd('showStart'); k = rng.int(1, 3); d.show.idx = k; d.show.black = 'b'; },
        goal: function (d) { return !!d.show && !d.show.black && d.show.idx === k; } }); }
    ] });
  item({ id: 'p.endshow', level: 6, title: '発表を終える', keys: ['Esc'], mouse: 4, requires: ['p.show'],
    what: 'スライド ショーを終えて、編集画面に戻る。',
    when: '発表が終わったとき。その場でスライドを直したいとき。',
    variants: [
      function (rng) { return M({ prompt: '発表はここまで。スライド ショーを<b>終えて</b>、編集画面に戻って。', keys: ['Esc'],
        setup: function (d) { slides(d, rng, 5); d.cmd('showStart'); d.show.idx = rng.int(1, 4); },
        goal: function (d) { return ready(d); } }); }
    ] });
  item({ id: 'p.guides', level: 6, title: 'ガイド / グリッド線を出す', keys: ['Alt+F9'], mouse: 7,
    what: 'スライドの中心を示すガイドを出す・消す。Shift + F9 はグリッド線（方眼の点）。',
    when: '図形をスライドの中心や、決まった位置に合わせたいとき。',
    variants: [
      function (rng) { return M({ prompt: '中心に合わせて置きたい。スライドの中心を示す<b>ガイド</b>を出して。', keys: ['Alt+F9'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(FLOW).slice(0, 3), { gap: 54 }); },
        goal: function (d) { return d.guides; } }); },
      function (rng) { return M({ prompt: '位置の目安がほしい。<b>グリッド線</b>（方眼）を出して。', keys: ['Shift+F9'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(PLAN).slice(0, 3), { gap: 54 }); },
        goal: function (d) { return d.grid; } }); },
      function (rng) { return M({ prompt: '位置合わせは終わった。出しっぱなしの<b>ガイドを消して</b>。', keys: ['Alt+F9'],
        setup: function (d) { base(d, rng.pick(HEADS)); row(d, rng.shuffle(KPI).slice(0, 3), { gap: 54 }); d.guides = true; },
        goal: function (d) { return !d.guides; } }); }
    ] });

  // ===== Lv7 実戦コンボ =====
  item({ id: 'p.c.row', level: 7, title: '横一列に整える', keys: ['Alt', 'H', 'G', 'A', 'T', '…'], mouse: 16, combo: true, requires: ['p.al.top', 'p.dist.h'],
    what: '上端を揃えてから、左右に等間隔。この 2 つで、ばらばらに置いた箱が 1 列に整う。',
    when: 'ざっと置いた箱を、見られる形にするとき。',
    variants: [
      function (rng) { var idl; return M({ prompt: 'ざっと置いた 4 つの箱を、<b>高さをそろえて、等間隔</b>に（4 つとも選択済み）。', keys: ['Alt', 'H', 'G', 'A', 'T', 'Alt', 'H', 'G', 'A', 'H'],
        setup: function (d) { base(d, rng.pick(HEADS)); idl = ids(row(d, rng.shuffle(FLOW).slice(0, 4), { w: 150, gap: 36, dx: uneven(rng, 4), dy: offsets(rng, 4, RAG) })); d.select(idl); },
        goal: function (d) { var l = now(d, idl); return ready(d) && allEq(l, function (s) { return s.y; }) && gapsEq(l, 'h'); } }); }
    ] });
  item({ id: 'p.c.cards', level: 7, title: '部品をまとめて、増やす', keys: ['Ctrl+G', 'Ctrl+D', '…'], mouse: 14, combo: true, requires: ['p.group', 'p.dup'],
    what: '箱・番号・見出しをグループにしてから複製する。部品の形を崩さずに増やせる。',
    when: '同じ作りのカードを、施策の数だけ並べるとき。',
    variants: [
      function (rng) { return M({ prompt: '選んでいる<b>カード（箱・番号・見出し）をまとめて</b>、同じものを<b>あと 2 枚</b>作って。', keys: ['Ctrl+G', 'Ctrl+D*2'],
        setup: function (d) { base(d, rng.pick(HEADS)); d.select(ids(card(d, 90, 168, rng.pick(PLAN), 1))); },
        goal: function (d) { var us = d.units().filter(function (u) { return u.g && u.ids.length === 3; }); return ready(d) && us.length === 3 && d.slide.shapes.length === 10; } }); }
    ] });
  var WORDS = [['Agenda', 'Scope', 'Plan'], ['Summary', 'Issue', 'Action'], ['Next Steps', 'Owner', 'Date']];
  item({ id: 'p.c.title', level: 7, title: 'タイトルと本文を続けて打つ', keys: ['Ctrl+Enter', '…', 'Ctrl+Enter', '…'], mouse: 12, combo: true, loose: true, requires: ['p.nextph'],
    what: 'Ctrl + Enter でタイトルの枠に入り、打ったらもう一度 Ctrl + Enter で本文へ。Enter で次の行。',
    when: '新しいスライドの骨組みを、キーボードから手を離さずに打つとき。',
    variants: [
      function (rng) { var t, b, w; return M({ prompt: '', keys: [],
        setup: function (d) { slides(d, rng, 2); newSlide(d); t = d.add({ kind: 'title', x: 48, y: 22, w: 864, h: 56, st: { size: 26 } }).id; b = d.add({ kind: 'body', x: 60, y: 96, w: 840, h: 400, st: { size: 24 } }).id; w = rng.pick(WORDS);
          this.prompt = '新しいスライドに、タイトル<b>「' + w[0] + '」</b>、本文は 2 行で<b>「' + w[1] + '」「' + w[2] + '」</b>と打って。最後は枠の選択に戻す。'; this.keys = ['Ctrl+Enter', 'type:' + w[0], 'Ctrl+Enter', 'type:' + w[1], 'Enter', 'type:' + w[2], 'Esc']; },
        goal: function (d) { var bd = G(d, b); return ready(d) && low(d.plain(t)) === low(w[0]) && bd.text.length === 2 && low(bd.text[0].t) === low(w[1]) && low(bd.text[1].t) === low(w[2]); } }); }
    ] });
  item({ id: 'p.c.emph', level: 7, title: '主役の箱を目立たせる', keys: ['Ctrl+B', 'Ctrl+Shift+{gt}', 'Ctrl+Shift+{rbr}'], mouse: 14, combo: true, requires: ['p.bold', 'p.size', 'p.front'],
    what: '太字にして、文字を 1 段階大きくして、最前面へ。',
    when: '重なった箱のうち、結論の 1 つを主役にするとき。',
    variants: [
      function (rng) { var id; return M({ prompt: '選んでいる箱が結論。<b>太字</b>にして、文字を <b>1 段階大きく</b>して、<b>いちばん手前</b>に出して。', keys: ['Ctrl+B', 'Ctrl+Shift+{gt}', 'Ctrl+Shift+{rbr}'],
        setup: function (d) { var L = rng.shuffle(PLAN).slice(0, 3); id = d.add({ kind: 'rect', x: 330, y: 186, w: 300, h: 150, text: L[0], st: { fill: '#fde9c8', line: '#6f7c93', size: 20 } }).id; d.add({ kind: 'rect', x: 150, y: 132, w: 300, h: 150, text: L[1], st: { size: 20 } }); d.add({ kind: 'rect', x: 510, y: 132, w: 300, h: 150, text: L[2], st: { size: 20 } }); d.select([id]); },
        goal: function (d) { var s = G(d, id), all = d.slide.shapes; return ready(d) && !!s.st.b && s.st.size === 24 && all[all.length - 1].id === id; } }); }
    ] });
  item({ id: 'p.c.flow', level: 7, title: 'フロー図を仕上げる', keys: ['Ctrl+A', 'Alt', 'H', 'G', 'A', 'M', '…'], mouse: 22, combo: true, requires: ['p.selall', 'p.al.middle', 'p.dist.h', 'p.group'],
    what: '全部選ぶ → 上下中央を揃える → 左右に等間隔 → グループにする。',
    when: '工程の箱を並べた図を、一気に整えてまとめるとき。',
    variants: [
      function (rng) { var idl; return M({ prompt: 'ざっと置いた工程の図。<b>全部選んで、上下の中心をそろえ、等間隔にして、1 つにまとめて</b>。', keys: ['Ctrl+A', 'Alt', 'H', 'G', 'A', 'M', 'Alt', 'H', 'G', 'A', 'H', 'Ctrl+G'],
        setup: function (d) { idl = ids(row(d, rng.shuffle(FLOW).slice(0, 4), { kind: 'chev', w: 168, gap: 24, dx: uneven(rng, 4), dy: offsets(rng, 4, RAG), hs: [66, 66, 66, 66] })); },
        goal: function (d) { var l = now(d, idl); return ready(d) && allEq(l, function (s) { return s.y + s.h / 2; }) && gapsEq(l, 'h') && sameG(l); } }); }
    ] });
  item({ id: 'p.c.present', level: 7, title: '保存して、発表を始めて、目的のページへ', keys: ['Ctrl+S', 'F5', 'type:番号', 'Enter'], mouse: 14, combo: true, requires: ['p.save', 'p.show', 'p.jump'],
    what: '保存 → 最初からスライド ショー → 番号でスライドへ飛ぶ。',
    when: '会議の直前。保存してから映し、前回の続きのページを出す。',
    variants: [
      function (rng) { var t; return M({ prompt: '', keys: [],
        setup: function (d) { slides(d, rng, 6); d.cur = rng.int(1, 4); this.dirty = true; t = rng.int(3, 6); this.prompt = '会議が始まる。<b>保存</b>してから<b>スライド ショー</b>を始めて、前回の続きの <b>' + t + ' 枚目</b>を出して。'; this.keys = ['Ctrl+S', 'F5', String(t), 'Enter']; },
        goal: function (d) { return d.saved && d.saveCount > 0 && !!d.show && !d.show.black && !d.show.num && d.show.idx === t - 1; } }); }
    ] });

  // ---------- 実務課題（集大成）：1 つの資料を、段階を追って仕上げる ----------
  // stage: label=やること / at=手本の前に選んでおくもの（表示用） / pick(d)=その図形の id / keys=手本 / ok(d)=できたか / slide=どのスライドでの作業か
  var CASES = [];
  function kase(o) { CASES.push(o); }
  function stage(label, at, pick, keys, ok, note, slide) { return { label: label, at: at, pick: pick, keys: keys, ok: ok, note: note || '', slide: slide }; }
  function saveStage() { return stage('上書き保存', null, null, ['Ctrl+S'], function (d) { return d.saved && d.saveCount > 0; }, '保存のあとに手を入れると未保存に戻るので、いちばん最後に。'); }
  var AL = ['Alt', 'H', 'G', 'A'];

  kase({ id: 'pcase.flow', title: 'プロセス図を仕上げる', sub: 'タイトル → 揃える → 等間隔 → グループ → 中央へ → 保存', minutes: 2, uses: ['Enter', 'Alt', 'Ctrl+G', 'Ctrl+S'],
    build: function (rng) { return M({ prompt: '明日の打ち合わせに出す 1 枚。<b>工程の図を整えて</b>、タイトルを入れて、保存まで。図形はクリックで選んで構いません。',
      setup: function (d) {
        var T = rng.pick(['Roadmap', 'Process', 'Approach']), t = d.add({ kind: 'title', x: 48, y: 22, w: 864, h: 56, st: { size: 26 } }).id;
        var w = 168, xs = [60, 264 + rng.pick([-24, -12, 18]), 468 + rng.pick([-18, 12, 24]), 672], dy = rng.shuffle([0, 18, -12, 30]);
        var L = rng.shuffle(FLOW).slice(0, 4), fl = ids(L.map(function (tx, i) { return d.add({ kind: 'chev', x: xs[i], y: 240 + dy[i], w: w, h: 72, text: tx, st: { size: 20 } }); }));
        function pick() { return fl; }
        function f(dk) { return now(dk, fl); }
        this.stages = [
          stage('タイトルを「' + T + '」にする', 'タイトルの枠', function () { return [t]; }, ['Enter', 'type:' + T, 'Esc'], function (dk) { return low(dk.plain(t)) === low(T); }, '図形を選んで Enter を押すと、中の文字の編集に入る。打ち終えたら Esc で図形の選択に戻る。'),
          stage('4 つの工程の上下の中心をそろえる', '4 つの工程', pick, AL.concat('M'), function (dk) { var l = f(dk); return l.every(Boolean) && allEq(l, function (s) { return s.y + s.h / 2; }); }),
          stage('4 つの工程を左右に等間隔にする', '4 つの工程', pick, AL.concat('H'), function (dk) { var l = f(dk); return l.every(Boolean) && gapsEq(l, 'h'); }, '両端の 2 つは動かない。あいだの図形だけが置き直される。'),
          stage('4 つの工程をグループにする', '4 つの工程', pick, ['Ctrl+G'], function (dk) { var l = f(dk); return l.every(Boolean) && sameG(l); }),
          stage('工程のまとまりを、スライドの左右の中央に置く', '工程のまとまり', pick, AL.concat('C'), function (dk) { var l = f(dk); if (!l.every(Boolean)) return false; var b = span(l); return gapsEq(l, 'h') && eq(b.x + b.w / 2, W / 2); }, 'グループにしてあれば 1 つの図形として扱われるので、スライドの中央にそろう。'),
          saveStage()
        ];
      } }); } });

  kase({ id: 'pcase.cards', title: '施策カードを 3 枚並べる', sub: '太字 → グループ → 複製 → 揃える → 等間隔 → 中央へ', minutes: 3, uses: ['Ctrl+B', 'Ctrl+G', 'Ctrl+D', 'Alt', 'Ctrl+S'],
    build: function (rng) { return M({ prompt: '重点施策を 3 つ並べるページ。<b>カードを 1 枚仕上げてから 3 枚に増やし</b>、横にきれいに並べて保存まで。図形はクリックで選んで構いません。',
      setup: function (d) {
        base(d, '重点施策'); var CW = 264;
        d.add({ kind: 'round', x: 60, y: 168, w: CW, h: 252, st: { fill: '#f4f6fa', line: '#9aa7bd' } });
        d.add({ kind: 'text', x: 78, y: 186, w: 228, h: 44, text: '施策', st: { size: 24, color: '#1f3a7a' }, name: 'label' });
        function boxes(dk) { return dk.slide.shapes.filter(function (s) { return s.kind === 'round'; }); }
        function labels(dk) { return dk.slide.shapes.filter(function (s) { return s.name === 'label'; }); }
        function carded(dk) { var b = boxes(dk), l = labels(dk); return b.length >= 1 && b.every(function (r) { return !!r.g && l.some(function (q) { return q.g === r.g; }); }); }
        function cardIds(dk) { return dk.units().filter(function (u) { return u.ids.some(function (id) { return dk.shape(id).kind === 'round'; }); }).map(function (u) { return u.ids; }); }
        function allCards(dk) { return [].concat.apply([], cardIds(dk)); }
        function three(dk) { return boxes(dk).length === 3; }
        this.stages = [
          stage('見出し「施策」を太字にする', '見出しの文字', function (dk) { return ids(labels(dk)); }, ['Ctrl+B'], function (dk) { var l = labels(dk); return l.length >= 1 && l.every(function (s) { return !!s.st.b; }); }, '増やす前に仕上げておくと、複製したカードにも同じ書式が付く。'),
          stage('箱と見出しをグループにする', '箱と見出し', function (dk) { return ids(boxes(dk).concat(labels(dk))); }, ['Ctrl+G'], carded),
          stage('カードを 3 枚に増やす', 'カード', function (dk) { var c = cardIds(dk); return c[0] || []; }, ['Ctrl+D*2'], function (dk) { return three(dk) && carded(dk) && labels(dk).length === 3; }),
          stage('3 枚目を右へ離して、3 枚が並ぶ幅をとる', '3 枚目のカード（いちばん手前）', function (dk) { var c = cardIds(dk); return c[c.length - 1] || []; }, AL.concat('R'), function (dk) { return three(dk) && span(boxes(dk)).w >= 3 * CW; }, '図形を 1 つだけ選んで揃えると、スライドの端に対して揃う。'),
          stage('3 枚の上端をそろえる', '3 枚のカード', allCards, AL.concat('T'), function (dk) { return three(dk) && allEq(boxes(dk), function (s) { return s.y; }); }),
          stage('3 枚を左右に等間隔にする（重ねない）', '3 枚のカード', allCards, AL.concat('H'), function (dk) { return three(dk) && gapsEq(boxes(dk), 'h'); }),
          stage('3 枚まとめて、スライドの左右の中央に置く', '3 枚のカード', allCards, ['Ctrl+G'].concat(AL, 'C'), function (dk) { if (!three(dk)) return false; var b = span(boxes(dk)); return gapsEq(boxes(dk), 'h') && allEq(boxes(dk), function (s) { return s.y; }) && eq(b.x + b.w / 2, W / 2); }, '3 枚を 1 つのグループにしてから中央揃えにすると、並びを保ったまま真ん中に来る。'),
          saveStage()
        ];
      } }); } });

  kase({ id: 'pcase.final', title: '会議 5 分前。資料を整えて、発表を始める', sub: '重なり → 削除 → 揃える → スライド追加 → 保存 → 発表', minutes: 3, uses: ['Ctrl+Shift+{lbr}', 'Delete', 'Alt', 'Ctrl+M', 'Ctrl+Enter', 'Ctrl+S', 'F5'],
    build: function (rng) { return M({ prompt: '会議まであと 5 分。<b>2 枚目の図を直し、最後に 1 枚足して</b>、保存して、<b>1 枚目から発表</b>を始めて。図形はクリックで選んで構いません。',
      setup: function (d) {
        d.add({ kind: 'title', x: 96, y: 186, w: 768, h: 84, text: 'Project Plan', st: { size: 44, al: 'c' } }); d.add({ kind: 'text', x: 96, y: 288, w: 768, h: 44, text: '2026 年度　全社プロジェクト', st: { size: 22, al: 'c', color: '#5b6472' } });
        newSlide(d); base(d, '2. 進め方');
        var L = rng.shuffle(FLOW).slice(0, 3), dy = rng.shuffle([0, 24, -18]), bx = ids(row(d, L, { gap: 60, dx: [0, rng.pick([-30, -18, 24, 36]), 0], dy: dy }));
        var stamp = d.add({ kind: 'rect', x: 780, y: 96, w: 120, h: 42, text: 'Draft', st: { fill: '#ffffff', line: '#c2362b', color: '#c2362b', size: 20, i: true } }).id;
        var band = d.add({ kind: 'rect', x: 96, y: 246, w: 768, h: 96, st: { fill: '#dfe6f2', line: 'none' } }).id;
        newSlide(d); base(d, '3. 体制'); row(d, ['PMO', '営業', '開発'], { gap: 60, st: PANEL });
        d.cur = 0;
        function s2(dk) { return dk.slides[1].shapes; }
        function bs(dk) { return bx.map(function (id) { return dk.shape(id, true); }); }
        this.stages = [
          stage('2 枚目：背景の帯を、箱の後ろへ送る', '背景の帯', function () { return [band]; }, ['Ctrl+Shift+{lbr}'], function (dk) { var z = s2(dk).map(function (s) { return s.id; }), i = z.indexOf(band); return i >= 0 && bx.every(function (id) { return z.indexOf(id) > i; }); }, '帯が手前にあると、下の箱をクリックで選べない。先に奥へ送る。', 1),
          stage('2 枚目：「Draft」の印を消す', '「Draft」の印', function () { return [stamp]; }, ['Delete'], function (dk) { return !dk.shape(stamp, true); }, '', 1),
          stage('2 枚目：3 つの箱の上端をそろえる', '3 つの箱', function () { return bx; }, AL.concat('T'), function (dk) { var l = bs(dk); return l.every(Boolean) && allEq(l, function (s) { return s.y; }); }, '', 1),
          stage('2 枚目：3 つの箱を左右に等間隔にする', '3 つの箱', function () { return bx; }, AL.concat('H'), function (dk) { var l = bs(dk); return l.every(Boolean) && gapsEq(l, 'h'); }, '', 1),
          stage('最後に 1 枚足して、タイトルを「Next Steps」にする', null, null, ['Ctrl+M', 'Ctrl+Enter', 'type:Next Steps', 'Esc'], function (dk) { return dk.slides.length === 4 && low(titleOf(dk, 3)) === 'next steps'; }, 'Ctrl + M は、開いているスライドのすぐ後ろに足す。Ctrl + Enter でタイトルの枠に入れる。', 2),
          saveStage(),
          stage('1 枚目からスライド ショーを始める', null, null, ['F5'], function (dk) { return !!dk.show && dk.show.idx === 0 && !dk.show.end; }, '発表を始めた状態で完成。保存を先に。')
        ];
      } }); } });

  // ---------- ミッション生成 ----------
  var byId = {};
  ITEMS.forEach(function (it, i) { it.app = 'ppt'; it.order = i; byId[it.id] = it; });
  function fresh(m, seed) {
    var d = new PP.Deck();
    m.seed = seed; m.file = m.file || FILES[seed % FILES.length]; m.who = WHO[(seed >> 3) % WHO.length];
    d.fileName = m.file; m.setup(d);
    if (!m.keepUndo) { d.undoStack = []; d.redoStack = []; }
    d.saved = !m.dirty; d.toast = null; d.clip = null; d.fmtClip = null;
    m.book = d;
    return d;
  }
  function build(id, variantIndex, seed) {
    var it = byId[id];
    seed = seed === undefined ? Math.floor(Math.random() * 1e9) : seed;
    var rng = RNG(seed), vi = variantIndex === undefined || variantIndex === null ? Math.floor(rng.next() * it.variants.length) : variantIndex % it.variants.length;
    var m = it.variants[vi](RNG(seed + 7919 * (vi + 1)));
    m.item = it; m.variant = vi;
    fresh(m, seed);
    if (m.par === undefined) m.par = KEYS.strokes(m.keys);
    return m;
  }

  var caseById = {};
  CASES.forEach(function (c) { c.app = 'ppt'; caseById[c.id] = c; });
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function buildCase(id, seed) {
    var cs = caseById[id];
    seed = seed === undefined ? Math.floor(Math.random() * 1e9) : seed;
    var m = cs.build(RNG(seed));
    m.item = cs; m.kase = cs; m.variant = 0; m.dirty = true; m.mouse = true;
    var d = fresh(m, seed);
    d.sel = [];
    function picked(s) { return s.pick ? s.pick(d) : []; }
    m.checks = function (dk) { return m.stages.map(function (s) { var ok = false; try { ok = !!s.ok(dk); } catch (e) { ok = false; } return [s.label, ok]; }); };
    m.goal = function (dk) { return dk.mode === 'ready' && !dk.keytip && m.checks(dk).every(function (c) { return c[1]; }); };
    // 手本のキーは「そのスライドを開いて、決まった図形を選んだ状態」から始まる
    m.atOk = function (s) {
      if (d.show || d.mode !== 'ready') return false;
      if (s.slide !== undefined && d.cur !== s.slide) return false;
      if (!s.pick) return true;
      var want = picked(s), sel = d.sel;
      d.units().forEach(function (u) { if (u.ids.some(function (x) { return want.indexOf(x) >= 0; })) u.ids.forEach(function (x) { if (want.indexOf(x) < 0) want.push(x); }); });
      return want.length > 0 && want.length === sel.length && want.every(function (x) { return sel.indexOf(x) >= 0; });
    };
    m.selectFor = function (s) { if (d.show) d.show = null; if (s.slide !== undefined) d.go(s.slide); if (s.pick) d.select(picked(s)); };
    m.ghostOf = function (s) {
      var sl = s.slide === undefined ? d.cur : s.slide;
      return picked(s).map(function (x) { var q = d.shape(x, true); return q ? { x: q.x, y: q.y, w: q.w, h: Math.max(q.h, 6), slide: sl, label: 'これを選ぶ' } : null; }).filter(Boolean);
    };
    m.atText = function (s) {
      var p = [];
      if (s.slide !== undefined) p.push('<b>' + (s.slide + 1) + ' 枚目</b>のスライドを開く（PageDown / PageUp）');
      if (s.pick) p.push('<b>' + esc(s.at) + '</b>を選ぶ（オレンジの枠をクリック。2 つ目からは Shift を押しながらクリック）');
      return p.length ? 'まず ' + p.join('。次に ') + '。できたら：' : '';
    };
    m.atLabel = function (s) { return (s.slide !== undefined ? (s.slide + 1) + ' 枚目' + (s.at ? 'の' : '') : '') + (s.at || ''); };
    m.keys = []; m.stages.forEach(function (s) { m.keys = m.keys.concat(s.keys); });
    m.par = KEYS.strokes(m.keys);
    return m;
  }

  root.PPT = { LEVELS: LEVELS, ITEMS: ITEMS, byId: byId, build: build, RNG: RNG, CASES: CASES, caseById: caseById, buildCase: buildCase };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.PPT;
})(typeof window !== 'undefined' ? window : globalThis);
