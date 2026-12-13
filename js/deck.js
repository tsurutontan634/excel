/* deck.js — PowerPoint 風のスライド編集エンジン（図形の選択・移動・整列・重なり順・グループ、文字、スライド、スライドショー）
   画面には依存しない。キーイベント {key, code, ctrl, shift, alt} を受け取って状態だけを変える。座標の単位は pt（スライドは 960 × 540） */
(function (root) {
  'use strict';
  var SW = 960, SH = 540;
  var NUDGE = 6, FINE = 1;          // 矢印 1 回の移動量（グリッド 1 目盛り）と、Ctrl を押しながらの微調整
  var GROW = 6, ROT = 15, DUP = 18; // Shift+矢印の伸び縮み、Alt+←→の回転、複製・貼り付けのずらし幅
  var SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];
  var MODS = { Control: 1, Shift: 1, Alt: 1, Meta: 1, CapsLock: 1, OS: 1, AltGraph: 1 };
  var ARROWS = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0] };
  function clone(o) { return JSON.parse(JSON.stringify(o)); }
  function r2(v) { return Math.round(v * 100) / 100; }
  function same(a, b) { return a.length === b.length && a.every(function (x, i) { return x === b[i]; }); }

  var BOX = { fill: '#dce6f7', line: '#4a6fbd', color: '#1c2540', size: 18, al: 'c' };
  var DEFAULTS = {
    rect: BOX, round: BOX, oval: BOX, chev: { fill: '#2f5fc4', line: 'none', color: '#ffffff', size: 18, al: 'c', b: true },
    text: { fill: 'none', line: 'none', color: '#222222', size: 18, al: 'l' },
    title: { fill: 'none', line: 'none', color: '#1c2540', size: 32, al: 'l', b: true },
    body: { fill: 'none', line: 'none', color: '#333333', size: 20, al: 'l' },
    line: { fill: 'none', line: '#5b6472', color: '#222222', size: 18, al: 'c' },
    arrow: { fill: 'none', line: '#5b6472', color: '#222222', size: 18, al: 'c' }
  };
  var PROMPT = { title: 'タイトルを入力', body: 'テキストを入力' };

  // リボン。tip は Alt を押したあとに順番に押すキー。cmd のないボタンは見た目だけ（練習対象外）
  var ALIGN_MENU = [
    { label: '左揃え', tip: 'L', cmd: 'alLeft' }, { label: '左右中央揃え', tip: 'C', cmd: 'alCenter' }, { label: '右揃え', tip: 'R', cmd: 'alRight' },
    { label: '上揃え', tip: 'T', cmd: 'alTop' }, { label: '上下中央揃え', tip: 'M', cmd: 'alMiddle' }, { label: '下揃え', tip: 'B', cmd: 'alBottom' },
    { label: '左右に整列', tip: 'H', cmd: 'distH', sep: true }, { label: '上下に整列', tip: 'V', cmd: 'distV' }
  ];
  var RIBBON = [
    { id: 'file', label: 'ファイル', tip: 'F', groups: [] },
    { id: 'home', label: 'ホーム', tip: 'H', groups: [
      { label: 'クリップボード', items: [
        { label: '貼り付け', tip: 'V', icon: '📋', big: true, cmd: 'paste' },
        { label: '切り取り', tip: 'X', icon: '✂', cmd: 'cut' }, { label: 'コピー', tip: 'C', icon: '⧉', cmd: 'copy' },
        { label: '書式のコピー/貼り付け', tip: 'FP', icon: '🖌', cmd: null }] },
      { label: 'スライド', items: [
        { label: '新しいスライド', tip: 'I', icon: '▤', big: true, cmd: 'newSlide' },
        { label: 'レイアウト', tip: 'L', icon: '▦', cmd: null }, { label: 'リセット', tip: 'Q', icon: '↺', cmd: null }] },
      { label: 'フォント', items: [
        { label: '太字', tip: '1', icon: 'B', cls: 'b', cmd: 'bold' }, { label: '斜体', tip: '2', icon: 'I', cls: 'i', cmd: 'italic' }, { label: '下線', tip: '3', icon: 'U', cls: 'u', cmd: 'underline' },
        { label: 'フォント サイズの拡大', tip: 'FG', icon: 'A▴', cmd: 'sizeUp' }, { label: 'フォント サイズの縮小', tip: 'FK', icon: 'A▾', cmd: 'sizeDown' },
        { label: 'フォントの色', tip: 'FC', icon: 'A', cls: 'fc', cmd: null }] },
      { label: '段落', items: [
        { label: '左揃え', tip: 'AL', icon: '⇤', cmd: 'textLeft' }, { label: '中央揃え', tip: 'AC', icon: '↔', cmd: 'textCenter' }, { label: '右揃え', tip: 'AR', icon: '⇥', cmd: 'textRight' }] },
      { label: '図形描画', items: [
        { label: '図形', tip: 'SH', icon: '◇', big: true, cmd: null },
        { label: '配置', tip: 'G', icon: '▣', big: true, menu: [
          { label: '最前面へ移動', tip: 'R', cmd: 'front' }, { label: '最背面へ移動', tip: 'K', cmd: 'back' },
          { label: '前面へ移動', tip: 'F', cmd: 'forward' }, { label: '背面へ移動', tip: 'B', cmd: 'backward' },
          { label: 'グループ化', tip: 'G', cmd: 'group', sep: true }, { label: 'グループ解除', tip: 'U', cmd: 'ungroup' },
          { label: '配置', tip: 'A', menu: ALIGN_MENU, sep: true }] },
        { label: '図形の塗りつぶし', tip: 'SF', icon: '🪣', cmd: null }, { label: '図形の枠線', tip: 'SO', icon: '▭', cmd: null }] }
    ] },
    { id: 'insert', label: '挿入', tip: 'N', groups: [] },
    { id: 'design', label: 'デザイン', tip: 'G', groups: [] },
    { id: 'trans', label: '画面切り替え', tip: 'K', groups: [] },
    { id: 'anim', label: 'アニメーション', tip: 'A', groups: [] },
    { id: 'show', label: 'スライド ショー', tip: 'S', groups: [
      { label: 'スライド ショーの開始', items: [
        { label: '最初から', tip: 'B', icon: '▶', big: true, cmd: 'showStart' }, { label: '現在のスライドから', tip: 'C', icon: '▷', big: true, cmd: 'showHere' }] }] },
    { id: 'review', label: '校閲', tip: 'R', groups: [] },
    { id: 'view', label: '表示', tip: 'W', groups: [] }
  ];

  function paras(text) {
    if (text === undefined || text === null || text === '') return [];
    if (Array.isArray(text)) return text.map(function (p) { return typeof p === 'string' ? { t: p, lv: 0 } : { t: p.t, lv: p.lv || 0 }; });
    return String(text).split('\n').map(function (t) { return { t: t, lv: 0 }; });
  }
  function hasText(sh) { return sh.text.some(function (p) { return p.t !== ''; }); }
  function plain(sh) { return sh.text.map(function (p) { return p.t; }).join('\n'); }
  function canText(sh) { return sh.kind !== 'line' && sh.kind !== 'arrow'; }

  function Deck() {
    this.slides = [{ shapes: [] }]; this.cur = 0;
    this.sel = [];                         // 選択中の図形の id（グループは中身を全部入れる）
    this.mode = 'ready';                   // ready: 図形を選ぶ / text: 図形の中の文字を編集
    this.edit = null;                      // {id, p, o, all} 文字カーソル（段落・位置）。all=文字を全部選択中
    this.show = null;                      // スライドショー中は {idx, black, num, end}
    this.keytip = null; this.alt = { down: false, used: false }; this.ribbonTab = 'home';
    this.undoStack = []; this.redoStack = []; this.clip = null; this.fmtClip = null; this.lastDup = null;
    this.saved = true; this.saveCount = 0; this.guides = false; this.grid = false;
    this.toast = null; this.fileName = '提案書_ドラフト.pptx'; this.nextId = 1; this.view = {};
    this._typing = false;
  }
  var D = Deck.prototype;
  Object.defineProperty(D, 'slide', { get: function () { return this.slides[this.cur]; } });
  D.say = function (t) { this.toast = { text: t, at: Date.now() }; };

  // ----- 組み立て（課題の準備用） -----
  D.add = function (o, slideIdx) {
    var st = Object.assign({}, DEFAULTS[o.kind] || BOX, o.st || {});
    var sh = { id: 's' + (this.nextId++), kind: o.kind, x: o.x, y: o.y, w: o.w, h: o.h === undefined ? 0 : o.h, rot: o.rot || 0, text: paras(o.text), st: st, g: null, name: o.name || '' };
    this.slides[slideIdx === undefined ? this.cur : slideIdx].shapes.push(sh);
    return sh;
  };
  D.addSlide = function (title, body) {
    var s = { shapes: [] }; this.slides.push(s); var i = this.slides.length - 1;
    this.add({ kind: 'title', x: 60, y: 34, w: 840, h: 64, text: title || '' }, i);
    if (body !== false) this.add({ kind: 'body', x: 60, y: 122, w: 840, h: 360, text: body || '' }, i);
    return i;
  };
  D.shape = function (id, anySlide) {
    var list = this.slide.shapes, i;
    for (i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
    if (anySlide) for (var s = 0; s < this.slides.length; s++) for (i = 0; i < this.slides[s].shapes.length; i++) if (this.slides[s].shapes[i].id === id) return this.slides[s].shapes[i];
    return null;
  };
  D.plain = function (id) { var sh = this.shape(id, true); return sh ? plain(sh) : ''; };
  // 重なり順（奥 → 手前）に並んだ「まとまり」。グループは 1 つのまとまりとして扱う
  D.units = function () {
    var out = [], byG = {};
    this.slide.shapes.forEach(function (sh) {
      if (sh.g) { if (!byG[sh.g]) { byG[sh.g] = { ids: [], g: sh.g }; out.push(byG[sh.g]); } byG[sh.g].ids.push(sh.id); }
      else out.push({ ids: [sh.id], g: null });
    });
    return out;
  };
  D.selUnits = function () { var sel = this.sel; return this.units().filter(function (u) { return u.ids.some(function (id) { return sel.indexOf(id) >= 0; }); }); };
  D.select = function (ids) {
    var want = ids || [], out = [];
    this.units().forEach(function (u) { if (u.ids.some(function (id) { return want.indexOf(id) >= 0; })) u.ids.forEach(function (id) { out.push(id); }); });
    this.sel = out; this.mode = 'ready'; this.edit = null; this._typing = false;
  };
  D.bounds = function (ids) {
    var x1 = Infinity, y1 = Infinity, x2 = -Infinity, y2 = -Infinity, self = this;
    ids.forEach(function (id) { var s = self.shape(id); if (!s) return; x1 = Math.min(x1, s.x); y1 = Math.min(y1, s.y); x2 = Math.max(x2, s.x + s.w); y2 = Math.max(y2, s.y + s.h); });
    return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
  };
  // マウスで図形をクリックしたとき（add=Shift か Ctrl を押しながら）。何もないところは id=null
  D.pick = function (id, add) {
    if (this.show) return false;
    this.keytip = null;
    var u = id ? this.units().filter(function (q) { return q.ids.indexOf(id) >= 0; })[0] : null;
    if (!u) { if (!add) this.select([]); return true; }
    if (!add) { this.select(u.ids); return true; }
    var on = u.ids.some(function (x) { return this.sel.indexOf(x) >= 0; }, this), cur = this.sel.slice();
    this.select(on ? cur.filter(function (x) { return u.ids.indexOf(x) < 0; }) : cur.concat(u.ids));
    return true;
  };

  // ----- 元に戻す -----
  D.snap = function () { return JSON.stringify({ slides: this.slides, cur: this.cur, sel: this.sel, nextId: this.nextId }); };
  D.restore = function (str) { var o = JSON.parse(str); this.slides = o.slides; this.cur = o.cur; this.sel = o.sel; this.nextId = o.nextId; this.mode = 'ready'; this.edit = null; this.lastDup = null; this._typing = false; };
  D.pushUndo = function () { this.undoStack.push(this.snap()); if (this.undoStack.length > 60) this.undoStack.shift(); this.redoStack = []; this.saved = false; };
  D.undo = function () { if (!this.undoStack.length) return false; this.redoStack.push(this.snap()); this.restore(this.undoStack.pop()); this.saved = false; return true; };
  D.redo = function () { if (!this.redoStack.length) return false; this.undoStack.push(this.snap()); this.restore(this.redoStack.pop()); this.saved = false; return true; };

  // ----- コマンド -----
  D.cmd = function (name, arg) {
    var fn = this['c_' + name];
    if (!fn) { this.say('この機能は練習対象外です'); return false; }
    return fn.call(this, arg) !== false;
  };
  D.need = function (n) { if (this.selUnits().length >= (n || 1)) return true; this.say(n > 1 ? '図形を ' + n + ' つ以上選んでから使います' : '先に図形を選びます（Tab かクリック）'); return false; };
  D.targets = function () { var self = this; return this.sel.map(function (id) { return self.shape(id); }).filter(Boolean); };
  D.each = function (fn) { this.targets().forEach(fn); };

  D.c_nudge = function (a) { if (!this.need()) return false; this.pushUndo(); this.each(function (s) { s.x = r2(s.x + a.dx); s.y = r2(s.y + a.dy); }); };
  // 伸び縮みは図形の中心を動かさない
  D.c_resize = function (a) {
    if (!this.need()) return false; this.pushUndo();
    this.each(function (s) {
      var nw = Math.max(6, s.w + a.dw), nh = s.kind === 'line' || s.kind === 'arrow' ? s.h : Math.max(6, s.h + a.dh);
      s.x = r2(s.x + (s.w - nw) / 2); s.y = r2(s.y + (s.h - nh) / 2); s.w = r2(nw); s.h = r2(nh);
    });
  };
  D.c_rotate = function (deg) { if (!this.need()) return false; this.pushUndo(); this.each(function (s) { s.rot = ((s.rot + deg) % 360 + 360) % 360; }); };
  D.c_delete = function () {
    if (!this.need()) return false; this.pushUndo();
    var sel = this.sel; this.slide.shapes = this.slide.shapes.filter(function (s) { return sel.indexOf(s.id) < 0; }); this.sel = [];
  };
  // 図形を写して新しい id を振る。グループも新しい番号に振り直す
  D.copies = function (list, dx, dy) {
    var self = this, gmap = {};
    return list.map(function (s) {
      var c = clone(s); c.id = 's' + (self.nextId++); c.x = r2(c.x + dx); c.y = r2(c.y + dy);
      if (c.g) { if (!gmap[c.g]) gmap[c.g] = 'g' + (self.nextId++); c.g = gmap[c.g]; }
      return c;
    });
  };
  // 複製。複製したものを動かしてからもう一度複製すると、同じ間隔でもう 1 つ増える
  D.c_duplicate = function () {
    if (!this.need()) return false;
    var src = this.targets(), dx = DUP, dy = DUP, ld = this.lastDup;
    if (ld && same(ld.dup, this.sel)) { var a = this.shape(ld.src[0]), b = this.shape(ld.dup[0]); if (a && b) { dx = b.x - a.x; dy = b.y - a.y; } }
    this.pushUndo();
    var made = this.copies(src, dx, dy), shapes = this.slide.shapes;
    made.forEach(function (c) { shapes.push(c); });
    this.lastDup = { src: src.map(function (s) { return s.id; }), dup: made.map(function (s) { return s.id; }) };
    this.sel = this.lastDup.dup.slice();
  };
  D.c_copy = function () { if (!this.need()) return false; this.clip = { shapes: clone(this.targets()), slide: this.cur, n: 0, cut: false }; };
  D.c_cut = function () { if (!this.need()) return false; this.clip = { shapes: clone(this.targets()), slide: this.cur, n: 0, cut: true }; this.c_delete(); };
  D.c_paste = function () {
    var cl = this.clip; if (!cl) { this.say('クリップボードが空です'); return false; }
    this.pushUndo();
    var off = cl.cut || cl.slide !== this.cur ? 0 : DUP * (++cl.n);   // 同じスライドに貼るときは少しずらす。別のスライドなら同じ位置
    var made = this.copies(cl.shapes, off, off), shapes = this.slide.shapes;
    made.forEach(function (c) { shapes.push(c); });
    this.sel = made.map(function (s) { return s.id; }); this.mode = 'ready'; this.edit = null;
  };
  D.c_selectAll = function () { this.select(this.slide.shapes.map(function (s) { return s.id; })); };

  D.c_group = function () {
    if (!this.need(2)) return false; this.pushUndo();
    var sel = this.sel, gid = 'g' + (this.nextId++), list = this.slide.shapes, top = -1, i;
    for (i = 0; i < list.length; i++) if (sel.indexOf(list[i].id) >= 0) top = i;
    var inside = list.filter(function (s) { return sel.indexOf(s.id) >= 0; }), below = list.slice(0, top + 1).filter(function (s) { return sel.indexOf(s.id) < 0; }), above = list.slice(top + 1);
    inside.forEach(function (s) { s.g = gid; });
    this.slide.shapes = below.concat(inside, above);
  };
  D.c_ungroup = function () {
    if (!this.targets().some(function (s) { return s.g; })) { this.say('グループになっている図形を選んでから使います'); return false; }
    this.pushUndo(); this.each(function (s) { s.g = null; });
  };
  D.reorder = function (fn) {
    if (!this.need()) return false; this.pushUndo();
    var us = this.units(), sel = this.sel, self = this;
    us.forEach(function (u) { u.on = u.ids.some(function (id) { return sel.indexOf(id) >= 0; }); });
    us = fn(us);
    var out = []; us.forEach(function (u) { u.ids.forEach(function (id) { out.push(self.shape(id)); }); });
    this.slide.shapes = out;
  };
  D.c_front = function () { return this.reorder(function (us) { return us.filter(function (u) { return !u.on; }).concat(us.filter(function (u) { return u.on; })); }); };
  D.c_back = function () { return this.reorder(function (us) { return us.filter(function (u) { return u.on; }).concat(us.filter(function (u) { return !u.on; })); }); };
  D.c_forward = function () { return this.reorder(function (us) { for (var i = us.length - 2; i >= 0; i--) if (us[i].on && !us[i + 1].on) { var t = us[i]; us[i] = us[i + 1]; us[i + 1] = t; } return us; }); };
  D.c_backward = function () { return this.reorder(function (us) { for (var i = 1; i < us.length; i++) if (us[i].on && !us[i - 1].on) { var t = us[i]; us[i] = us[i - 1]; us[i - 1] = t; } return us; }); };

  // 配置。1 つだけ選んでいるときはスライドに対して、2 つ以上なら選んだ図形どうしで揃える
  D.align = function (how) {
    var us = this.selUnits(), self = this; if (!this.need()) return false;
    this.pushUndo();
    var ref = us.length === 1 ? { x: 0, y: 0, w: SW, h: SH } : this.bounds(this.sel);
    us.forEach(function (u) {
      var b = self.bounds(u.ids), dx = 0, dy = 0;
      if (how === 'left') dx = ref.x - b.x; else if (how === 'center') dx = ref.x + ref.w / 2 - (b.x + b.w / 2); else if (how === 'right') dx = ref.x + ref.w - (b.x + b.w);
      else if (how === 'top') dy = ref.y - b.y; else if (how === 'middle') dy = ref.y + ref.h / 2 - (b.y + b.h / 2); else if (how === 'bottom') dy = ref.y + ref.h - (b.y + b.h);
      u.ids.forEach(function (id) { var s = self.shape(id); s.x = r2(s.x + dx); s.y = r2(s.y + dy); });
    });
  };
  // 等間隔。両端の図形は動かさず、あいだの図形を、すき間が同じになるように置き直す
  D.distribute = function (axis) {
    var us = this.selUnits(), self = this;
    if (us.length < 3) { this.say('等間隔にするには、図形を 3 つ以上選びます'); return false; }
    this.pushUndo();
    var P = axis === 'h' ? 'x' : 'y', S = axis === 'h' ? 'w' : 'h';
    var bs = us.map(function (u) { return { u: u, b: self.bounds(u.ids) }; }).sort(function (a, b) { return a.b[P] - b.b[P] || a.b[P] + a.b[S] - b.b[P] - b.b[S]; });
    var first = bs[0].b[P], end = Math.max.apply(null, bs.map(function (q) { return q.b[P] + q.b[S]; })), sum = bs.reduce(function (p, q) { return p + q.b[S]; }, 0);
    var gap = (end - first - sum) / (bs.length - 1), pos = first;
    bs.forEach(function (q) { var d = pos - q.b[P]; q.u.ids.forEach(function (id) { var s = self.shape(id); s[P] = r2(s[P] + d); }); pos += q.b[S] + gap; });
  };
  D.c_alLeft = function () { return this.align('left'); }; D.c_alCenter = function () { return this.align('center'); }; D.c_alRight = function () { return this.align('right'); };
  D.c_alTop = function () { return this.align('top'); }; D.c_alMiddle = function () { return this.align('middle'); }; D.c_alBottom = function () { return this.align('bottom'); };
  D.c_distH = function () { return this.distribute('h'); }; D.c_distV = function () { return this.distribute('v'); };

  // 文字の書式。図形を選んでいるときも、文字の編集中も、その図形の文字全体に効く
  function toggler(key) { return function () { var t = this.targets(); if (!this.need()) return false; var on = !t[0].st[key]; this.pushUndo(); this.each(function (s) { if (on) s.st[key] = true; else delete s.st[key]; }); }; }
  D.c_bold = toggler('b'); D.c_italic = toggler('i'); D.c_underline = toggler('u');
  function setAl(v) { return function () { if (!this.need()) return false; this.pushUndo(); this.each(function (s) { s.st.al = v; }); }; }
  D.c_textLeft = setAl('l'); D.c_textCenter = setAl('c'); D.c_textRight = setAl('r'); D.c_textJustify = setAl('j');
  D.c_sizeUp = function () { if (!this.need()) return false; this.pushUndo(); this.each(function (s) { var n = SIZES.filter(function (z) { return z > s.st.size; })[0]; if (n) s.st.size = n; }); };
  D.c_sizeDown = function () { if (!this.need()) return false; this.pushUndo(); this.each(function (s) { var n = SIZES.filter(function (z) { return z < s.st.size; }).pop(); if (n) s.st.size = n; }); };
  D.c_fmtCopy = function () { if (!this.need()) return false; this.fmtClip = clone(this.targets()[0].st); this.say('書式をコピーしました'); };
  D.c_fmtPaste = function () {
    if (!this.fmtClip) { this.say('先に Ctrl + Shift + C で書式をコピーします'); return false; }
    if (!this.need()) return false; this.pushUndo(); var f = this.fmtClip; this.each(function (s) { s.st = clone(f); });
  };

  // スライド
  D.c_newSlide = function () {
    this.pushUndo();
    var s = { shapes: [] }; this.slides.splice(this.cur + 1, 0, s); this.cur++;
    this.add({ kind: 'title', x: 60, y: 34, w: 840, h: 64 }); this.add({ kind: 'body', x: 60, y: 122, w: 840, h: 360 });
    this.sel = []; this.mode = 'ready'; this.edit = null;
  };
  D.c_dupSlide = function () {
    this.pushUndo();
    var s = { shapes: this.copies(this.slide.shapes, 0, 0) }; this.slides.splice(this.cur + 1, 0, s); this.cur++;
    this.sel = []; this.mode = 'ready'; this.edit = null;
  };
  D.go = function (i) { i = Math.max(0, Math.min(this.slides.length - 1, i)); if (i !== this.cur) { this.cur = i; this.sel = []; } this.mode = 'ready'; this.edit = null; };
  D.c_save = function () { this.saved = true; this.saveCount++; this.say('保存しました'); };
  D.c_showStart = function () { this.mode = 'ready'; this.edit = null; this.show = { idx: 0, black: null, num: '', end: false }; };
  D.c_showHere = function () { this.mode = 'ready'; this.edit = null; this.show = { idx: this.cur, black: null, num: '', end: false }; };

  // ----- 文字の編集 -----
  D.enterText = function (id, all) {
    var sh = this.shape(id); if (!sh || !canText(sh)) { this.say('この図形には文字を入れられません'); return false; }
    if (!sh.text.length) sh.text = [{ t: '', lv: 0 }];
    var p = sh.text.length - 1;
    this.sel = [id]; this.mode = 'text'; this.edit = { id: id, p: p, o: sh.text[p].t.length, all: !!all && hasText(sh) }; this._typing = false;
    return true;
  };
  D.placeholders = function () { return this.slide.shapes.filter(function (s) { return s.kind === 'title' || s.kind === 'body'; }); };
  // Ctrl+Enter：次のプレースホルダーへ。最後なら新しいスライドを足して、そのタイトルへ
  D.nextPlaceholder = function () {
    var ph = this.placeholders(), cur = this.edit ? this.edit.id : (this.sel.length === 1 ? this.sel[0] : null), i = -1;
    ph.forEach(function (s, k) { if (s.id === cur) i = k; });
    if (i + 1 < ph.length) return this.enterText(ph[i + 1].id, true);
    this.c_newSlide(); return this.enterText(this.placeholders()[0].id, true);
  };
  D.typeBegin = function () { if (!this._typing) { this.pushUndo(); this._typing = true; } };

  // ----- キー処理 -----
  D.handleKey = function (e) {
    if (e.key === 'Alt') { if (!this.alt.down) { this.alt.down = true; this.alt.used = false; } return false; }
    if (MODS[e.key]) return false;
    if (this.alt.down && !e.alt) this.alt.down = false;
    if (this.alt.down) this.alt.used = true;
    this.toast = null;
    if (this.show) return this.showKey(e);
    if (this.keytip) return this.keytipKey(e);
    if (this.mode === 'text') return this.textKey(e);
    return this.readyKey(e);
  };
  // Alt を単独で押して離したらキーヒントを出す。戻り値 true = 1 打として数える
  D.handleKeyUp = function (e) {
    if (e.key !== 'Alt') return false;
    var tap = this.alt.down && !this.alt.used;
    this.alt.down = false; this.alt.used = false;
    if (!tap || this.show) return false;
    this.keytip = this.keytip ? null : { tab: null, prefix: '', menu: null, sub: null };
    return true;
  };

  // 図形を選んでいても文字の編集中でも共通のキー。処理したら true
  D.commonKey = function (e) {
    var key = e.key, code = e.code || '', ctrl = !!e.ctrl, shift = !!e.shift, alt = !!e.alt;
    var L = /^Key[A-Z]$/.test(code) ? code.slice(3) : '';
    if (key === 'F5') { this.cmd(shift ? 'showHere' : 'showStart'); return true; }
    if (key === 'F9' && alt) { this.guides = !this.guides; this.say(this.guides ? 'ガイドを表示しました' : 'ガイドを隠しました'); return true; }
    if (key === 'F9' && shift) { this.grid = !this.grid; this.say(this.grid ? 'グリッド線を表示しました' : 'グリッド線を隠しました'); return true; }
    if (key === 'F10' && !shift && !alt) { this.keytip = { tab: null, prefix: '', menu: null, sub: null }; return true; }
    if (key === 'PageDown' || key === 'PageUp') { this.go(this.cur + (key === 'PageDown' ? 1 : -1)); return true; }
    if (alt && !ctrl && !shift && (L || /^Digit\d$/.test(code))) { this.keytip = { tab: null, prefix: '', menu: null, sub: null }; return this.keytipKey(e); }
    if (!ctrl || alt) return false;
    if (key === 'Enter') { this.nextPlaceholder(); return true; }
    if (shift) {
      if (L === 'C') { this.cmd('fmtCopy'); return true; }
      if (L === 'V') { this.cmd('fmtPaste'); return true; }
      if (L === 'G') { this.cmd('ungroup'); return true; }
      if (L === 'D') { this.cmd('dupSlide'); return true; }
      if (L === 'Z') { this.redo(); return true; }
      if (key === '>' || code === 'Period') { this.cmd('sizeUp'); return true; }
      if (key === '<' || code === 'Comma') { this.cmd('sizeDown'); return true; }
      return false;
    }
    switch (L) {
      case 'B': this.cmd('bold'); return true;
      case 'I': this.cmd('italic'); return true;
      case 'U': this.cmd('underline'); return true;
      case 'E': this.cmd('textCenter'); return true;
      case 'L': this.cmd('textLeft'); return true;
      case 'R': this.cmd('textRight'); return true;
      case 'J': this.cmd('textJustify'); return true;
      case 'M': this.cmd('newSlide'); return true;
      case 'S': this.cmd('save'); return true;
      case 'Z': if (!this.undo()) this.say('これ以上戻せません'); return true;
      case 'Y': if (!this.redo()) this.say('やり直す操作がありません'); return true;
    }
    return false;
  };

  D.readyKey = function (e) {
    var key = e.key, code = e.code || '', ctrl = !!e.ctrl, shift = !!e.shift, alt = !!e.alt;
    var L = /^Key[A-Z]$/.test(code) ? code.slice(3) : '', one = this.sel.length === 1 ? this.shape(this.sel[0]) : null;
    if (ARROWS[key]) {
      var a = ARROWS[key];
      if (alt && !shift) { if (a[0]) this.cmd('rotate', a[0] * (ctrl ? 1 : ROT)); else this.say('回転は Alt + ← / →'); return true; }
      if (alt) { this.say('段落の上げ下げは、文字の編集中に使います'); return true; }
      if (!this.sel.length) { this.say('先に図形を選びます（Tab かクリック）'); return true; }
      // Shift+→ で幅が広がり、Shift+↑ で高さが増える
      if (shift) this.cmd('resize', { dw: a[0] * (ctrl ? FINE : GROW), dh: -a[1] * (ctrl ? FINE : GROW) });
      else this.cmd('nudge', { dx: a[0] * (ctrl ? FINE : NUDGE), dy: a[1] * (ctrl ? FINE : NUDGE) });
      return true;
    }
    if (key === 'Tab') {
      var us = this.units(); if (!us.length) return true;
      var sel = this.sel, i = -1; us.forEach(function (u, k) { if (u.ids.some(function (id) { return sel.indexOf(id) >= 0; })) i = shift ? (i < 0 ? k : i) : k; });
      i = i < 0 ? (shift ? us.length - 1 : 0) : (i + (shift ? -1 : 1) + us.length) % us.length;
      this.select(us[i].ids); return true;
    }
    if (key === 'Escape') { this.sel = []; return true; }
    if (key === 'Delete' || key === 'Backspace') { this.cmd('delete'); return true; }
    if (key === 'Home' || key === 'End') { this.go(key === 'Home' ? 0 : this.slides.length - 1); return true; }
    if (key === 'Enter' && !ctrl) { if (one) this.enterText(one.id, true); else this.say(this.sel.length ? '文字を入れるのは、図形を 1 つだけ選んだとき' : '先に図形を選びます（Tab かクリック）'); return true; }
    if (key === 'F2') { if (one) this.enterText(one.id, true); else this.say('図形を 1 つ選んでから使います'); return true; }
    if (ctrl && !alt) {
      if (key === '[' || key === '{') { this.cmd(shift ? 'back' : 'backward'); return true; }
      if (key === ']' || key === '}') { this.cmd(shift ? 'front' : 'forward'); return true; }
      if (!shift) switch (L) {
        case 'A': this.cmd('selectAll'); return true;
        case 'C': this.cmd('copy'); return true;
        case 'X': this.cmd('cut'); return true;
        case 'V': this.cmd('paste'); return true;
        case 'D': this.cmd('duplicate'); return true;
        case 'G': this.cmd('group'); return true;
      }
    }
    if (this.commonKey(e)) return true;
    if (!ctrl && !alt && key && key.length === 1 && one && canText(one)) { this.enterText(one.id, false); return this.textKey(e); }   // 図形を選んだまま打ち始めると、文字の末尾に続けて入る
    return false;
  };

  D.textKey = function (e) {
    var key = e.key, code = e.code || '', ctrl = !!e.ctrl, shift = !!e.shift, alt = !!e.alt, ed = this.edit, sh = this.shape(ed.id), T = sh.text;
    var L = /^Key[A-Z]$/.test(code) ? code.slice(3) : '', self = this;
    var typing = !ctrl && !alt && (key === 'Backspace' || key === 'Delete' || key === 'Enter' || (key && key.length === 1));
    if (!typing) this._typing = false;
    function wipe() { var lv = T[0] ? T[0].lv : 0; T.splice(0, T.length, { t: '', lv: lv }); ed.p = 0; ed.o = 0; ed.all = false; }
    function level(d) {
      if (sh.kind !== 'body') { self.say('レベルの上げ下げは、箇条書きのプレースホルダーで使います'); return; }
      var lv = Math.max(0, Math.min(4, T[ed.p].lv + d)); if (lv === T[ed.p].lv) return;
      self.pushUndo(); T[ed.p].lv = lv;
    }
    if (key === 'Escape' || key === 'F2') { this.mode = 'ready'; this.edit = null; return true; }
    if (ARROWS[key]) {
      var a = ARROWS[key];
      if (alt && shift) {
        if (a[0]) level(a[0]);
        else { var q = ed.p + a[1]; if (q >= 0 && q < T.length) { this.pushUndo(); var t = T[ed.p]; T[ed.p] = T[q]; T[q] = t; ed.p = q; } }
        ed.all = false; return true;
      }
      if (alt) return true;
      ed.all = false;
      if (a[0] < 0) { if (ed.o > 0) ed.o--; else if (ed.p > 0) { ed.p--; ed.o = T[ed.p].t.length; } }
      else if (a[0] > 0) { if (ed.o < T[ed.p].t.length) ed.o++; else if (ed.p < T.length - 1) { ed.p++; ed.o = 0; } }
      else { var np = ed.p + a[1]; if (np >= 0 && np < T.length) { ed.p = np; ed.o = Math.min(ed.o, T[np].t.length); } }
      return true;
    }
    if (key === 'Home') { ed.all = false; if (ctrl) ed.p = 0; ed.o = 0; return true; }
    if (key === 'End') { ed.all = false; if (ctrl) ed.p = T.length - 1; ed.o = T[ed.p].t.length; return true; }
    if (key === 'Tab') { if (ed.o === 0 || ed.all) level(shift ? -1 : 1); else this.say('レベルを変えるのは行の先頭で Tab。途中なら Alt + Shift + → / ←'); return true; }
    if (ctrl && !alt && !shift && L === 'A') { ed.all = hasText(sh); return true; }
    if (ctrl && !alt && !shift && (L === 'D' || L === 'G')) { this.say('図形そのものへの操作は、Esc で文字の編集を抜けてから'); return true; }
    if (this.commonKey(e)) return true;
    if (ctrl || alt) return false;
    if (key === 'Enter') {
      this.typeBegin(); if (ed.all) wipe();
      var rest = T[ed.p].t.slice(ed.o); T[ed.p].t = T[ed.p].t.slice(0, ed.o); T.splice(ed.p + 1, 0, { t: rest, lv: T[ed.p].lv }); ed.p++; ed.o = 0; return true;
    }
    if (key === 'Backspace') {
      this.typeBegin();
      if (ed.all) wipe();
      else if (ed.o > 0) { T[ed.p].t = T[ed.p].t.slice(0, ed.o - 1) + T[ed.p].t.slice(ed.o); ed.o--; }
      else if (ed.p > 0) { ed.o = T[ed.p - 1].t.length; T[ed.p - 1].t += T[ed.p].t; T.splice(ed.p, 1); ed.p--; }
      return true;
    }
    if (key === 'Delete') {
      this.typeBegin();
      if (ed.all) wipe();
      else if (ed.o < T[ed.p].t.length) T[ed.p].t = T[ed.p].t.slice(0, ed.o) + T[ed.p].t.slice(ed.o + 1);
      else if (ed.p < T.length - 1) { T[ed.p].t += T[ed.p + 1].t; T.splice(ed.p + 1, 1); }
      return true;
    }
    if (key && key.length === 1) { this.typeBegin(); if (ed.all) wipe(); T[ed.p].t = T[ed.p].t.slice(0, ed.o) + key + T[ed.p].t.slice(ed.o); ed.o++; return true; }
    return false;
  };

  // スライドショー中のキー
  D.showKey = function (e) {
    var key = e.key, code = e.code || '', s = this.show, n = this.slides.length;
    var L = /^Key[A-Z]$/.test(code) ? code.slice(3) : '';
    if (e.ctrl || e.alt) return false;
    if (key === 'Escape') { this.cur = Math.min(n - 1, s.idx); this.sel = []; this.show = null; return true; }
    if (s.black) { s.black = null; return true; }                       // 黒い画面・白い画面は、どのキーでも元に戻る
    if (/^\d$/.test(key)) { s.num += key; return true; }
    if (key === 'Enter' && s.num) { s.idx = Math.max(0, Math.min(n - 1, +s.num - 1)); s.num = ''; s.end = false; return true; }
    s.num = '';
    if (L === 'B' || key === '.') { s.black = 'b'; return true; }
    if (L === 'W' || key === ',') { s.black = 'w'; return true; }
    if (key === 'Home') { s.idx = 0; s.end = false; return true; }
    if (key === 'End') { s.idx = n - 1; s.end = false; return true; }
    if (key === 'Enter' || key === ' ' || L === 'N' || key === 'ArrowRight' || key === 'ArrowDown' || key === 'PageDown') {
      if (s.end) { this.cur = n - 1; this.sel = []; this.show = null; }
      else if (s.idx < n - 1) s.idx++; else s.end = true;                 // 最後のスライドの次は「スライド ショーの最後です」の黒い画面
      return true;
    }
    if (L === 'P' || key === 'ArrowLeft' || key === 'ArrowUp' || key === 'PageUp' || key === 'Backspace') { if (s.end) s.end = false; else if (s.idx > 0) s.idx--; return true; }
    return false;
  };

  D.tabDef = function (id) { return RIBBON.filter(function (t) { return t.id === id; })[0]; };
  D.keytipKey = function (e) {
    var kt = this.keytip, code = e.code || '', ch = /^Key[A-Z]$/.test(code) ? code.slice(3) : /^Digit\d$/.test(code) ? code.slice(5) : (e.key && e.key.length === 1 ? e.key.toUpperCase() : '');
    if (e.key === 'Escape') {
      if (kt.sub) kt.sub = null; else if (kt.menu) kt.menu = null; else if (kt.prefix) kt.prefix = ''; else if (kt.tab) kt.tab = null; else this.keytip = null;
      return true;
    }
    if (!ch || !/^[A-Z0-9]$/.test(ch)) { this.keytip = null; return true; }
    if (!kt.tab) {
      var t = RIBBON.filter(function (x) { return x.tip === ch; })[0];
      if (!t) { this.say('そのキーのタブはありません'); return true; }
      if (!t.groups.length) { this.keytip = null; this.say('「' + t.label + '」タブは練習対象外です'); return true; }
      kt.tab = t.id; this.ribbonTab = t.id; return true;
    }
    var list = kt.sub ? kt.sub.menu : kt.menu ? kt.menu.menu : null;
    if (list) {
      var it = list.filter(function (x) { return x.tip === ch; })[0];
      if (!it) { this.say('そのキーの項目はありません'); return true; }
      if (it.menu) { kt.sub = it; return true; }
      this.keytip = null; this.cmd(it.cmd); return true;
    }
    var pre = kt.prefix + ch, items = [];
    this.tabDef(kt.tab).groups.forEach(function (g) { g.items.forEach(function (x) { items.push(x); }); });
    var exact = items.filter(function (x) { return x.tip === pre; })[0];
    if (exact) {
      if (exact.menu) { kt.menu = exact; kt.prefix = ''; return true; }
      this.keytip = null; this.cmd(exact.cmd); return true;
    }
    if (items.some(function (x) { return x.tip.indexOf(pre) === 0; })) { kt.prefix = pre; return true; }
    this.say('そのキーのボタンはありません'); kt.prefix = '';
    return true;
  };

  root.PP = { Deck: Deck, RIBBON: RIBBON, ALIGN_MENU: ALIGN_MENU, SW: SW, SH: SH, NUDGE: NUDGE, FINE: FINE, GROW: GROW, ROT: ROT, DUP: DUP, SIZES: SIZES, MODS: MODS, PROMPT: PROMPT, hasText: hasText, plain: plain, canText: canText };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.PP;
})(typeof window !== 'undefined' ? window : globalThis);
