/* game.js — 画面の切り替え、セッション進行（各モード）、採点、キー入力の受け口 */
(function () {
  'use strict';
  var XL = window.XL, XLUI = window.XLUI, PPTUI = window.PPTUI, KEYS = window.KEYS, EXCEL = window.EXCEL, PPT = window.PPT, STORE = window.STORE, SND = window.SND, KBD = window.KBD;
  // 道場（アプリ）ごとの出題データと、文言のちがい。進捗・ランク・設定は共通で、習得の記録だけ技の id で分かれる
  var DOJOS = {
    excel: { id: 'excel', name: 'Excel', data: EXCEL, el: '#xl', view: null, key: 'E',
      caseSub: '関数とショートカットを組み合わせて、資料を 1 枚仕上げる。かかった時間を記録', caseRoad: '覚えた技と関数をつなげて、資料を 1 枚仕上げる',
      caseLead: '1 枚のシートを、頼まれたとおりに仕上げます。', caseNote: '関数（Lv8）と Alt のリボン操作（Lv5）まで覚えてからが本番です。', atHead: '選ぶ範囲', mouseOff: 'マウスは封印中。キーボードだけで操作します' },
    ppt: { id: 'ppt', name: 'PowerPoint', data: PPT, el: '#pp', view: null, key: 'P',
      caseSub: '揃える・増やす・発表まで、覚えた技をつなげてスライドを仕上げる。かかった時間を記録', caseRoad: '覚えた技をつなげて、スライドを仕上げて発表まで',
      caseLead: 'スライドを、頼まれたとおりに仕上げます。図形を選ぶのはクリックで構いません（2 つ目からは Shift を押しながら）。', caseNote: 'Alt の配置（Lv5）まで覚えてからが本番です。', atHead: '先に選ぶもの', mouseOff: 'この課題はキーボードだけで。図形は Tab で選べます' }
  };
  var dojo, CATALOG, LEVELS, byId, CASES, caseById;
  function itemOf(id) { return byId[id] || caseById[id]; }
  var params = new URLSearchParams(location.search);
  var store = new STORE.Store({ excel: EXCEL.ITEMS, ppt: PPT.ITEMS }), cloud = null;
  var app = { screen: 'home', lock: false, forceLock: params.get('lock') === '1', lockRefused: false, session: null, view: null, board: null, catIdx: 0, last: null, ticker: null, modal: null, starting: false };
  function useDojo(id) {
    dojo = DOJOS[id] || DOJOS.excel;
    CATALOG = dojo.data.ITEMS; LEVELS = dojo.data.LEVELS; byId = dojo.data.byId; CASES = dojo.data.CASES; caseById = dojo.data.caseById;
    store.use(dojo.id); app.catIdx = 0;
    if (store.state.settings.app !== dojo.id) { store.state.settings.app = dojo.id; store.save(); }
  }
  function switchDojo(id) { if (app.session || !DOJOS[id] || dojo.id === id) return; useDojo(id); show('home'); }
  function akey(course) { return dojo.id === 'excel' ? course : dojo.id + ':' + course; }   // タイムアタックの記録の名前（Excel は以前のまま）
  function bonus(n) { if (n !== undefined) store.bonus[dojo.id] = n; return store.bonus[dojo.id] || 0; }

  var MODE_LABEL = { lesson: '新しい技', check: '定着チェック', review: '復習', recap: 'おさらい', retry: 'もう一度', extra: '追加練習', free: '自由練習', test: 'テスト', attack: 'タイムアタック', case: '実務課題' };
  var KIND_LABEL = { timed: '時間を決めて', endless: 'どんどん進む', review: '復習だけ', test: 'テスト', attack: 'タイムアタック', free: '自由練習', case: '実務課題' };
  var TEST_N = 10, ATTACK_N = 10, MIN_POOL = 5, HINT_PENALTY = 10000, CASE_HINT = 15000, RECAP_EVERY = 3;
  var LOCK_KEYS = ['Escape', 'PageUp', 'PageDown', 'F1', 'F4', 'F5', 'F11', 'F12'];
  'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').forEach(function (c) { LOCK_KEYS.push('Key' + c); });
  '0123456789'.split('').forEach(function (c) { LOCK_KEYS.push('Digit' + c); });
  // Ctrl+Shift+記号は、ブラウザが返す文字が環境で揺れることがある。押した場所（code）と配列設定から補う
  var SYMBOLS = { jis: { Semicolon: '+', Digit6: '&', IntlRo: '_', Digit1: '!', Digit5: '%', Digit4: '$' }, us: { Equal: '+', Digit7: '&', Minus: '_', Digit1: '!', Digit5: '%', Digit4: '$' } };
  var BRACKETS = { jis: { BracketRight: '[', Backslash: ']' }, us: { BracketLeft: '[', BracketRight: ']' } };   // PowerPoint の重なり順（Ctrl + [ ]）

  function $(s) { return document.querySelector(s); }
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function S() { return store.state.settings; }
  function layout() { return S().layout; }
  function lockOn() { return app.lock || app.forceLock; }
  function levelOf(it) { return LEVELS.find(function (l) { return l.id === it.level; }); }
  function fmtDate(s) { var p = s.split('-'); return p[0] + '/' + (+p[1]) + '/' + (+p[2]); }
  function clock(ms, tenths) { var t = Math.max(0, ms), m = Math.floor(t / 60000), s = Math.floor(t / 1000) % 60; return m + ':' + (s < 10 ? '0' : '') + s + (tenths ? '.' + Math.floor(t / 100) % 10 : ''); }
  function shuffle(a) { for (var i = a.length - 1; i > 0; i--) { var j = Math.floor(Math.random() * (i + 1)), t = a[i]; a[i] = a[j]; a[j] = t; } return a; }
  function cur() { return app.session && app.session.cur; }
  function fixSymbol(ev) {
    if (dojo.id === 'ppt') { if (ev.ctrl && !ev.alt && !/^[\[\]{}]$/.test(ev.key || '')) { var b = BRACKETS[layout()][ev.code]; if (b) ev.key = b; } return ev; }
    if (ev.ctrl && ev.shift && !/^[+&_!%$~()]$/.test(ev.key || '')) { var k = SYMBOLS[layout()][ev.code]; if (k) ev.key = k; }
    return ev;
  }

  // ---------- キー表示 ----------
  function keysHTML(steps) {
    return '<span class="keys">' + KEYS.chords(steps, layout()).map(function (ch) {
      if (ch.etc) return '<span class="plus">…</span>';
      if (ch.type !== undefined) return '<span class="typed"><b>' + esc(ch.type) + '</b> と入力</span>';
      var caps = ch.mods.map(function (m) { return '<kbd>' + m + '</kbd>'; });
      caps.push('<kbd>' + esc(ch.cap) + (ch.note ? '<small>' + ch.note + '</small>' : '') + '</kbd>');
      return caps.join('<span class="plus">+</span>') + (ch.count > 1 ? '<span class="times">×' + ch.count + '</span>' : '');
    }).join('<i class="then">→</i>') + '</span>';
  }

  // 覚え方：Alt のあとの文字が、英語のメニュー名のどの文字か（下線）。いま押す文字は色を付ける
  function memoHTML(keys, step) {
    var ch = MEMO.at(MEMO.chunks(dojo.id, keys), step || 0);
    if (!ch) return '';
    var on = (step || 0) - ch.at - (ch.kind === 'alt' ? 1 : 0);
    return '<div class="mem" title="下線の文字が、英語版のメニュー名の中でそのキーにあたる文字です"><b>覚え方</b>' + ch.parts.map(function (p, i) {
      var name = p.hl >= 0 ? esc(p.en.slice(0, p.hl)) + '<u>' + esc(p.en.charAt(p.hl)) + '</u>' + esc(p.en.slice(p.hl + 1)) : esc(p.en);
      return '<span class="mm' + (i === on ? ' on' : '') + '"><kbd>' + esc(p.k) + '</kbd><span class="en">' + name + '</span><small>' + esc(p.ja) + (p.say ? '。' + esc(p.say) + ' と覚える' : '') + '</small></span>';
    }).join('<i class="then">→</i>') + '</div>';
  }

  // ---------- 音・トースト ----------
  function sound(kind, opts) { if (!S().sound) return; SND.setVolume(S().volume); SND.play(kind, opts); }
  var toastTimer = null;
  function toast(text, ms) {
    var t = $('#toast'); t.textContent = text; t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, ms || 2400);
  }

  // ---------- 全画面とキーの確保 ----------
  // ブラウザにキーを渡してもらえる環境（キーボードロック）でだけ、自動で全画面にする。
  // 渡してもらえない環境で全画面にすると Esc が「全画面の解除」に取られてしまうため。
  function canLockApi() { return !!(navigator.keyboard && navigator.keyboard.lock && document.documentElement.requestFullscreen); }
  function prepareKeys() {
    if (document.fullscreenElement) return Promise.resolve(app.lock);
    if (!canLockApi()) return Promise.resolve(false);
    var p = navigator.keyboard.lock(LOCK_KEYS).then(function () { app.lockRefused = false; return document.documentElement.requestFullscreen(); }, function (e) { app.lockRefused = true; throw e; }).then(function () { app.lock = true; return true; }).catch(function () { app.lock = false; return false; });
    return Promise.race([p, new Promise(function (r) { setTimeout(function () { r(false); }, 1500); })]);
  }
  function toggleFull() {
    if (document.fullscreenElement) { document.exitFullscreen(); return; }
    var el = document.documentElement; if (!el.requestFullscreen) return;
    var locked = canLockApi() ? navigator.keyboard.lock(LOCK_KEYS).then(function () { return true; }, function () { return false; }) : Promise.resolve(false);
    locked.then(function (ok) {
      app.lockRefused = !ok;
      // Esc を確保できない環境では、ページからの全画面にはしない（Esc で解除されて練習にならないため）
      if (!ok) { toast('この表示では Esc を確保できません。F11 キー（ブラウザ全体の全画面）なら Esc で解除されません', 6500); return; }
      return el.requestFullscreen().then(function () { app.lock = true; });
    }).catch(function () {}).then(refreshChrome);
  }
  function refreshChrome() { renderTop(); if (app.screen === 'home') renderHome(); if (app.screen === 'session' && cur()) renderFoot(); }
  document.addEventListener('fullscreenchange', function () {
    if (!document.fullscreenElement) { app.lock = false; if (navigator.keyboard && navigator.keyboard.unlock) navigator.keyboard.unlock(); }
    refreshChrome();
    if (app.screen === 'session' && cur()) setTimeout(function () { renderSession(true); }, 60);
  });

  // ---------- 画面切り替え ----------
  function show(name) {
    app.screen = name;
    clearTimeout(toastTimer); $('#toast').hidden = true;
    ['home', 'session', 'result', 'catalog', 'settings'].forEach(function (n) { $('#' + n).hidden = n !== name; });
    document.body.dataset.screen = name;
    renderTop();
    if (name === 'home') renderHome();
    if (name === 'result') renderResult();
    if (name === 'catalog') renderCatalog();
    if (name === 'settings') renderSettings();
    if (name !== 'session' && cloud) cloud.poke();   // 練習が終わった：アカウント側との突き合わせ・保存をここで片付ける（描き終えてから）
  }
  function renderTop() {
    var r = store.rank(), sk = store.streak(), full = !!document.fullscreenElement;
    $('#top-main').innerHTML =
      '<span class="brand">ショトカ道場</span><span class="chip dj">' + dojo.name + ' 編</span>' +
      '<span class="rank" title="XP をためるとランクが上がります"><b>' + r.name + '</b><span class="bar"><i style="width:' + Math.round(r.progress * 100) + '%"></i></span><span class="num">' + r.xp + (r.next ? ' / ' + r.next.xp : '') + ' XP</span></span>' +
      '<span class="sp"></span>' +
      (store.persistent || cloudOn() ? '' : '<span class="chip warn">このブラウザでは進捗を保存できません</span>') +
      (cloud && cloud.status !== 'off' ? '<span class="chip sv ' + cloud.status + '" title="' + esc(saveNote()) + '">' + esc(cloudLabel()) + '</span>' : '') +
      (sk ? '<span class="chip">連続 ' + sk + ' 日</span>' : '') +
      (full ? '<span class="chip' + (app.lock ? ' on' : '') + '">' + (app.lock ? '全画面・全キー練習可' : '全画面（Esc で解除）') + '</span>' : '') +
      (app.screen === 'session' ? '' : '<button class="tbtn" data-act="full">' + (full ? '全画面を終了' : '全画面にする') + '</button>');
  }

  // ---------- ホーム ----------
  function pool() { var lock = lockOn(); return CATALOG.filter(function (it) { return store.introduced(it.id) && (!it.needsLock || lock); }); }
  function paceLine(p) {
    if (!p.deadline) return '期限は未設定（設定で決められます）';
    if (p.late) return '期限（' + fmtDate(p.deadline) + '）を過ぎています。設定で引き直せます';
    var st = p.ahead > 0 ? '予定より ' + p.ahead + ' 個 先行' : p.ahead < 0 ? '予定より ' + (-p.ahead) + ' 個 遅れ' : '予定どおり';
    return '期限 ' + fmtDate(p.deadline) + ' まで あと <b>' + p.daysLeft + '</b> 日 ・ <span class="st ' + (p.ahead > 0 ? 'ahead' : p.ahead < 0 ? 'behind' : 'even') + '">' + st + '</span>';
  }
  function meterHTML(p) {
    return '<div class="meter" title="濃い色：習得 / 薄い色：練習中"><i class="intro" style="width:' + (p.introduced / p.total * 100) + '%"></i><i style="width:' + (p.mastered / p.total * 100) + '%"></i></div>' +
      '<p class="meter-cap"><span><b>' + p.mastered + '</b> 習得</span><span><b>' + (p.introduced - p.mastered) + '</b> 練習中</span><span><b>' + p.remainingNew + '</b> これから</span><span class="tot">全 ' + p.total + ' 技</span></p>';
  }
  function renderHome() {
    var p = store.pace(), due = store.due(lockOn()).length, mins = S().minutes, n = pool().length;
    var held = CATALOG.filter(function (it) { return it.needsLock && !lockOn(); }).length;
    function tb(m, k) { return '<button class="cap' + (m === mins ? ' main' : '') + '" data-act="start" data-kind="timed" data-min="' + m + '"><kbd>' + k + '</kbd><b>' + m + '<small>分</small></b>' + (m === mins ? '<span>Enter でも開始</span>' : '') + '</button>'; }
    function mb(kind, k, name, sub, off) { return '<button class="cap wide' + (off ? ' off' : '') + '" data-act="' + (kind === 'attack' ? 'attack' : kind === 'case' ? 'cases' : 'start') + '" data-kind="' + kind + '"><kbd>' + k + '</kbd><b>' + name + '</b><span>' + sub + '</span></button>'; }
    var need = n < MIN_POOL ? 'あと ' + (MIN_POOL - n) + ' つ覚えると使えます' : '';
    var road = LEVELS.map(function (l) {
      var its = CATALOG.filter(function (it) { return it.level === l.id; }), done = its.filter(function (it) { return store.mastered(it.id); }).length;
      return '<li data-act="road" data-lv="' + l.id + '"><span class="no">' + l.id + '</span><div><b>' + l.name + (store.focus() === l.id ? '<i class="pri">先に覚える</i>' : '') + '</b><span>' + l.sub + '</span></div>' +
        '<div class="dots">' + its.map(function (it) { return '<i class="dot ' + store.status(it.id) + '" title="' + esc(it.title) + '"></i>'; }).join('') + '</div><em>' + done + '/' + its.length + '</em></li>';
    }).join('');
    $('#home').innerHTML = '<div class="home">' +
      '<section class="today">' +
      '<div class="dojo-sw" role="group" aria-label="練習するアプリ">' + ['excel', 'ppt'].map(function (id) { var q = DOJOS[id], n2 = q.data.ITEMS.length, m2 = q.data.ITEMS.filter(function (it) { return store.mastered(it.id); }).length;
        return '<button class="' + id + (id === dojo.id ? ' on' : '') + '" data-act="dojo" data-id="' + id + '" aria-pressed="' + (id === dojo.id) + '"><kbd>' + q.key + '</kbd><b>' + q.name + ' 編</b><span>' + m2 + ' / ' + n2 + ' 習得</span></button>'; }).join('') + '</div>' +
      '<p class="eyebrow">きょうの稽古</p>' +
      '<h1>' + (due || p.newToday ? '復習 <b>' + due + '</b> 件と、新しい技 <b>' + p.newToday + '</b> 個' : '今日の分は終わっています') + '</h1>' +
      '<p class="pace-line">' + paceLine(p) + '</p>' +
      '<h2>時間を決めてやる</h2><div class="deck">' + tb(3, '1') + tb(5, '2') + tb(10, '3') + '</div>' +
      '<h2>ほかのやり方</h2><div class="deck two">' +
      mb('endless', 'D', 'どんどん進む', '時間なし。新しい技を次々に、' + RECAP_EVERY + 'つごとにおさらい') +
      mb('review', 'R', '復習だけ', due ? '期限が来ている ' + due + ' 件' : '苦手な順に 10 問', n === 0) +
      mb('test', 'T', 'テスト', need || TEST_N + ' 問・ヒントなしで採点', n < MIN_POOL) +
      mb('attack', 'A', 'タイムアタック', need || '覚えた技で速さを競う', n < MIN_POOL) + '</div>' +
      '<h2>集大成</h2><div class="deck one">' + mb('case', 'J', '実務課題', dojo.caseSub + '（' + CASES.filter(function (c) { return store.attackBest('case:' + c.id) !== null; }).length + ' / ' + CASES.length + ' 課題クリア）') + '</div>' +
      (held ? '<p class="note">ブラウザ自身が使うキー（シート切り替えなど）の技 ' + held + ' 個は、この環境では出題を保留しています。</p>' : '') +
      '<div class="links"><button data-act="catalog"><kbd>Z</kbd>図鑑・自由練習</button><button data-act="settings"><kbd>S</kbd>設定</button></div>' +
      '</section>' +
      '<aside class="side">' +
      '<section class="progress"><h2>進み具合</h2>' + meterHTML(p) + '</section>' +
      '<section class="road"><h2>道のり<small>クリックで図鑑へ</small></h2><ol>' + road +
      '<li data-act="cases"><span class="no">修</span><div><b>集大成　実務課題</b><span>' + dojo.caseRoad + '</span></div><div class="dots">' + CASES.map(function (c) { return '<i class="dot ' + (store.attackBest('case:' + c.id) !== null ? 'mastered' : '') + '" title="' + esc(c.title) + '"></i>'; }).join('') + '</div><em>' + CASES.filter(function (c) { return store.attackBest('case:' + c.id) !== null; }).length + '/' + CASES.length + '</em></li></ol>' +
      '<p class="legend"><i class="dot mastered"></i>習得<i class="dot learning"></i>練習中<i class="dot"></i>これから</p></section>' +
      '</aside></div>';
  }

  // ---------- セッションの準備 ----------
  function newSession(kind, o) {
    var s = { kind: kind, minutes: 0, endsAt: null, startedAt: Date.now(), queue: [], combo: 0, maxCombo: 0, xp: 0, results: [], savedSec: 0, retries: {}, did: {}, learned: [], newSince: 0, quota: 0, quotaDone: false,
      cur: null, paused: false, lastId: null, startRank: store.rank().index, total: 0, penalty: 0, sumMs: 0, course: null, freeId: null };
    for (var k in o) s[k] = o[k];
    return s;
  }
  function sample(n) {
    var p = pool(), out = [];
    while (out.length < n && p.length) { shuffle(p).forEach(function (it) { if (out.length < n && out[out.length - 1] !== it.id) out.push(it.id); }); if (p.length < 2) break; }
    return out;
  }
  function courses() {
    var list = [], lock = lockOn(), n = pool().length;
    if (n >= MIN_POOL) list.push({ id: 'mix', name: '覚えた技から ' + ATTACK_N + ' 問', sub: 'いま覚えている ' + n + ' 技からおまかせ出題' });
    LEVELS.forEach(function (l) {
      var its = CATALOG.filter(function (it) { return it.level === l.id && (!it.needsLock || lock); });
      if (its.length && its.every(function (it) { return store.introduced(it.id); })) list.push({ id: 'lv' + l.id, name: 'Lv' + l.id + ' ' + l.name + ' 通し', sub: its.length + ' 問', ids: its.map(function (it) { return it.id; }) });
    });
    return list;
  }
  function start(kind, opt) {
    if (app.starting) return; opt = opt || {};
    var n = pool().length;
    if ((kind === 'test' || kind === 'attack') && n < MIN_POOL) { toast('技を ' + MIN_POOL + ' つ覚えると使えます（いま ' + n + ' つ）'); return; }
    if (kind === 'review' && store.countIntroduced() === 0) { toast('まだ復習する技がありません。まず新しい技を覚えましょう'); return; }
    app.starting = true;
    if (kind === 'timed') { S().minutes = opt.minutes; store.save(); }
    SND.unlock();
    prepareKeys().then(function () {
      app.starting = false;
      var lock = lockOn(), s = app.session = newSession(kind, opt);
      if (kind === 'timed') { s.endsAt = Date.now() + s.minutes * 60000; s.quota = store.pace().newToday; }
      else if (kind === 'endless') s.quota = Infinity;
      else if (kind === 'review') {
        s.queue = store.due(lock).slice(0, 40).map(function (it) { return { id: it.id, mode: 'review' }; });
        if (!s.queue.length) s.queue = store.weakest(10, lock).map(function (it) { return { id: it.id, mode: 'extra' }; });
      }
      else if (kind === 'test') s.queue = sample(TEST_N).map(function (id) { return { id: id, mode: 'test' }; });
      else if (kind === 'attack') {
        var c = courses().find(function (x) { return x.id === s.course; }) || { id: 'mix' };
        s.course = c.id; s.courseName = c.name || '';
        s.queue = (c.ids ? shuffle(c.ids.slice()) : sample(ATTACK_N)).map(function (id) { return { id: id, mode: 'attack' }; });
      }
      else if (kind === 'case') { s.queue = [{ id: s.caseId, mode: 'case' }]; s.caseName = caseById[s.caseId].title; }
      s.total = s.queue.length;
      beginSession();
    });
  }
  function startFree(id) { app.session = newSession('free', { freeId: id }); beginSession(); }
  function beginSession() {
    show('session');
    ['excel', 'ppt'].forEach(function (id) { $(DOJOS[id].el).hidden = id !== dojo.id; });
    if (!dojo.view) {
      dojo.view = dojo.id === 'ppt' ? new PPTUI.View($(dojo.el)) : new XLUI.View($(dojo.el));
      dojo.view.onMouse = function () { toast(dojo.id === 'ppt' ? 'リボンやサムネイルはキーで操作します' : dojo.mouseOff); };
      dojo.view.onPick = pickShape;
    }
    app.view = dojo.view;
    $('#feedback').hidden = true; $('#pause').hidden = true;
    clearInterval(app.ticker); app.ticker = setInterval(tick, 100);
    if (app.session.kind !== 'free') sound('start');
    nextTask();
  }

  // ---------- 出題の流れ ----------
  // 次に出す新しい技。設定で「先に覚えるレベル」を選んでいれば、そのレベルから先に出す
  function pickNew(skip) {
    var lock = lockOn(), f = store.focus();
    function ok(it) { return it.id !== skip && !store.introduced(it.id) && store.available(it, lock) && !queued(it.id); }
    return (f && CATALOG.find(function (it) { return it.level === f && ok(it); })) || CATALOG.find(ok);
  }
  function queued(id, mode) { return app.session.queue.some(function (t) { return t.id === id && (!mode || t.mode === mode); }); }
  // avoid: 間に挟む用の補充のとき、その技自身は選ばない（同じ技が続くのを避ける）
  function refill(s, avoid) {
    var lock = lockOn(), q = s.queue, n0 = q.length;
    if (s.kind !== 'timed' && s.kind !== 'endless') return false;
    // ① 新しい技を3つ覚えるごとに、その3つをおさらい
    if (s.newSince >= RECAP_EVERY) {
      shuffle(s.learned.slice(-RECAP_EVERY)).forEach(function (id) { if (id !== s.lastId && id !== avoid && !queued(id)) q.push({ id: id, mode: 'recap' }); });
      if (q.length > n0) { s.newSince = 0; return true; }
    }
    // ② 期限が来ている復習を2つまで → ③ 新しい技を1つ
    store.due(lock).filter(function (it) { return !s.did[it.id] && !queued(it.id); }).slice(0, 2).forEach(function (it) { q.push({ id: it.id, mode: 'review' }); });
    if (s.quota > 0) {
      var nw = pickNew(null);
      if (nw) { s.quota--; q.push({ id: nw.id, mode: 'lesson' }); }
    }
    if (q.length > n0) return true;
    // ④ 今日の目安が終わったら、苦手な技の追加練習
    if (!s.quotaDone) { s.quotaDone = true; if (s.results.length) toast('今日の目安は達成。新しい技を足すなら F9 → N', 4200); }
    var skip = q.map(function (t) { return t.id; }); if (s.lastId) skip.push(s.lastId); if (avoid) skip.push(avoid);
    var w = store.weakest(4, lock, skip);
    if (!w.length && !avoid) w = store.weakest(4, lock, null);
    if (!w.length) return false;
    q.push({ id: w[Math.floor(Math.random() * Math.min(3, w.length))].id, mode: 'extra' });
    return true;
  }
  function insertLater(task, gap) {
    var s = app.session, q = s.queue;
    if (q.length < gap) refill(s, task.id);
    q.splice(Math.min(gap, q.length), 0, task);
  }
  function nextTask() {
    var s = app.session, task;
    if (s.kind === 'timed' && Date.now() >= s.endsAt) return endSession();
    function take() { var t = s.queue.shift(); while (t && itemOf(t.id).needsLock && !lockOn()) t = s.queue.shift(); return t; }
    task = take();
    if (!task && s.kind === 'free') task = { id: s.freeId, mode: 'free' };
    if (!task && refill(s)) task = take();
    if (!task) return endSession();
    startTask(task);
  }
  function startTask(task, fixedVariant, fixedSeed) {
    var s = app.session, it = itemOf(task.id), isCase = task.mode === 'case', rec = isCase ? null : store.rec(it.id), n = isCase ? 1 : it.variants.length, vi, m, tries = 0;
    if (isCase) vi = 0;
    else if (fixedVariant !== undefined) vi = fixedVariant;
    else if (task.mode === 'lesson') vi = 0;
    else { vi = Math.floor(Math.random() * n); if (n > 1 && rec && rec.v === vi) vi = (vi + 1) % n; }
    if (isCase) m = dojo.data.buildCase(it.id, fixedSeed);
    else do { m = dojo.data.build(it.id, vi, tries === 0 ? fixedSeed : undefined); tries++; } while (m.goal(m.book) && tries < 8);
    s.cur = { task: task, it: it, m: m, vi: vi, seed: m.seed, strokes: 0, hinted: false, resets: 0, shownAt: performance.now(), done: false, log: [], expect: isCase ? [] : KEYS.toEvents(m.keys, layout()), kstep: 0,
      stage: 0, hintStage: -1, hints: 0, hintLog: {}, doneN: 0 };
    $('#feedback').hidden = true;
    if (app.board) app.board.release();
    renderSession(true);
  }
  function resetMission(auto) {
    var c = cur(), isCase = c.task.mode === 'case';
    c.m = isCase ? dojo.data.buildCase(c.it.id, c.seed) : dojo.data.build(c.it.id, c.vi, c.seed);
    c.strokes = 0; c.log = []; c.kstep = 0; c.resets++;
    if (isCase) { c.hintStage = -1; c.hinted = false; c.expect = []; c.stage = 0; c.doneN = 0; toast('盤面を最初の状態に戻しました（時間はそのまま進みます）'); }
    if (auto) { c.hinted = true; toast('手数が増えすぎたので盤面を戻しました。ヒントを表示します', 3000); sound('again'); }
    renderSession(true);
  }
  // セッション中に「新しい技を1つ足す」
  function addNew() {
    var s = app.session, lock = lockOn();
    if (!s || (s.kind !== 'timed' && s.kind !== 'endless' && s.kind !== 'review')) return false;
    var nw = pickNew(s.cur ? s.cur.it.id : null);
    if (!nw) { toast('いま出せる新しい技はありません'); return false; }
    s.queue.unshift({ id: nw.id, mode: 'lesson' }); bonus(bonus() + 1);
    if (s.kind === 'review') s.total++;
    toast('次に新しい技「' + nw.title + '」を出します');
    return true;
  }
  // いまの技を「もう知ってる」にして先へ進む（数日後にヒントなしの復習で確かめる）
  function markKnown() {
    var s = app.session, c = cur();
    if (!s || !c || s.kind === 'free' || s.kind === 'test' || s.kind === 'attack') return false;
    clearTimeout(c.timer);
    var first = !store.introduced(c.it.id);
    store.markKnown(c.it.id);
    s.queue = s.queue.filter(function (t) { return t.id !== c.it.id; });
    s.did[c.it.id] = 1; s.lastId = c.it.id;
    if (!c.done) s.results.push({ id: c.it.id, grade: 'known', ms: 0, strokes: 0, par: c.m.par, mode: c.task.mode });
    if (first && s.kind === 'timed') s.quota++;      // 知っていた分、新しい技をもう1つ
    sound('known');
    toast('「' + c.it.title + '」は知っている技にしました。' + STORE.INTERVALS[2] + ' 日後にヒントなしで確かめます', 3200);
    $('#feedback').hidden = true;
    nextTask();
    return true;
  }

  // ---------- セッション画面 ----------
  function renderSession(ensure) {
    var c = cur(); if (!c) return;
    renderHud(); renderBrief(); renderKbd(); renderTasks();
    app.view.render(c.m.book, { ghost: typeof c.m.ghost === 'function' ? c.m.ghost() : c.m.ghost, ensure: !!ensure, mouse: !!c.m.mouse });
    renderFoot();
  }
  function remainText() {
    var s = app.session, done = s.results.length;
    if (s.kind === 'free') return '';
    if (s.kind === 'case') return s.cur ? '完了 ' + s.cur.m.checks(s.cur.m.book).filter(function (x) { return x[1]; }).length + ' / ' + s.cur.m.stages.length : '';
    if (s.kind === 'test' || s.kind === 'attack' || s.kind === 'review') return '第 ' + Math.min(s.total, done + (s.cur && !s.cur.done ? 1 : 0)) + ' 問 / ' + s.total + ' 問';
    if (s.kind === 'endless') return 'このセッションで覚えた技 ' + s.learned.length + ' 個';
    return s.quotaDone ? '今日の目安は達成' : 'こなした課題 ' + done;
  }
  function renderHud() {
    var s = app.session, c = s.cur, lv = levelOf(c.it), canAdd = s.kind === 'timed' || s.kind === 'endless' || s.kind === 'review', canKnow = canAdd;
    $('#hud').innerHTML = '<span class="mode ' + c.task.mode + '">' + MODE_LABEL[c.task.mode] + '</span><span class="where">' + (lv ? 'Lv' + lv.id + ' ' + lv.name : esc(c.it.title)) + '</span>' +
      '<span class="sp"></span>' +
      (canKnow ? '<button class="hbtn" data-act="known" title="この技は知っているので先へ進む">知ってる → 次へ</button>' : '') +
      (canAdd ? '<button class="hbtn" data-act="add-new" title="次に新しい技を1つ足す">＋ 新しい技</button>' : '') +
      '<span class="remain">' + remainText() + '</span>' +
      (s.combo > 1 ? '<span class="combo">連続 <b>×' + s.combo + '</b></span>' : '') +
      '<span class="xp">+<b>' + s.xp + '</b> XP</span><span class="timer" id="timer"></span>';
    tick();
  }
  function attackTime(s) { var c = s.cur, run = c && !c.done ? (s.paused ? s.pausedPerf : performance.now()) - c.shownAt : 0; return s.sumMs + s.penalty + Math.max(0, run); }
  function tick() {
    var s = app.session, el = $('#timer');
    if (!s || !el) return;
    if (s.kind === 'attack' || s.kind === 'case') { el.textContent = clock(attackTime(s), true); el.className = 'timer run'; return; }
    if (s.kind !== 'timed') { el.textContent = ''; return; }
    var left = s.endsAt - (s.paused ? s.pausedAt : Date.now());
    if (left <= 0) { el.textContent = '0:00'; el.className = 'timer over'; el.title = 'この1問で終了'; return; }
    el.textContent = clock(Math.ceil(left / 1000) * 1000);
    el.className = 'timer' + (left <= 30000 ? ' low' : '');
  }
  function guiding() { var c = cur(); return !!c && !c.done && (c.task.mode === 'lesson' || c.hinted); }
  function stepPlan() { var c = cur(); return guiding() && c.kstep < c.expect.length && caseAtOk(c) ? KBD.plan(c.expect[c.kstep], { layout: layout(), model: S().kbdModel }) : null; }

  // ---------- 実務課題（段階つきの課題） ----------
  function caseStage(c) { var ch = c.m.checks(c.m.book); for (var i = 0; i < ch.length; i++) if (!ch[i][1]) return i; return -1; }
  // いま止まっている段階に合わせて、手本の表示を出し入れする（その段階が終わったら手本は消える）
  function syncCase(c) {
    c.stage = caseStage(c);
    if (c.hintStage !== c.stage || c.stage < 0) { c.hintStage = -1; c.hinted = false; c.expect = []; c.kstep = 0; c.m.ghost = null; }
  }
  // 手本のキーは「決まった範囲を選んだ状態」から始まる。そこを選べているか
  function caseAtOk(c) { if (c.task.mode !== 'case' || c.stage < 0) return true; return c.kstep > 0 || c.m.atOk(c.m.stages[c.stage]); }
  function caseHint() {
    var s = app.session, c = s.cur; syncCase(c);
    if (c.stage < 0 || c.hinted) return;
    var st = c.m.stages[c.stage];
    c.hintStage = c.stage; c.hinted = true; c.hints++; c.hintLog[c.stage] = 1; s.penalty += CASE_HINT;
    c.expect = KEYS.toEvents(st.keys, layout()); c.kstep = 0;
    c.m.ghost = c.m.ghostOf ? function () { return c.m.ghostOf(st); } : (st.at || null);   // PowerPoint は図形が動くので、描くたびに位置を取り直す
    renderSession(false);
  }
  function renderTasks() {
    var c = cur(), el = $('#tasks'), on = !!c && c.task.mode === 'case';
    el.hidden = !on; if (!on) return;
    var ch = c.m.checks(c.m.book), n = ch.filter(function (x) { return x[1]; }).length;
    el.innerHTML = '<h3>やること<small>' + n + ' / ' + ch.length + '</small></h3><ol>' + ch.map(function (x, i) { return '<li class="' + (x[1] ? 'ok' : i === c.stage && !c.done ? 'now' : '') + '"><i>' + (x[1] ? '✓' : '') + '</i><span>' + esc(x[0]) + '</span></li>'; }).join('') + '</ol>' +
      '<p>順番は自由。全部に ✓ が付いたら完成です。</p>';
  }
  function caseDone() {
    var s = app.session, c = s.cur, ms = performance.now() - c.shownAt, n = c.m.stages.length;
    c.done = true; c.hinted = false; c.m.ghost = null;
    var xp = n * 5 + (c.hints ? 0 : Math.round(n * 2.5)), grade = c.hints ? 'hard' : 'good';
    store.logMission(grade, 0, xp);
    s.xp += xp; s.sumMs += ms; s.did[c.it.id] = 1; s.lastId = c.it.id;
    s.results.push({ id: c.it.id, grade: grade, ms: ms, strokes: c.strokes, par: c.m.par, mode: 'case' });
    s.caseLog = { strokes: c.strokes, par: c.m.par, hints: c.hints, resets: c.resets, stages: c.m.stages.map(function (st, i) { return { label: st.label, at: c.m.atLabel ? c.m.atLabel(st) : st.at, keys: st.keys, hinted: !!c.hintLog[i] }; }) };
    sound('good', { combo: 6 });
    var fb = $('#feedback');
    fb.className = 'good'; fb.hidden = false;
    fb.innerHTML = '<div class="g stamp">完成</div><div class="d"><b>' + clock(ms + s.penalty, true) + '</b>' + (s.penalty ? '（手本の加算 ' + s.penalty / 1000 + ' 秒を含む）' : ' ・ 手本なし') + ' ・ ' + c.strokes + ' 手</div><div class="skip">Enter で結果へ</div>';
    renderHud(); renderTop(); renderKbd(); renderBrief(); renderTasks();
    c.readyAt = performance.now() + 400;
    c.timer = setTimeout(advance, 2600);
  }
  function renderBrief() {
    var s = app.session, c = s.cur, it = c.it, m = c.m, mode = c.task.mode, checks = '', help, sp = stepPlan();
    var how = sp && sp.text ? '<div class="how"><b>押し方</b>' + esc(sp.text) + (c.expect.length > 1 ? '<em>' + (c.kstep + 1) + ' / ' + c.expect.length + ' 手目</em>' : '') + '</div>' : '';
    if (mode === 'case') {
      var st = c.stage >= 0 ? m.stages[c.stage] : null, nd = m.checks(m.book).filter(function (x) { return x[1]; }).length;
      if (c.hinted && st) help = '<div class="help hint long"><div class="ttl"><span>手本（+' + CASE_HINT / 1000 + '秒）</span>' + esc(st.label) + '</div>' +
        (m.atText ? (m.atText(st) ? '<div class="desc">' + m.atText(st) + '</div>' : '') : st.at ? '<div class="desc">まず <b>' + esc(st.at) + '</b> を選ぶ（盤面のオレンジの枠）。選べたら：</div>' : '') + '<div class="kline">' + keysHTML(st.keys) + '</div>' + (st.note ? '<div class="desc">' + esc(st.note) + '</div>' : '') + memoHTML(st.keys, c.kstep) + how + '</div>';
      else help = '<div class="help"><div class="par">完了 <b>' + nd + '</b> / ' + m.stages.length + '<i></i>いま <b>' + c.strokes + '</b> 手</div>' +
        '<div class="desc">やり方も順番も自由。右の「やること」が全部 ✓ になれば完成。<kbd>F1</kbd> で、いま止まっている項目の手本（+' + CASE_HINT / 1000 + ' 秒）。最初からやり直すなら <kbd>Shift</kbd><span class="plus">+</span><kbd>F1</kbd></div></div>';
      $('#brief').innerHTML = '<div class="memo"><div class="who">' + esc(m.who) + 'より</div><div class="prompt">' + m.prompt + '</div></div>' + help;
      return;
    }
    if (m.checks) checks = '<div class="checks">' + m.checks(m.book).map(function (x) { return '<span class="' + (x[1] ? 'ok' : '') + '">' + (x[1] ? '✓ ' : '□ ') + esc(x[0]) + '</span>'; }).join('') + '</div>';
    var long = c.expect.length > 10 ? ' long' : '';
    if (mode === 'lesson') help = '<div class="help lesson' + long + '"><div class="ttl"><span>新しい技</span>' + esc(it.title) + '</div><div class="kline">' + keysHTML(m.keys) + '</div><div class="desc">' + esc(it.what) + ' <b>使いどころ：</b>' + esc(it.when) + '</div>' + memoHTML(m.keys, c.kstep) + how + '</div>';
    else if (c.hinted) help = '<div class="help hint' + long + '"><div class="ttl"><span>' + (mode === 'test' ? '答え（不正解扱い）' : mode === 'attack' ? 'ヒント（+' + HINT_PENALTY / 1000 + '秒）' : 'ヒント') + '</span>' + esc(it.title) + '</div><div class="kline">' + keysHTML(m.keys) + '</div><div class="desc">' + esc(it.what) + '</div>' + memoHTML(m.keys, c.kstep) + how + '</div>';
    else help = '<div class="help"><div class="par">' + (it.loose ? '目安' : '最短') + ' <b>' + m.par + '</b> 手<i></i>いま <b class="' + (c.strokes > m.par && !it.loose ? 'over' : '') + '">' + c.strokes + '</b> 手</div>' +
      '<div class="desc">' + (mode === 'test' ? 'テスト中。<kbd>F1</kbd> で答えを見ると不正解になります。' : mode === 'attack' ? '<kbd>F1</kbd> のヒントは +' + HINT_PENALTY / 1000 + ' 秒。' : 'わからなければ <kbd>F1</kbd> でヒント。') + ' 盤面を戻すなら <kbd>Shift</kbd><span class="plus">+</span><kbd>F1</kbd></div></div>';
    $('#brief').innerHTML = '<div class="memo"><div class="who">' + esc(m.who) + 'より</div><div class="prompt">' + m.prompt + '</div>' + checks + '</div>' + help;
  }
  function kbdVisible() { var c = cur(), mode = S().kbd; if (!c || mode === 'off') return false; return mode === 'always' || c.task.mode === 'lesson' || c.hinted; }
  function renderKbd() {
    var el = $('#kbd'), vis = kbdVisible();
    el.hidden = !vis; if (!vis) return;
    if (!app.board) { el.innerHTML = '<div class="kb-wrap"></div><div class="kb-say"></div>'; app.board = new KBD.Board(el.firstChild); }
    app.board.draw(layout(), S().kbdModel);
    var sp = stepPlan();
    app.board.mark(sp ? sp.presses : []);
    el.lastChild.innerHTML = '<p class="lg"><i class="L"></i>左手で押すキー</p><p class="lg"><i class="R"></i>右手で押すキー</p><p class="lg"><i class="D"></i>いま押しているキー</p>' +
      '<p class="dim">F9 → M　' + KBD.MODEL_SHORT[S().kbdModel === 'laptop' ? 'full' : 'laptop'] + 'の図にする</p><p class="dim">F9 → B　図を消す</p>';
  }
  function renderFoot() {
    var c = cur(); if (!c) return;
    $('#foot').innerHTML = '<span class="lbl">押したキー</span><div class="log">' + c.log.slice(-9).map(function (p) { return '<span class="k">' + p.map(function (x) { return '<kbd>' + esc(x) + '</kbd>'; }).join('+') + '</span>'; }).join('') + '</div>' +
      '<span class="legend"><kbd>F1</kbd>ヒント<kbd>Shift</kbd>+<kbd>F1</kbd>やり直し<kbd>F9</kbd>メニュー' + (app.lock ? '<span>Esc 長押しで全画面解除</span>' : '') + '</span>';
  }

  function afterInput() {
    var c = cur(), ok = false, isCase = c.task.mode === 'case';
    if (isCase) {
      syncCase(c);
      var nd = c.m.checks(c.m.book).filter(function (x) { return x[1]; }).length;
      if (nd > c.doneN) sound('tick'); c.doneN = nd;
    }
    renderSession(false);
    try { ok = c.m.goal(c.m.book); } catch (e) { ok = false; }
    if (ok) { if (isCase) caseDone(); else success(); }
    else if (!isCase && c.strokes > (c.it.loose ? c.m.par * 4 + 40 : c.m.par * 3 + 8)) resetMission(true);
  }
  function success() {
    var s = app.session, c = s.cur, it = c.it, mode = c.task.mode, ms = performance.now() - c.shownAt;
    c.done = true;
    var grade = mode === 'lesson' ? 'intro' : c.hinted ? 'again' : ((c.strokes <= c.m.par || it.loose) && c.resets === 0) ? 'good' : 'hard';   // 関数（loose）は打ち方が自由なので、手数では減点しない
    var fast = grade === 'good' && ms < 1500 + c.m.par * 900;
    if (grade === 'good') { s.combo++; s.maxCombo = Math.max(s.maxCombo, s.combo); } else if (grade !== 'intro') s.combo = 0;
    var xp = grade === 'good' ? Math.round(10 * Math.min(2, 1 + (s.combo - 1) * 0.1)) + (fast ? 5 : 0) : grade === 'hard' ? 5 : grade === 'intro' ? 4 : 2;
    var saved = (grade === 'good' || grade === 'hard') ? Math.max(0, it.mouse - ms / 1000) : 0;
    var noSchedule = mode === 'free' || mode === 'attack';
    store.grade(it.id, grade, { ms: ms, variant: c.vi, free: noSchedule });
    store.logMission(grade, saved, xp);
    s.xp += xp; s.savedSec += saved; s.sumMs += ms; s.did[it.id] = 1; s.lastId = it.id;
    s.results.push({ id: it.id, grade: grade, ms: ms, strokes: c.strokes, par: c.m.par, mode: mode });
    if (mode === 'lesson') { s.learned.push(it.id); s.newSince++; if (s.kind === 'review') s.total++; insertLater({ id: it.id, mode: 'check' }, 2); }
    else if (s.kind !== 'free' && s.kind !== 'test' && s.kind !== 'attack' && (grade === 'again' || grade === 'hard')) { s.retries[it.id] = (s.retries[it.id] || 0) + 1; if (s.retries[it.id] <= 2) { if (s.kind === 'review') s.total++; insertLater({ id: it.id, mode: 'retry' }, 3); } }
    sound(grade, { combo: s.combo });
    var fb = $('#feedback'), sec = (ms / 1000).toFixed(1), h, wait;
    if (mode === 'attack') { h = '<div class="g">' + (grade === 'good' ? 'クリア' : grade === 'hard' ? '遠回り' : 'ヒント使用') + '</div><div class="d"><b>' + sec + ' 秒</b>' + (c.hinted ? ' ＋' + HINT_PENALTY / 1000 + ' 秒' : '') + '</div>'; wait = 380; }
    else if (grade === 'good') { h = '<div class="g stamp">' + (mode === 'test' ? '正解' : 'PERFECT') + '</div><div class="d"><b>' + sec + ' 秒</b> ・ ' + c.strokes + ' 手' + (fast ? ' ・ 速い' : '') + '（マウスだと 約 ' + it.mouse + ' 秒）</div>' + (it.loose && mode !== 'test' ? '<div class="best">手本　' + keysHTML(c.m.keys) + '</div>' : ''); wait = it.loose && mode !== 'test' ? 2600 : 780; }
    else if (grade === 'hard') { h = '<div class="g">' + (mode === 'test' ? '正解（遠回り）' : 'クリア') + '</div><div class="d">' + (c.resets ? 'やり直しあり' : '<b>' + c.strokes + ' 手</b>かかった（最短 ' + c.m.par + ' 手）') + (mode === 'test' ? '' : '。あとでもう一度出ます') + '</div><div class="best">最短の押し方　' + keysHTML(c.m.keys) + '</div>'; wait = 3200; }
    else if (grade === 'again') { h = '<div class="g">' + (mode === 'test' ? '不正解' : 'クリア（ヒントあり）') + '</div><div class="d">' + (mode === 'test' ? '答えを見たので不正解扱いです' : '少しあとで、何も見ずにもう一度出ます') + '</div><div class="best">' + keysHTML(c.m.keys) + '</div>'; wait = 3200; }
    else { h = '<div class="g">覚えた！</div><div class="d">少しあとで、ヒントなしでもう一度出ます</div>' + (it.tip ? '<div class="best">メモ：' + esc(it.tip) + '</div>' : ''); wait = it.tip ? 3400 : 1500; }
    fb.className = grade + (mode === 'attack' ? ' quick' : ''); fb.innerHTML = h + (wait > 500 ? '<div class="skip">Enter で次へ</div>' : ''); fb.hidden = false;
    renderHud(); renderTop(); renderKbd(); renderBrief();
    c.readyAt = performance.now() + 250;
    c.timer = setTimeout(advance, wait);
  }
  function advance() {
    var s = app.session; if (!s || !s.cur) return;
    clearTimeout(s.cur.timer); $('#feedback').hidden = true;
    nextTask();
  }
  function togglePause() {
    var s = app.session, c = s.cur, el = $('#pause');
    if (s.paused) {
      s.paused = false; if (s.endsAt) s.endsAt += Date.now() - s.pausedAt; c.shownAt += performance.now() - s.pausedPerf; el.hidden = true;
      if (c.done) c.timer = setTimeout(advance, 400);
      return;
    }
    s.paused = true; s.pausedAt = Date.now(); s.pausedPerf = performance.now(); clearTimeout(c.timer);
    if (app.board) app.board.release();
    drawPause();
  }
  function drawPause() {
    var s = app.session, el = $('#pause');
    var meta = s.kind === 'timed' || s.kind === 'endless' || s.kind === 'review', label = { hint: '新しい技とヒントのときだけ', always: 'いつも表示', off: '表示しない' };
    el.innerHTML = '<div class="box"><h3>メニュー<small>' + KIND_LABEL[s.kind] + '</small></h3>' +
      '<div class="row" data-act="p-resume"><kbd>Enter</kbd>再開する</div>' +
      (meta ? '<div class="row" data-act="p-new"><kbd>N</kbd>新しい技を 1 つ足して再開</div><div class="row" data-act="p-known"><kbd>K</kbd>いまの技は「もう知ってる」。次へ進む</div>' : '') +
      '<div class="row" data-act="p-kbd"><kbd>B</kbd><span>キーボード図：<b>' + label[S().kbd] + '</b>（押すたびに切り替え）</span></div>' +
      '<div class="row" data-act="p-model"><kbd>M</kbd><span>いま使っているキーボード：<b>' + KBD.MODEL_SHORT[S().kbdModel] + '</b>（押すと' + KBD.MODEL_SHORT[S().kbdModel === 'laptop' ? 'full' : 'laptop'] + 'に切り替え）</span></div>' +
      (s.kind === 'free' ? '<div class="row" data-act="p-home"><kbd>H</kbd>図鑑に戻る</div>' : '<div class="row" data-act="p-quit"><kbd>Q</kbd>ここで終了して結果を見る</div><div class="row" data-act="p-home"><kbd>H</kbd>ホームに戻る（ここまでの記録は保存済み）</div>') +
      tipsHTML() + '</div>';
    el.hidden = false;
  }
  function tipsHTML() { return '<div class="tips"><b>' + KBD.MODEL_SHORT[S().kbdModel] + 'での押し方</b><ul>' + KBD.tips(layout(), S().kbdModel).map(function (t) { return '<li>' + esc(t) + '</li>'; }).join('') + '</ul></div>'; }
  function pauseAct(a) {
    var s = app.session; if (!s || !s.paused) return;
    if (a === 'p-resume') togglePause();
    else if (a === 'p-new') { if (s.kind !== 'free') { var ok = addNew(); togglePause(); if (ok && s.cur.done) advance(); } }
    else if (a === 'p-known') { if (s.kind !== 'free') { togglePause(); markKnown(); } }
    else if (a === 'p-kbd') { var order = ['hint', 'always', 'off']; S().kbd = order[(order.indexOf(S().kbd) + 1) % 3]; store.save(); drawPause(); renderSession(true); }
    else if (a === 'p-model') { S().kbdModel = S().kbdModel === 'laptop' ? 'full' : 'laptop'; store.save(); drawPause(); renderSession(true); }
    else if (a === 'p-quit') { if (s.kind !== 'free') endSession(); }
    else if (a === 'p-home') endSession(true);
  }
  function endSession(silent) {
    var s = app.session;
    clearInterval(app.ticker);
    if (s && s.cur) clearTimeout(s.cur.timer);
    $('#feedback').hidden = true; $('#pause').hidden = true; $('#kbd').hidden = true;
    if (!s) return show('home');
    var finished = !silent && s.results.length > 0;
    if (s.results.length && s.kind !== 'free') store.logSession();
    if (finished && s.kind === 'test' && s.results.length === s.total) { s.score = testScore(s); store.logTest(s.score, s.total, s.sumMs); }
    if (finished && s.kind === 'attack' && s.results.length === s.total) { s.time = s.sumMs + s.penalty; s.record = store.logAttack(akey(s.course), s.time); }
    if (finished && s.kind === 'case') { s.time = s.sumMs + s.penalty; s.record = store.logAttack('case:' + s.caseId, s.time); }
    app.last = s; app.session = null;
    if (s.kind === 'free') return show('catalog');
    if (!finished) return show('home');
    show('result');
    sound(store.rank().index > s.startRank ? 'rank' : s.record && s.record.isBest ? 'best' : 'end');
  }
  function testScore(s) { var pts = 0; s.results.forEach(function (x) { pts += x.grade === 'good' ? 1 : x.grade === 'hard' ? 0.5 : 0; }); return Math.round(pts / s.total * 100); }

  // ---------- セッション中のキー ----------
  function sameKey(ev, ex) {
    if (!ex || ex.altTap || !!ev.ctrl !== !!ex.ctrl || !!ev.alt !== !!ex.alt) return false;
    if (!ev.ctrl && !ev.alt && ex.key && ex.key.length === 1 && ev.key && ev.key.length === 1) return ex.key.toLowerCase() === ev.key.toLowerCase();   // 文字は、出た文字で比べる（配列の設定がずれていても合う）
    if (ex.ctrl && !ex.alt && ((ex.key === '+' && ev.code === 'NumpadAdd') || (ex.key === '-' && ev.code === 'NumpadSubtract'))) return true;   // テンキーの ＋・－ でも同じ操作
    if (ex.code) return ex.code === ev.code && (!!ex.shift === !!ev.shift || (!ev.ctrl && !ev.alt && /^Key/.test(ex.code)));
    return ex.key === ev.key;
  }
  function sessionKeyDown(e) {
    var s = app.session, c = s.cur, ev = KEYS.norm(e);
    if (ev.meta) return;
    if (ev.key === 'F12' || (ev.ctrl && ev.shift && (ev.code === 'KeyI' || ev.code === 'KeyJ'))) return;
    if (ev.key === 'F11' && !ev.shift) { if (app.lockRefused || !canLockApi()) return; e.preventDefault(); toggleFull(); return; }   // Esc を確保できない環境では、ブラウザ自身の F11 全画面に任せる
    e.preventDefault();
    if (ev.key === 'F9' && (s.paused || (!ev.alt && !ev.shift && !ev.ctrl))) { if (!ev.repeat) togglePause(); return; }   // Alt + F9 / Shift + F9 は PowerPoint の技なので、メニューは F9 だけで開く
    if (s.paused) {
      if (ev.repeat) return;
      var map = { Enter: 'p-resume', KeyN: 'p-new', KeyK: 'p-known', KeyB: 'p-kbd', KeyM: 'p-model', KeyQ: 'p-quit', KeyH: 'p-home' };
      pauseAct(map[ev.key === 'Enter' ? 'Enter' : ev.code]);
      return;
    }
    if (!c) return;
    if (c.done) { if ((ev.key === 'Enter' || ev.key === ' ') && !ev.repeat && performance.now() > c.readyAt) advance(); return; }
    if (app.board && !$('#kbd').hidden) app.board.press(e.code, true);
    if (ev.key === 'F1') {
      if (ev.repeat) return;
      if (ev.shift) resetMission(false);
      else if (c.task.mode === 'case') caseHint();
      else if (c.task.mode !== 'lesson' && !c.hinted) { c.hinted = true; if (s.kind === 'attack') s.penalty += HINT_PENALTY; renderSession(true); }
      return;
    }
    if (ev.key === 'Process' || e.isComposing) { toast('日本語入力がオンです。半角/全角キーで英数に切り替えてください'); return; }
    if (XL.MODS[ev.key]) { c.m.book.handleKey(ev); return; }
    var atOk = caseAtOk(c);
    c.m.book.handleKey(fixSymbol(ev));
    if (atOk && sameKey(ev, c.expect[c.kstep])) c.kstep++;
    c.strokes++; c.log.push(KEYS.label(ev));
    if (S().sound && S().keySound && !ev.repeat) { SND.setVolume(S().volume); SND.play('key'); }
    afterInput();
  }
  // PowerPoint の図形をクリックで選ぶ（実務課題だけ。ふつうの課題はキーボードで選ぶ）
  function pickShape(id, add) {
    var s = app.session, c = s && s.cur;
    if (!c || c.done || s.paused) return;
    if (!c.m.mouse) { toast(dojo.mouseOff); return; }
    if (c.m.book.show) { toast('スライド ショー中はキーで操作します（Esc で終了）'); return; }
    c.m.book.pick(id, add); c.log.push([add ? 'Shift+クリック' : 'クリック']);
    afterInput();
  }
  function sessionKeyUp(e) {
    var s = app.session; if (!s || !s.cur) return;
    var c = s.cur;
    if (app.board) app.board.press(e.code, false);
    if (s.paused || c.done) return;
    if (e.key === 'Alt') e.preventDefault();
    if (c.m.book.handleKeyUp(KEYS.norm(e))) {
      if (c.expect[c.kstep] && c.expect[c.kstep].altTap) c.kstep++;
      c.strokes++; c.log.push(['Alt']); afterInput();
    }
  }

  // ---------- 結果 ----------
  function renderCaseResult(s) {
    var r = store.rank(), L = s.caseLog, rec = s.record || { isBest: false, prev: null };
    $('#result').innerHTML = '<div class="wrap"><p class="eyebrow">実務課題の記録</p><h1>' + esc(s.caseName) + '</h1><p class="lead">+' + s.xp + ' XP' + (L.resets ? ' ・ やり直し ' + L.resets + ' 回' : '') + '</p>' +
      (r.index > s.startRank ? '<p class="rankup">ランクが上がりました：<b>' + r.name + '</b></p>' : '') +
      '<div class="big-res"><span class="num">' + clock(s.time, true) + '</span>' + (rec.isBest ? '<span class="unit best">自己ベスト</span>' : '') +
      '<p>' + (s.penalty ? '手本の加算 ' + s.penalty / 1000 + ' 秒を含む' : '手本なしで完成') + (rec.prev !== null ? ' ・ これまでの最速 ' + clock(Math.min(rec.prev, s.time), true) : '') + '</p></div>' +
      '<div class="res-top three">' +
      '<div class="stat"><b>' + L.strokes + '<small>手</small></b><span>かかった手数（手本どおりなら ' + L.par + ' 手）</span></div>' +
      '<div class="stat"><b>' + L.hints + '<small>回</small></b><span>手本を見た回数（1 回につき +' + CASE_HINT / 1000 + ' 秒）</span></div>' +
      '<div class="stat"><b>' + L.stages.length + '</b><span>仕上げた項目</span></div></div>' +
      '<h2>手本の押し方（自分のやり方と比べる）</h2><table class="list"><tr><th>やること</th><th>' + dojo.atHead + '</th><th>キー</th><th></th></tr>' +
      L.stages.map(function (st) { return '<tr><td>' + esc(st.label) + '</td><td>' + esc(st.at || '—') + '</td><td>' + keysHTML(st.keys) + '</td><td>' + (st.hinted ? '<span class="badge again">手本を見た</span>' : '<span class="badge good">自力</span>') + '</td></tr>'; }).join('') + '</table>' +
      '<div class="links"><button data-act="home"><kbd>Enter</kbd>ホームへ</button><button data-act="again"><kbd>R</kbd>同じ課題をもう一度（数字は変わります）</button></div></div>';
  }
  function renderResult() {
    if (app.last && app.last.kind === 'case') return renderCaseResult(app.last);
    var s = app.last, p = store.pace(), r = store.rank();
    var n = s.results.length, good = s.results.filter(function (x) { return x.grade === 'good'; }).length;
    var learned = s.results.filter(function (x) { return x.grade === 'intro'; }).length, known = s.results.filter(function (x) { return x.grade === 'known'; }).length;
    var graded = s.results.filter(function (x) { return x.grade !== 'intro' && x.grade !== 'known'; }).length;
    var order = { again: 0, hard: 1, intro: 2, known: 3, good: 4 }, per = {};
    s.results.forEach(function (x) { var q = per[x.id] || (per[x.id] = { id: x.id, n: 0, worst: 'good', best: null }); q.n++; if (order[x.grade] < order[q.worst]) q.worst = x.grade; if (x.grade === 'good' && (q.best === null || x.ms < q.best)) q.best = x.ms; });
    var rows = Object.keys(per).map(function (k) { return per[k]; }).sort(function (a, b) { return order[a.worst] - order[b.worst]; });
    var label = { good: 'PERFECT', hard: '遠回り', again: 'ヒント使用', intro: '新しく覚えた', known: '知ってる' };
    var head, sub = KIND_LABEL[s.kind] + (s.kind === 'timed' ? '（' + s.minutes + ' 分）' : '') + ' ・ +' + s.xp + ' XP';
    if (s.kind === 'test' && s.score !== undefined) head = '<div class="big-res"><span class="num">' + s.score + '</span><span class="unit">点</span><p>' + s.total + ' 問中 ' + good + ' 問が最短で正解。遠回りは半分の点、答えを見た問題は 0 点です。</p></div>';
    else if (s.kind === 'attack' && s.time !== undefined) head = '<div class="big-res"><span class="num">' + clock(s.time, true) + '</span>' + (s.record.isBest ? '<span class="unit best">自己ベスト</span>' : '') + '<p>' + esc(s.courseName) + (s.penalty ? ' ・ ヒントの加算 ' + s.penalty / 1000 + ' 秒を含む' : '') + (s.record.prev !== null ? ' ・ これまでの最速 ' + clock(Math.min(s.record.prev, s.time), true) : '') + '</p></div>';
    else head = '';
    $('#result').innerHTML = '<div class="wrap"><p class="eyebrow">稽古の記録</p><h1>おつかれさまでした</h1><p class="lead">' + sub + '</p>' +
      (r.index > s.startRank ? '<p class="rankup">ランクが上がりました：<b>' + r.name + '</b></p>' : '') + head +
      '<div class="res-top">' +
      '<div class="stat"><b>' + n + '</b><span>こなした課題</span></div>' +
      '<div class="stat"><b>' + (graded ? Math.round(good / graded * 100) : 0) + '<small>%</small></b><span>PERFECT 率（' + good + ' / ' + graded + '）・最大連続 ' + s.maxCombo + '</span></div>' +
      '<div class="stat"><b>' + (learned + known) + '</b><span>新しく進んだ技' + (known ? '（うち「知ってる」 ' + known + '）' : '') + '</span></div>' +
      '<div class="stat"><b>' + Math.round(s.savedSec) + '<small>秒</small></b><span>マウス操作より速かった分（目安）</span></div></div>' +
      '<section class="progress"><h2>進み具合</h2><p class="pace-line">' + paceLine(p) + '</p>' + meterHTML(p) + '</section>' +
      '<h2>今回やった技（苦手な順）</h2><table class="list"><tr><th>技</th><th>キー</th><th>結果</th><th>回数</th><th>次に出る日</th></tr>' +
      rows.map(function (q) { var it = byId[q.id], rec = store.rec(q.id); return '<tr><td>' + esc(it.title) + '</td><td>' + keysHTML(it.keys) + '</td><td><span class="badge ' + q.worst + '">' + label[q.worst] + '</span></td><td>' + q.n + '</td><td>' + (rec && rec.due ? (rec.due <= store.today() ? '今日もう一度' : fmtDate(rec.due)) : '') + '</td></tr>'; }).join('') + '</table>' +
      '<div class="links"><button data-act="home"><kbd>Enter</kbd>ホームへ</button><button data-act="again"><kbd>R</kbd>同じやり方でもう一度</button></div></div>';
  }
  function again() { var s = app.last; if (!s) return show('home'); start(s.kind, s.kind === 'timed' ? { minutes: s.minutes } : s.kind === 'attack' ? { course: s.course } : s.kind === 'case' ? { caseId: s.caseId } : {}); }

  // ---------- 図鑑 ----------
  function renderCatalog() {
    var label = { new: 'これから', learning: '練習中', mastered: '習得' }, idx = 0, html = '<div class="wrap"><p class="eyebrow">' + dojo.name + ' 編 ・ 全 ' + CATALOG.length + ' 技</p><h1>図鑑</h1><p class="lead"><kbd>↑</kbd><kbd>↓</kbd> で選んで <kbd>Enter</kbd> で自由練習（出題の予定には影響しません）。<kbd>Esc</kbd> でホームへ。</p>';
    LEVELS.forEach(function (l) {
      html += '<div class="cat-lv"><h2><span class="no">' + l.id + '</span>' + l.name + '<small>' + l.sub + '</small></h2>';
      CATALOG.filter(function (it) { return it.level === l.id; }).forEach(function (it) {
        var st = store.status(it.id), i = idx++;
        html += '<div class="cat-row' + (i === app.catIdx ? ' sel' : '') + (st === 'new' ? ' locked' : '') + '" data-act="free" data-id="' + it.id + '" data-idx="' + i + '">' +
          '<div class="nm">' + esc(it.title) + '</div><div>' + keysHTML(it.keys) + '</div><div class="wh">' + esc(it.when) + '</div><div><span class="badge ' + st + '">' + label[st] + '</span></div></div>';
      });
      html += '</div>';
    });
    $('#catalog').innerHTML = html + '</div>';
    var sel = $('#catalog .cat-row.sel'); if (sel && sel.scrollIntoView) sel.scrollIntoView({ block: 'center' });
  }

  // ---------- 設定 ----------
  function renderSettings() {
    var st = S();
    function opt(v, l, cur) { return '<option value="' + v + '"' + (String(cur) === String(v) ? ' selected' : '') + '>' + l + '</option>'; }
    $('#settings').innerHTML = '<div class="wrap"><p class="eyebrow">自分用に合わせる</p><h1>設定</h1><p class="lead"><kbd>Esc</kbd> でホームへ。</p><div class="form">' +
      '<label for="set-deadline">仕上げる期限</label><div><input type="date" id="set-deadline" value="' + (st.deadline || '') + '" min="' + store.today() + '"></div>' +
      '<div class="hint">期限を変えると、その日を起点にペースを引き直します。</div>' +
      '<label for="set-layout">キーボード配列</label><div><select id="set-layout">' + opt('jis', '日本語配列（JIS）', st.layout) + opt('us', '英語配列（US）', st.layout) + '</select></div>' +
      '<div class="hint">＋ や ＆ などの記号キーの場所が変わるため、ヒントの表示を合わせます。</div>' +
      '<label for="set-focus">新しい技の順番<small>' + dojo.name + ' 編</small></label><div><select id="set-focus">' + opt(0, 'Lv1 から順番に', store.focus()) + LEVELS.map(function (l) { return opt(l.id, 'Lv' + l.id + ' ' + l.name + ' を先に覚える', store.focus()); }).join('') + '</select></div>' +
      '<div class="hint">いま開いている ' + dojo.name + ' 編の順番です。選んだレベルの技を出し終えたら、残りを Lv1 から順番に出します。</div>' +
      '<label for="set-kbd">キーボード図</label><div class="btns"><select id="set-kbd">' + opt('hint', '新しい技とヒントのときだけ表示', st.kbd) + opt('always', 'いつも表示', st.kbd) + opt('off', '表示しない', st.kbd) + '</select>' +
      '<select id="set-model">' + opt('full', KBD.MODEL_NAME.full, st.kbdModel) + opt('laptop', KBD.MODEL_NAME.laptop, st.kbdModel) + '</select></div>' +
      '<div class="hint">押す場所と、左右どちらの手で押すかを図で示します。練習中は <kbd>F9</kbd> → <kbd>M</kbd> でも切り替えられます。</div>' +
      '<div class="hint" id="set-tips">' + tipsHTML() + '</div>' +
      '<label for="set-sound">効果音</label><div class="btns"><select id="set-sound">' + opt('1', 'オン', st.sound ? 1 : 0) + opt('0', 'オフ', st.sound ? 1 : 0) + '</select>' +
      '<label class="inline" for="set-vol">音量</label><input type="range" id="set-vol" min="0" max="100" step="5" value="' + Math.round(st.volume * 100) + '">' +
      '<select id="set-key">' + opt('1', 'キーを打つ音あり', st.keySound ? 1 : 0) + opt('0', 'キーを打つ音なし', st.keySound ? 1 : 0) + '</select><button class="btn" data-act="try-sound">試し聞き</button></div>' +
      '<label>進捗データ</label><div class="btns"><button class="btn" data-act="export">書き出す（バックアップ）</button><button class="btn" data-act="import">読み込む</button><button class="btn danger" data-act="reset">最初からやり直す</button></div>' +
      '<div class="hint" id="save-note">' + esc(saveNote()) + '</div>' +
      '</div><div class="links"><button data-act="home"><kbd>Esc</kbd>ホームへ</button></div></div>';
    function on(id, fn) { $(id).addEventListener('change', function (e) { fn(e.target.value); store.save(); }); }
    $('#set-deadline').addEventListener('change', function (e) { store.setDeadline(e.target.value || null); toast('期限を更新しました'); });
    on('#set-layout', function (v) { st.layout = v; });
    on('#set-focus', function (v) { store.setFocus(+v); });
    on('#set-kbd', function (v) { st.kbd = v; });
    on('#set-model', function (v) { st.kbdModel = v; $('#set-tips').innerHTML = tipsHTML(); });
    on('#set-layout', function () { $('#set-tips').innerHTML = tipsHTML(); });
    on('#set-sound', function (v) { st.sound = v === '1'; });
    on('#set-key', function (v) { st.keySound = v === '1'; });
    on('#set-vol', function (v) { st.volume = +v / 100; sound('good', { combo: 1 }); });
  }
  function dataBox(mode) {
    var text = mode === 'export' ? store.export() : '';
    app.modal = { key: function (ev) { if (ev.key === 'Escape') closeModal(); },
      act: function (a) {
        var ta = $('#data-text');
        if (a === 'd-close') closeModal();
        else if (a === 'd-copy') { ta.select(); var done = function () { toast('コピーしました。メモ帳などに貼って保存してください'); }; try { navigator.clipboard.writeText(ta.value).then(done, function () { document.execCommand('copy'); done(); }); } catch (e) { document.execCommand('copy'); done(); } }
        else if (a === 'd-file') { try { var el = document.createElement('a'); el.href = URL.createObjectURL(new Blob([ta.value], { type: 'application/json' })); el.download = 'shortcut-dojo-' + store.today() + '.json'; document.body.appendChild(el); el.click(); el.remove(); } catch (e) { toast('この環境ではファイル保存ができません。コピーを使ってください'); } }
        else if (a === 'd-pick') $('#data-file').click();
        else if (a === 'd-load') { try { store.import(ta.value); useDojo(S().app); closeModal(); toast('読み込みました'); renderSettings(); renderTop(); } catch (e) { toast('読み込めませんでした：' + e.message); } }
      } };
    $('#modal').innerHTML = '<div class="box"><h2>' + (mode === 'export' ? '進捗を書き出す' : '進捗を読み込む') + '</h2><p>' + (mode === 'export' ? '下の文字列が進捗データです。コピーして保存するか、ファイルとして保存します。' : '書き出したデータを貼り付けるか、ファイルを選んでください。いまの進捗は置き換わります' + (cloud && cloud.status !== 'off' ? '（アカウントに保存してある進捗も、この内容に置き換わります）。' : '。')) + '</p>' +
      '<textarea id="data-text" spellcheck="false"' + (mode === 'export' ? ' readonly' : '') + '>' + esc(text) + '</textarea><input type="file" id="data-file" accept=".json,application/json" hidden>' +
      '<div class="btns">' + (mode === 'export' ? '<button class="btn primary" data-act="d-copy">コピーする</button><button class="btn" data-act="d-file">ファイルで保存</button>' : '<button class="btn primary" data-act="d-load">読み込む</button><button class="btn" data-act="d-pick">ファイルを選ぶ</button>') + '<button class="btn" data-act="d-close">閉じる <small>Esc</small></button></div></div>';
    $('#modal').hidden = false;
    $('#data-file').addEventListener('change', function (e) { var f = e.target.files[0]; if (f) f.text().then(function (t) { $('#data-text').value = t; }); });
  }

  // ---------- モーダル（初回設定・確認・コース選び） ----------
  function openOnboard() {
    var st = S(), days = 60, lay = st.layout;
    function draw() {
      var d = STORE.addDays(store.today(), days);
      $('#modal').innerHTML = '<div class="box"><p class="eyebrow">はじめに</p><h2>ショトカ道場へようこそ</h2>' +
        '<p>再現した Excel と PowerPoint の画面で、仕事の場面どおりに本物のキーを押して覚える稽古です。覚えた技は間隔をあけて何度も出題され、忘れかけた頃に戻ってきます。</p>' +
        '<div class="opt"><b>いつまでに全部の技を仕上げますか</b><div class="btns">' +
        [30, 60, 90, 120].map(function (n) { return '<button class="btn' + (n === days ? ' primary' : '') + '" data-act="ob-days" data-n="' + n + '">' + n + ' 日後</button>'; }).join('') +
        '<input type="date" id="ob-date" value="' + d + '" min="' + STORE.addDays(store.today(), 14) + '"></div><p class="small">期限：' + fmtDate(d) + '。あとから設定で変えられます。</p></div>' +
        '<div class="opt"><b>キーボードの配列</b><div class="btns">' +
        '<button class="btn' + (lay === 'jis' ? ' primary' : '') + '" data-act="ob-lay" data-v="jis">日本語配列（JIS）</button><button class="btn' + (lay === 'us' ? ' primary' : '') + '" data-act="ob-lay" data-v="us">英語配列（US）</button></div>' +
        '<p class="small">Enter キーの左上に「@」があれば日本語配列です。</p></div>' +
        '<div class="btns end"><button class="btn primary big" data-act="ob-go">はじめる <small>Enter</small></button></div></div>';
      $('#ob-date').addEventListener('change', function (e) { var v = e.target.value; if (v) { days = STORE.diffDays(store.today(), v); draw(); } });
    }
    app.modal = { key: function (ev) { if (ev.key === 'Enter') app.modal.act('ob-go'); },
      act: function (a, el) {
        if (a === 'ob-days') { days = +el.dataset.n; draw(); }
        if (a === 'ob-lay') { lay = el.dataset.v; draw(); }
        if (a === 'ob-go') { st.layout = lay; st.onboarded = true; store.setDeadline(STORE.addDays(store.today(), days)); closeModal(); show('home'); }
      } };
    app.modal.onboard = true;
    $('#modal').hidden = false; draw();
    if (navigator.keyboard && navigator.keyboard.getLayoutMap) {
      navigator.keyboard.getLayoutMap().then(function (map) { var v = map.get('BracketLeft'); if (v === '@') lay = 'jis'; else if (v === '[') lay = 'us'; if (app.modal && $('#ob-date')) draw(); }, function () {});
    }
  }
  function confirmBox(text, yes, onYes) {
    app.modal = { key: function (ev) { if (ev.key === 'Escape') closeModal(); },
      act: function (a) { if (a === 'cf-yes') { closeModal(); onYes(); } else if (a === 'cf-no') closeModal(); } };
    $('#modal').innerHTML = '<div class="box"><h2>確認</h2><p>' + esc(text) + '</p><div class="btns end"><button class="btn danger" data-act="cf-yes">' + esc(yes) + '</button><button class="btn" data-act="cf-no">やめる <small>Esc</small></button></div></div>';
    $('#modal').hidden = false;
  }
  function attackBox() {
    var list = courses();
    if (!list.length) { toast('技を ' + MIN_POOL + ' つ覚えると使えます（いま ' + pool().length + ' つ）'); return; }
    app.modal = { key: function (ev) { if (ev.key === 'Escape') closeModal(); else if (/^[1-9]$/.test(ev.key) && list[+ev.key - 1]) this.go(list[+ev.key - 1].id); },
      go: function (id) { closeModal(); start('attack', { course: id }); },
      act: function (a, el) { if (a === 'ta-go') this.go(el.dataset.id); else if (a === 'cf-no') closeModal(); } };
    $('#modal').innerHTML = '<div class="box"><p class="eyebrow">タイムアタック</p><h2>コースを選ぶ</h2><p>全問クリアするまでの合計時間を競います。ヒントは 1 回につき +' + HINT_PENALTY / 1000 + ' 秒。出題の予定には影響しません。</p><div class="courses">' +
      list.map(function (c, i) { var b = store.attackBest(akey(c.id)); return '<button class="course" data-act="ta-go" data-id="' + c.id + '"><kbd>' + (i + 1) + '</kbd><b>' + esc(c.name) + '</b><span>' + esc(c.sub) + '</span><em>' + (b === null ? '記録なし' : '最速 ' + clock(b, true)) + '</em></button>'; }).join('') +
      '</div><p class="small">レベルの技をすべて覚えると、そのレベルの通しコースが増えます。</p><div class="btns end"><button class="btn" data-act="cf-no">やめる <small>Esc</small></button></div></div>';
    $('#modal').hidden = false;
  }
  function caseBox() {
    var list = CASES;
    app.modal = { key: function (ev) { if (ev.key === 'Escape') closeModal(); else if (/^[1-9]$/.test(ev.key) && list[+ev.key - 1]) this.go(list[+ev.key - 1].id); },
      go: function (id) { closeModal(); start('case', { caseId: id }); },
      act: function (a, el) { if (a === 'case-go') this.go(el.dataset.id); else if (a === 'cf-no') closeModal(); } };
    $('#modal').innerHTML = '<div class="box"><p class="eyebrow">集大成</p><h2>実務課題を選ぶ</h2><p>' + dojo.caseLead + 'やり方も順番も自由で、できた項目から ✓ が付きます。全部そろうまでの時間を記録します。手本は <kbd>F1</kbd>（1 回につき +' + CASE_HINT / 1000 + ' 秒）。</p><div class="courses">' +
      list.map(function (c, i) { var b = store.attackBest('case:' + c.id); return '<button class="course" data-act="case-go" data-id="' + c.id + '"><kbd>' + (i + 1) + '</kbd><b>' + esc(c.title) + '</b><span>' + esc(c.sub) + ' ・ 目安 ' + c.minutes + ' 分</span><em>' + (b === null ? '未クリア' : '最速 ' + clock(b, true)) + '</em></button>'; }).join('') +
      '</div><p class="small">' + dojo.caseNote + '先に試しても構いません。出題の予定には影響しません。</p><div class="btns end"><button class="btn" data-act="cf-no">やめる <small>Esc</small></button></div></div>';
    $('#modal').hidden = false;
  }
  function closeModal() { app.modal = null; $('#modal').hidden = true; $('#modal').innerHTML = ''; }

  // ---------- 入力の振り分け ----------
  function act(a, el) {
    if (app.modal) { app.modal.act(a, el); return; }
    if (a === 'start') start(el.dataset.kind, el.dataset.kind === 'timed' ? { minutes: +el.dataset.min } : {});
    else if (a === 'attack') attackBox();
    else if (a === 'cases') caseBox();
    else if (a === 'dojo') switchDojo(el.dataset.id);
    else if (a === 'catalog') show('catalog');
    else if (a === 'road') { var first = CATALOG.findIndex(function (it) { return it.level === +el.dataset.lv; }); app.catIdx = Math.max(0, first); show('catalog'); }
    else if (a === 'settings') show('settings');
    else if (a === 'home') show('home');
    else if (a === 'again') again();
    else if (a === 'full') toggleFull();
    else if (a === 'free') { app.catIdx = +el.dataset.idx; startFree(el.dataset.id); }
    else if (a === 'add-new') { var s = app.session; if (s && !s.paused && addNew() && s.cur && s.cur.done) advance(); }
    else if (a === 'known') { if (app.session && !app.session.paused) markKnown(); }
    else if (a.indexOf('p-') === 0) pauseAct(a);
    else if (a === 'export') dataBox('export');
    else if (a === 'import') dataBox('import');
    else if (a === 'try-sound') { SND.unlock(); sound('good', { combo: 1 }); setTimeout(function () { sound('good', { combo: 4 }); }, 600); setTimeout(function () { sound('hard'); }, 1300); setTimeout(function () { sound('again'); }, 2000); setTimeout(function () { sound('end'); }, 2800); }
    else if (a === 'reset') confirmBox('進捗をすべて消して、最初からやり直します。' + (cloud && cloud.status !== 'off' ? 'アカウントに保存してある進捗も消え、ほかの PC・ブラウザでも最初からになります。' : '') + '元には戻せません。', '消してやり直す', function () { store.reset(); store.bonus = {}; useDojo('excel'); show('home'); openOnboard(); });
  }
  document.addEventListener('click', function (e) {
    var t = e.target.closest && e.target.closest('[data-act]');
    if (!t) return;
    if (t.blur && t.tagName === 'BUTTON') t.blur();
    act(t.dataset.act, t);
  });
  function typing(e) { var tag = e.target.tagName; return tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA'; }

  window.addEventListener('keydown', function (e) {
    if (app.modal) { if (!typing(e)) { if (e.key === 'Enter') e.preventDefault(); app.modal.key(KEYS.norm(e)); } else if (e.key === 'Escape') e.target.blur(); return; }
    if (app.screen === 'session') { sessionKeyDown(e); return; }
    if (typing(e)) { if (e.key === 'Escape') e.target.blur(); return; }
    if (e.ctrlKey || e.altKey || e.metaKey) return;
    var k = e.key, c = e.code;
    if (app.screen === 'home') {
      if (k === 'Enter' || k === ' ') { e.preventDefault(); start('timed', { minutes: S().minutes }); }
      else if (k === '1') start('timed', { minutes: 3 }); else if (k === '2') start('timed', { minutes: 5 }); else if (k === '3') start('timed', { minutes: 10 });
      else if (c === 'KeyD') start('endless'); else if (c === 'KeyR') start('review'); else if (c === 'KeyT') start('test'); else if (c === 'KeyA') attackBox(); else if (c === 'KeyJ') caseBox();
      else if (c === 'KeyZ') show('catalog'); else if (c === 'KeyS') show('settings');
      else if (c === 'KeyE') switchDojo('excel'); else if (c === 'KeyP') switchDojo('ppt');
    } else if (app.screen === 'result') {
      if (k === 'Enter' || k === 'Escape') { e.preventDefault(); show('home'); } else if (c === 'KeyR') again();
    } else if (app.screen === 'catalog') {
      var n = CATALOG.length;
      if (k === 'ArrowDown') { e.preventDefault(); app.catIdx = Math.min(n - 1, app.catIdx + 1); renderCatalog(); }
      else if (k === 'ArrowUp') { e.preventDefault(); app.catIdx = Math.max(0, app.catIdx - 1); renderCatalog(); }
      else if (k === 'Enter') { e.preventDefault(); startFree(CATALOG[app.catIdx].id); }
      else if (k === 'Escape' || k === 'Backspace') { e.preventDefault(); show('home'); }
    } else if (app.screen === 'settings') {
      if (k === 'Escape') show('home');
    }
  }, true);
  window.addEventListener('keyup', function (e) { if (app.screen === 'session' && !app.modal) sessionKeyUp(e); }, true);
  window.addEventListener('blur', function () { var c = cur(); if (c) c.m.book.alt = { down: false, used: false }; if (app.board) app.board.release(); });
  window.addEventListener('resize', function () { if (app.screen === 'session' && cur()) renderSession(true); });
  window.addEventListener('beforeunload', function (e) { if (app.screen === 'session' && app.session && app.session.results.length) { e.preventDefault(); e.returnValue = ''; } });

  // ---------- 起動 ----------
  window.DOJO = { app: app, store: store, start: start, startFree: startFree, startTask: startTask, show: show, endSession: endSession, addNew: addNew, markKnown: markKnown, courses: courses, useDojo: useDojo, switchDojo: switchDojo, dojo: function () { return dojo; } };
  useDojo(DOJOS[params.get('app')] ? params.get('app') : S().app);

  // ---------- アカウント側の保存 ----------
  // Claude のページとして開いたときは、進捗をアカウント側にも保存する（別の PC・ブラウザでも続きから）。使えないときはこのブラウザの中だけ
  function cloudOn() { return !!cloud && (cloud.status === 'synced' || cloud.status === 'saving'); }
  // 帯に出す状態。このブラウザの中に保存できない環境では「このブラウザに保存中」とは言わない
  function cloudLabel() {
    var st = cloud.status;
    if (!store.persistent && st === 'waiting') return 'アカウント未接続（まだ保存できていません）';
    if (!store.persistent && st === 'stopped') return 'アカウント保存は停止中（保存できていません）';
    return CLOUD.LABEL[st];
  }
  function saveNote() {
    var st = cloud ? cloud.status : 'off', t = cloud && cloud.lastSync ? new Date(cloud.lastSync) : null, hm = t ? '（最後の保存 ' + t.getHours() + ':' + ('0' + t.getMinutes()).slice(-2) + '）' : '';
    var here = store.persistent;
    if (st === 'synced' || st === 'saving') return '進捗は、あなたのアカウントに保存されます' + hm + '。別の PC・別のブラウザでも、同じアカウントでこのページを開けば続きから練習できます。配列・キーボード図・音の設定は端末ごとです。';
    if (st === 'checking') return 'アカウント側の進捗を確認しています。' + (here ? '確認できるまでは、このブラウザの中に保存します。' : '');
    if (st === 'waiting') return 'アカウント側にまだつながっていません。' + (here ? '進捗はこのブラウザの中に保存してあり、つながったら自動でアカウントにも保存します。' : 'このブラウザの中には保存できない環境なので、つながるまでの進捗はページを閉じると消えます。つながったら自動で保存します。');
    if (st === 'stopped') return 'アカウント側への保存が止まっています。' + (here ? '進捗はこのブラウザの中に保存しています。' : 'このブラウザの中にも保存できない環境です。') + 'ページを開き直すと再開を試みます。念のため「書き出す」で控えを取れます。';
    return here ? '進捗はこのブラウザの中に保存されます。別の PC・別のブラウザに移すときは、書き出して読み込みます。' : 'このブラウザでは進捗を保存できません。続きから練習したいときは、終わる前に「書き出す」で控えを取ってください。';
  }
  var onboardAt = Date.now() + 4000, onboardAsked = false;
  function maybeOnboard() {
    if (onboardAsked || S().onboarded || params.get('skip') === '1' || app.session || app.modal) return;
    if (cloud.status === 'checking' && Date.now() < onboardAt) return;      // アカウント側に進捗があるかもしれない。少しだけ待つ
    onboardAsked = true; openOnboard();
  }
  cloud = new CLOUD.Cloud(store, {
    busy: function () { return !!app.session; },
    onChange: function () { renderTop(); var n = $('#save-note'); if (n && app.screen === 'settings') n.textContent = saveNote(); maybeOnboard(); },
    onAdopt: function (how) {
      store.bonus = {}; useDojo(S().app);
      if (app.modal && app.modal.onboard) { closeModal(); onboardAsked = false; }
      if (!app.session) show(app.screen);
      maybeOnboard();
      toast(how === 'merge' ? 'この端末の進捗と、アカウントの進捗を 1 つにまとめました' : 'アカウントに保存してあった進捗を読み込みました', 3600);
    }
  });
  store.onSave = function () { cloud.changed(); };
  document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'hidden') cloud.flush(); });
  window.addEventListener('pagehide', function () { cloud.flush(); });
  window.DOJO.cloud = cloud;

  show('home');
  cloud.start();
  maybeOnboard();
  setTimeout(maybeOnboard, 4100);
})();
