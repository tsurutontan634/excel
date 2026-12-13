/* game.js — 画面の切り替え、セッション進行、採点、キー入力の受け口 */
(function () {
  'use strict';
  var XL = window.XL, XLUI = window.XLUI, KEYS = window.KEYS, EXCEL = window.EXCEL, STORE = window.STORE;
  var CATALOG = EXCEL.ITEMS, LEVELS = EXCEL.LEVELS, byId = EXCEL.byId;
  var params = new URLSearchParams(location.search);
  var store = new STORE.Store(CATALOG);
  var app = { screen: 'home', lock: false, forceLock: params.get('lock') === '1', session: null, view: null, catIdx: 0, bonusNew: 0, last: null, ticker: null, audio: null, modal: null };

  var MODE_LABEL = { lesson: '新しい技', check: '定着チェック', review: '復習', retry: 'もう一度', extra: '追加練習', free: '自由練習' };
  var LOCK_KEYS = ['Escape', 'PageUp', 'PageDown', 'F1', 'F4', 'F5', 'F11', 'F12'];
  'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('').forEach(function (c) { LOCK_KEYS.push('Key' + c); });
  '0123456789'.split('').forEach(function (c) { LOCK_KEYS.push('Digit' + c); });

  // Ctrl+Shift+記号は、ブラウザが返す文字が環境で揺れることがある。押した場所（code）と配列設定から補う
  var SYMBOLS = { jis: { Semicolon: '+', Digit6: '&', IntlRo: '_', Digit1: '!', Digit5: '%', Digit4: '$' }, us: { Equal: '+', Digit7: '&', Minus: '_', Digit1: '!', Digit5: '%', Digit4: '$' } };
  function fixSymbol(ev) {
    if (ev.ctrl && ev.shift && !/^[+&_!%$~()]$/.test(ev.key || '')) { var k = SYMBOLS[layout()][ev.code]; if (k) ev.key = k; }
    return ev;
  }

  function $(s) { return document.querySelector(s); }
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function layout() { return store.state.settings.layout; }
  function lockOn() { return app.lock || app.forceLock; }
  function levelOf(it) { return LEVELS.find(function (l) { return l.id === it.level; }); }
  function fmtDate(s) { var p = s.split('-'); return p[0] + '/' + (+p[1]) + '/' + (+p[2]); }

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

  // ---------- 音・トースト ----------
  function sound(kind) {
    if (!store.state.settings.sound) return;
    try {
      var AC = window.AudioContext || window.webkitAudioContext; if (!AC) return;
      var ctx = app.audio || (app.audio = new AC()), seq = { good: [880, 1320], hard: [660], again: [233], intro: [660, 880], end: [523, 659, 784] }[kind] || [440];
      seq.forEach(function (f, i) {
        var o = ctx.createOscillator(), g = ctx.createGain(), t = ctx.currentTime + i * 0.075;
        o.type = 'triangle'; o.frequency.value = f; g.gain.setValueAtTime(0.0001, t); g.gain.exponentialRampToValueAtTime(0.07, t + 0.012); g.gain.exponentialRampToValueAtTime(0.0001, t + 0.16);
        o.connect(g); g.connect(ctx.destination); o.start(t); o.stop(t + 0.18);
      });
    } catch (e) { /* 音が出せなくても続行 */ }
  }
  var toastTimer = null;
  function toast(text, ms) {
    var t = $('#toast'); t.textContent = text; t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, ms || 2200);
  }

  // ---------- 全画面とキーの確保 ----------
  function lockKeys() {
    if (navigator.keyboard && navigator.keyboard.lock) {
      return navigator.keyboard.lock(LOCK_KEYS).then(function () { app.lock = true; return true; }, function () { app.lock = false; return false; });
    }
    app.lock = false; return Promise.resolve(false);
  }
  function enterFull() {
    if (document.fullscreenElement) return lockKeys();
    var el = document.documentElement;
    if (!el.requestFullscreen) return Promise.resolve(false);
    var req;
    try { req = el.requestFullscreen().then(lockKeys, function () { return false; }); } catch (e) { return Promise.resolve(false); }
    return Promise.race([req, new Promise(function (r) { setTimeout(function () { r(false); }, 1200); })]);
  }
  function toggleFull() {
    if (document.fullscreenElement) document.exitFullscreen();
    else enterFull().then(function () { renderTop(); if (app.screen === 'home') renderHome(); });
  }
  document.addEventListener('fullscreenchange', function () {
    if (!document.fullscreenElement) { app.lock = false; if (navigator.keyboard && navigator.keyboard.unlock) navigator.keyboard.unlock(); }
    renderTop(); if (app.screen === 'home') renderHome();
  });

  // ---------- 画面切り替え ----------
  function show(name) {
    app.screen = name;
    clearTimeout(toastTimer); $('#toast').hidden = true;
    ['home', 'session', 'result', 'catalog', 'settings'].forEach(function (n) { $('#' + n).hidden = n !== name; });
    renderTop();
    if (name === 'home') renderHome();
    if (name === 'result') renderResult();
    if (name === 'catalog') renderCatalog();
    if (name === 'settings') renderSettings();
  }
  function renderTop() {
    var r = store.rank(), sk = store.streak();
    $('#top').innerHTML =
      '<span class="brand">ショトカ<i>道場</i></span>' +
      '<span class="rank"><b>' + r.name + '</b><span class="bar"><i style="width:' + Math.round(r.progress * 100) + '%"></i></span>' + r.xp + ' XP' + (r.next ? ' / 次 ' + r.next.xp : '') + '</span>' +
      '<span class="sp"></span>' +
      (store.persistent ? '' : '<span class="chip warn">このブラウザでは進捗を保存できません</span>') +
      (sk ? '<span class="chip">連続 ' + sk + ' 日</span>' : '') +
      '<span class="chip' + (lockOn() ? ' on' : '') + '">' + (document.fullscreenElement ? (app.lock ? '全画面・全キー練習可' : '全画面') : '通常表示') + '</span>' +
      (app.screen === 'session' ? '' : '<button class="tbtn" data-act="full">' + (document.fullscreenElement ? '全画面を終了' : '全画面にする') + '</button>');
  }

  // ---------- ホーム ----------
  function paceHTML(p) {
    if (!p.deadline) return '<div class="big">期限が未設定です</div><p>設定で「いつまでに仕上げるか」を決めると、必要なペースを出します。</p>';
    if (p.late) return '<div class="big">期限（' + fmtDate(p.deadline) + '）を過ぎています</div><p>設定で期限を引き直してください。</p>';
    var state = p.ahead > 0 ? '<span class="state ahead">予定より ' + p.ahead + ' 個 先行</span>' : p.ahead < 0 ? '<span class="state behind">予定より ' + (-p.ahead) + ' 個 遅れ</span>' : '<span class="state even">予定どおり</span>';
    return '<div class="big">期限 ' + fmtDate(p.deadline) + ' まで あと <em>' + p.daysLeft + '</em> 日</div>' +
      '<div class="meter"><i class="intro" style="width:' + (p.introduced / p.total * 100) + '%"></i><i style="width:' + (p.mastered / p.total * 100) + '%"></i></div>' +
      '<p>習得 <b>' + p.mastered + '</b> / ' + p.total + ' 個（練習中 ' + (p.introduced - p.mastered) + ' 個・未着手 ' + p.remainingNew + ' 個）</p>' +
      '<p>間に合わせるには 1日あたり新しい技 <b>' + p.perDay + '</b> 個</p>' + state;
  }
  function renderHome() {
    store.bonusNew = app.bonusNew;
    var p = store.pace(), due = store.due(lockOn()).length, mins = store.state.settings.minutes;
    var held = CATALOG.filter(function (it) { return it.needsLock && !lockOn(); }).length;
    var lv = LEVELS.map(function (l) {
      var its = CATALOG.filter(function (it) { return it.level === l.id; }), done = its.filter(function (it) { return store.mastered(it.id); }).length;
      return '<div class="lv"><div class="t"><span>Lv' + l.id + '</span><b>' + l.name + '</b><em>' + done + ' / ' + its.length + '</em></div><div class="sub">' + l.sub + '</div>' +
        '<div class="dots">' + its.map(function (it) { return '<span class="dot ' + store.status(it.id) + '" title="' + esc(it.title) + '"></span>'; }).join('') + '</div></div>';
    }).join('');
    function sbtn(m) { return '<button data-act="start" data-min="' + m + '"' + (m === mins ? ' class="main"' : '') + '><b>' + m + ' 分</b><span>' + (m === mins ? 'Enter' : { 3: '1', 5: '2', 10: '3' }[m] + ' キー') + '</span></button>'; }
    $('#home').innerHTML = '<div class="wrap">' +
      '<div class="hero">' +
      '<div class="card today"><h3>今日のセッション</h3><div class="plan">復習 <b>' + due + '</b> 件 ・ 新しい技 <b>' + p.newToday + '</b> 個</div>' +
      '<div class="start">' + sbtn(3) + sbtn(5) + sbtn(10) + '</div>' +
      '<div class="note">' + (p.newToday === 0 && due === 0 && p.introduced > 0 ? '今日の分は終わっています。始めると、苦手な技の追加練習になります。' : '時間が来たら、その1問で終了します。') + '</div>' +
      (held ? '<div class="note warn">全画面でないため、ブラウザに取られるキーを使う技 ' + held + ' 個は出題を保留中です。開始時に自動で全画面にします。</div>' : '') + '</div>' +
      '<div class="card pace"><h3>期限までのペース</h3>' + paceHTML(p) + '</div>' +
      '</div>' +
      '<div class="menu"><button data-act="catalog"><kbd>Z</kbd> 図鑑・自由練習</button><button data-act="bonus"><kbd>N</kbd> 今日の新しい技を +3</button><button data-act="settings"><kbd>S</kbd> 設定</button><button data-act="full"><kbd>F</kbd> 全画面の切り替え</button></div>' +
      '<h2 class="legend-dots">レベル別の進み具合<span class="dot mastered"></span>習得<span class="dot learning"></span>練習中<span class="dot"></span>未着手</h2><div class="levels">' + lv + '</div>' +
      '<p class="note">キー割り当ては Windows 版 Excel（Microsoft 365）を基準にしています。バージョンによって一部異なる場合があります。</p>' +
      '</div>';
  }

  // ---------- セッション ----------
  function buildQueue() {
    store.bonusNew = app.bonusNew;
    var lock = lockOn(), due = store.due(lock).map(function (it) { return { id: it.id, mode: 'review' }; });
    var news = store.nextNew(store.pace().newToday, lock), q = [], di = 0;
    function take(n) { while (n-- > 0 && di < due.length) q.push(due[di++]); }
    take(3);
    news.forEach(function (it) { q.push({ id: it.id, mode: 'lesson' }); take(2); });
    take(Infinity);
    return q;
  }
  function mountView() {
    if (app.view) return;
    app.view = new XLUI.View($('#xl'));
    app.view.onMouse = function () { toast('マウスは封印中。キーボードだけで操作します'); };
  }
  function startSession(minutes) {
    if (app.starting) return;
    app.starting = true;
    store.state.settings.minutes = minutes; store.save();
    enterFull().then(function () {
      app.starting = false;
      app.session = { mode: 'daily', minutes: minutes, endsAt: Date.now() + minutes * 60000, queue: buildQueue(), combo: 0, maxCombo: 0, xp: 0, results: [], savedSec: 0, retries: {}, quotaDone: false, cur: null, paused: false, lastId: null, startRank: store.rank().index };
      beginSession();
    });
  }
  function startFree(id) {
    app.session = { mode: 'free', freeId: id, endsAt: null, queue: [], combo: 0, maxCombo: 0, xp: 0, results: [], savedSec: 0, retries: {}, cur: null, paused: false, lastId: null, startRank: store.rank().index };
    beginSession();
  }
  function beginSession() {
    show('session'); mountView();
    $('#feedback').hidden = true; $('#pause').hidden = true;
    clearInterval(app.ticker); app.ticker = setInterval(tick, 250);
    nextTask();
  }
  function insertLater(task, gap) {
    var s = app.session, q = s.queue;
    if (q.length < gap && s.mode === 'daily') {
      var w = store.weakest(6, lockOn(), [task.id]).filter(function (x) { return !q.some(function (t) { return t.id === x.id; }); });
      while (q.length < gap && w.length) q.push({ id: w.shift().id, mode: 'extra' });
    }
    q.splice(Math.min(gap, q.length), 0, task);
  }
  function nextTask() {
    var s = app.session;
    if (s.mode === 'daily' && Date.now() >= s.endsAt) return endSession();
    var task = s.queue.shift();
    while (task && byId[task.id].needsLock && !lockOn()) task = s.queue.shift();
    if (!task) {
      if (s.mode === 'free') task = { id: s.freeId, mode: 'free' };
      else {
        if (!s.quotaDone) { s.quotaDone = true; if (s.results.length) toast('今日の分は完了。残り時間は苦手な技の追加練習です', 3000); }
        var w = store.weakest(4, lockOn(), s.lastId ? [s.lastId] : null);
        if (!w.length) w = store.weakest(4, lockOn(), null);
        if (!w.length) return endSession();
        task = { id: w[Math.floor(Math.random() * Math.min(3, w.length))].id, mode: 'extra' };
      }
    }
    startTask(task);
  }
  function startTask(task, fixedVariant, fixedSeed) {
    var s = app.session, it = byId[task.id], rec = store.rec(it.id), n = it.variants.length, vi, m, tries = 0;
    if (fixedVariant !== undefined) vi = fixedVariant;
    else if (task.mode === 'lesson') vi = 0;
    else { vi = Math.floor(Math.random() * n); if (n > 1 && rec && rec.v === vi) vi = (vi + 1) % n; }
    do { m = EXCEL.build(it.id, vi, tries === 0 ? fixedSeed : undefined); tries++; } while (m.goal(m.book) && tries < 8);
    s.cur = { task: task, it: it, m: m, vi: vi, seed: m.seed, strokes: 0, hinted: false, resets: 0, shownAt: performance.now(), done: false, log: [] };
    $('#feedback').hidden = true;
    renderSession(true);
  }
  function resetMission(auto) {
    var c = app.session.cur;
    c.m = EXCEL.build(c.it.id, c.vi, c.seed);
    c.strokes = 0; c.log = []; c.resets++;
    if (auto) { c.hinted = true; toast('手数が増えすぎたので盤面を戻しました。ヒントを表示します', 2800); sound('again'); }
    renderSession(true);
  }

  function renderSession(ensure) {
    var s = app.session, c = s.cur;
    if (!c) return;
    renderHud(); renderBrief();
    app.view.render(c.m.book, { ghost: c.m.ghost, ensure: !!ensure });
    renderFoot();
  }
  function remainText() {
    var s = app.session;
    if (s.mode === 'free') return '';
    var rv = s.queue.filter(function (t) { return t.mode === 'review'; }).length, nw = s.queue.filter(function (t) { return t.mode === 'lesson'; }).length;
    return s.quotaDone ? '今日の分は完了' : '残り：復習 ' + rv + ' ・ 新しい技 ' + nw;
  }
  function renderHud() {
    var s = app.session, c = s.cur, lv = levelOf(c.it);
    $('#hud').innerHTML = '<span class="mode ' + c.task.mode + '">' + MODE_LABEL[c.task.mode] + '</span><span>Lv' + lv.id + ' ' + lv.name + '</span><span>' + esc(c.it.title) + '</span>' +
      '<span class="sp"></span><span>' + remainText() + '</span>' +
      (s.combo > 1 ? '<span class="combo">連続 PERFECT <b>×' + s.combo + '</b></span>' : '') +
      '<span class="xp">+<b>' + s.xp + '</b> XP</span><span class="timer" id="timer"></span>';
    tick();
  }
  function tick() {
    var s = app.session, el = $('#timer');
    if (!s || !el) return;
    if (s.mode === 'free') { el.textContent = ''; return; }
    var left = s.endsAt - (s.paused ? s.pausedAt : Date.now());
    if (left <= 0) { el.textContent = '0:00'; el.className = 'timer over'; el.title = 'この1問で終了'; return; }
    var sec = Math.ceil(left / 1000);
    el.textContent = Math.floor(sec / 60) + ':' + (sec % 60 < 10 ? '0' : '') + (sec % 60);
    el.className = 'timer' + (sec <= 30 ? ' low' : '');
  }
  function renderBrief() {
    var c = app.session.cur, it = c.it, m = c.m, lesson = c.task.mode === 'lesson', checks = '', help;
    if (m.checks) checks = '<div class="checks">' + m.checks(m.book).map(function (x) { return '<span class="' + (x[1] ? 'ok' : '') + '">' + (x[1] ? '✓ ' : '□ ') + esc(x[0]) + '</span>'; }).join('') + '</div>';
    if (lesson) help = '<div class="help lesson"><div class="ttl"><span>新しい技</span>' + esc(it.title) + '</div><div>' + keysHTML(m.keys) + '</div><div class="desc">' + esc(it.what) + ' <b>使いどころ：</b>' + esc(it.when) + '</div></div>';
    else if (c.hinted) help = '<div class="help"><div class="ttl"><span>ヒント</span>' + esc(it.title) + '</div><div>' + keysHTML(m.keys) + '</div><div class="desc">' + esc(it.what) + '</div></div>';
    else help = '<div class="help"><div class="par">最短 <b>' + m.par + '</b> 手 ・ いま <b class="' + (c.strokes > m.par ? 'over' : '') + '">' + c.strokes + '</b> 手</div>' +
      '<div class="desc">わからなければ <kbd>F1</kbd> でヒント。盤面を最初に戻すなら <kbd>Shift</kbd><span class="plus">+</span><kbd>F1</kbd></div></div>';
    $('#brief').innerHTML = '<div class="ask"><div class="who">' + esc(m.who) + 'より</div><div class="prompt">' + m.prompt + '</div>' + checks + '</div>' + help;
  }
  function renderFoot() {
    var c = app.session.cur;
    $('#foot').innerHTML = '<span>押したキー</span><div class="log">' + c.log.slice(-9).map(function (p) { return '<span class="k">' + p.map(function (x) { return '<kbd>' + esc(x) + '</kbd>'; }).join('+') + '</span>'; }).join('') + '</div>' +
      '<span class="legend"><kbd>F1</kbd> ヒント　<kbd>Shift</kbd>+<kbd>F1</kbd> やり直し　<kbd>F9</kbd> 中断' + (app.lock ? '　Esc 長押しで全画面解除' : '') + '</span>';
  }

  function afterInput() {
    var s = app.session, c = s.cur, ok = false;
    renderSession(false);
    try { ok = c.m.goal(c.m.book); } catch (e) { ok = false; }
    if (ok) success();
    else if (c.strokes > c.m.par * 3 + 8) resetMission(true);
  }
  function success() {
    var s = app.session, c = s.cur, it = c.it, mode = c.task.mode, ms = performance.now() - c.shownAt;
    c.done = true;
    var grade = mode === 'lesson' ? 'intro' : c.hinted ? 'again' : (c.strokes <= c.m.par && c.resets === 0) ? 'good' : 'hard';
    var fast = grade === 'good' && ms < 1500 + c.m.par * 900;
    if (grade === 'good') { s.combo++; s.maxCombo = Math.max(s.maxCombo, s.combo); } else if (grade !== 'intro') s.combo = 0;
    var xp = grade === 'good' ? Math.round(10 * Math.min(2, 1 + (s.combo - 1) * 0.1)) + (fast ? 5 : 0) : grade === 'hard' ? 5 : grade === 'intro' ? 4 : 2;
    var saved = (grade === 'good' || grade === 'hard') ? Math.max(0, it.mouse - ms / 1000) : 0;
    store.grade(it.id, grade, { ms: ms, variant: c.vi, free: mode === 'free' });
    store.logMission(grade, saved, xp);
    s.xp += xp; s.savedSec += saved;
    s.results.push({ id: it.id, grade: grade, ms: ms, strokes: c.strokes, par: c.m.par, mode: mode });
    if (mode === 'lesson') insertLater({ id: it.id, mode: 'check' }, 2);
    else if (mode !== 'free' && (grade === 'again' || grade === 'hard')) { s.retries[it.id] = (s.retries[it.id] || 0) + 1; if (s.retries[it.id] <= 2) insertLater({ id: it.id, mode: 'retry' }, 3); }
    s.lastId = it.id;
    sound(grade);
    var fb = $('#feedback'), sec = (ms / 1000).toFixed(1), h;
    if (grade === 'good') h = '<div class="g">PERFECT</div><div class="d"><b>' + sec + ' 秒</b> ・ ' + c.strokes + ' 手' + (fast ? ' ・ 速い！' : '') + '（マウス操作の目安 約 ' + it.mouse + ' 秒）</div>';
    else if (grade === 'hard') h = '<div class="g">クリア</div><div class="d">' + (c.resets ? 'やり直しあり' : '<b>' + c.strokes + ' 手</b>かかった（最短 ' + c.m.par + ' 手）') + '。あとでもう一度出ます</div><div class="best">最短の押し方　' + keysHTML(c.m.keys) + '</div>';
    else if (grade === 'again') h = '<div class="g">クリア（ヒントあり）</div><div class="d">少しあとで、何も見ずにもう一度出ます</div><div class="best">' + keysHTML(c.m.keys) + '</div>';
    else h = '<div class="g">覚えた！</div><div class="d">少しあとで、ヒントなしでもう一度出ます</div>' + (it.tip ? '<div class="best">メモ：' + esc(it.tip) + '</div>' : '');
    fb.className = grade; fb.innerHTML = h + '<div class="skip">Enter で次へ</div>'; fb.hidden = false;
    renderHud(); renderTop();
    c.readyAt = performance.now() + 250;
    c.timer = setTimeout(advance, grade === 'good' ? 750 : grade === 'intro' ? (it.tip ? 3200 : 1500) : 3200);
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
    el.innerHTML = '<div class="box"><h3>中断中</h3><div class="row"><kbd>Enter</kbd>再開する</div>' +
      (s.mode === 'free' ? '<div class="row"><kbd>H</kbd>図鑑に戻る</div>' : '<div class="row"><kbd>Q</kbd>ここで終了して結果を見る</div><div class="row"><kbd>H</kbd>ホームに戻る（ここまでの記録は保存済み）</div>') + '</div>';
    el.hidden = false;
  }
  function endSession(silent) {
    var s = app.session;
    clearInterval(app.ticker);
    if (s && s.cur) clearTimeout(s.cur.timer);
    $('#feedback').hidden = true; $('#pause').hidden = true;
    if (!s) return show('home');
    if (s.results.length && s.mode === 'daily') store.logSession();
    app.last = s; app.session = null;
    if (s.mode === 'free') return show('catalog');
    if (silent || !s.results.length) return show('home');
    sound('end'); show('result');
  }

  function sessionKeyDown(e) {
    var s = app.session, c = s.cur, ev = KEYS.norm(e);
    if (ev.meta) return;
    if (ev.key === 'F12' || (ev.ctrl && ev.shift && (ev.code === 'KeyI' || ev.code === 'KeyJ'))) return;
    if (ev.key === 'F11' && !ev.shift) { e.preventDefault(); toggleFull(); return; }
    e.preventDefault();
    if (ev.key === 'F9') { if (!ev.repeat) togglePause(); return; }
    if (s.paused) {
      if (ev.key === 'Enter') togglePause();
      else if (ev.code === 'KeyQ' && s.mode !== 'free') endSession();
      else if (ev.code === 'KeyH') endSession(true);
      return;
    }
    if (!c) return;
    if (c.done) { if ((ev.key === 'Enter' || ev.key === ' ') && !ev.repeat && performance.now() > c.readyAt) advance(); return; }
    if (ev.key === 'F1') { if (ev.repeat) return; if (ev.shift) resetMission(false); else { if (c.task.mode !== 'lesson') c.hinted = true; renderBrief(); } return; }
    if (ev.key === 'Process' || e.isComposing) { toast('日本語入力がオンです。半角/全角キーで英数に切り替えてください'); return; }
    if (XL.MODS[ev.key]) { c.m.book.handleKey(ev); return; }
    c.m.book.handleKey(fixSymbol(ev));
    c.strokes++; c.log.push(KEYS.label(ev));
    afterInput();
  }
  function sessionKeyUp(e) {
    var s = app.session; if (!s || !s.cur || s.paused || s.cur.done) return;
    var c = s.cur;
    if (e.key === 'Alt') e.preventDefault();
    if (c.m.book.handleKeyUp(KEYS.norm(e))) { c.strokes++; c.log.push(['Alt']); afterInput(); }
  }

  // ---------- 結果 ----------
  function renderResult() {
    var s = app.last, p = store.pace(), r = store.rank();
    var n = s.results.length, good = s.results.filter(function (x) { return x.grade === 'good'; }).length;
    var learned = s.results.filter(function (x) { return x.grade === 'intro'; }).map(function (x) { return byId[x.id]; });
    var graded = s.results.filter(function (x) { return x.grade !== 'intro'; }).length;
    var order = { again: 0, hard: 1, intro: 2, good: 3 }, per = {};
    s.results.forEach(function (x) { var q = per[x.id] || (per[x.id] = { id: x.id, n: 0, worst: 'good', best: null }); q.n++; if (order[x.grade] < order[q.worst]) q.worst = x.grade; if (x.grade === 'good' && (q.best === null || x.ms < q.best)) q.best = x.ms; });
    var rows = Object.keys(per).map(function (k) { return per[k]; }).sort(function (a, b) { return order[a.worst] - order[b.worst]; });
    var label = { good: 'PERFECT', hard: '遠回り', again: 'ヒント使用', intro: '新しく覚えた' };
    var up = r.index > s.startRank ? '<p class="lead" style="color:var(--amber)">ランクアップ：<b>' + r.name + '</b> になりました。</p>' : '';
    $('#result').innerHTML = '<div class="wrap"><h1>セッション終了</h1><p class="lead">' + s.minutes + ' 分 ・ +' + s.xp + ' XP</p>' + up +
      '<div class="res-top">' +
      '<div class="stat"><b>' + n + '</b><span>こなした課題</span></div>' +
      '<div class="stat"><b>' + (graded ? Math.round(good / graded * 100) : 0) + '%</b><span>PERFECT 率（' + good + ' / ' + graded + '）・最大連続 ' + s.maxCombo + '</span></div>' +
      '<div class="stat"><b>' + learned.length + '</b><span>新しく覚えた技</span></div>' +
      '<div class="stat"><b>約 ' + Math.round(s.savedSec) + ' 秒</b><span>マウス操作より速かった分（目安）</span></div></div>' +
      '<div class="card pace" style="margin-top:12px"><h3>期限までのペース</h3>' + paceHTML(p) + '</div>' +
      '<h2>今回やった技（苦手な順）</h2><table class="list"><tr><th>技</th><th>キー</th><th>結果</th><th>回数</th><th>次に出る日</th></tr>' +
      rows.map(function (q) { var it = byId[q.id], rec = store.rec(q.id); return '<tr><td>' + esc(it.title) + '</td><td>' + keysHTML(it.keys) + '</td><td><span class="badge ' + q.worst + '">' + label[q.worst] + '</span></td><td>' + q.n + '</td><td>' + (rec && rec.due ? (rec.due <= store.today() ? '今日もう一度' : fmtDate(rec.due)) : '') + '</td></tr>'; }).join('') + '</table>' +
      '<div class="menu"><button data-act="home"><kbd>Enter</kbd> ホームへ</button><button data-act="again"><kbd>R</kbd> もう1セッション</button></div></div>';
  }

  // ---------- 図鑑 ----------
  function renderCatalog() {
    var label = { new: '未着手', learning: '練習中', mastered: '習得' }, idx = 0, html = '<div class="wrap"><h1>図鑑</h1><p class="lead"><kbd>↑</kbd><kbd>↓</kbd> で選んで <kbd>Enter</kbd> で自由練習（出題スケジュールには影響しません）。<kbd>Esc</kbd> でホームへ。</p>';
    LEVELS.forEach(function (l) {
      html += '<div class="cat-lv"><h2>Lv' + l.id + ' ' + l.name + ' — ' + l.sub + '</h2>';
      CATALOG.filter(function (it) { return it.level === l.id; }).forEach(function (it) {
        var st = store.status(it.id), i = idx++;
        html += '<div class="cat-row' + (i === app.catIdx ? ' sel' : '') + (st === 'new' ? ' locked' : '') + '" data-act="free" data-id="' + it.id + '" data-idx="' + i + '">' +
          '<div class="nm">' + esc(it.title) + '</div><div>' + keysHTML(it.keys) + '</div><div class="wh">' + esc(it.when) + '</div><div><span class="badge ' + st + '">' + label[st] + '</span></div></div>';
      });
      html += '</div>';
    });
    $('#catalog').innerHTML = html + '</div>';
    var sel = $('#catalog .cat-row.sel'); if (sel && sel.scrollIntoView) sel.scrollIntoView({ block: 'nearest' });
  }

  // ---------- 設定 ----------
  function renderSettings() {
    var st = store.state.settings;
    function opt(v, l, cur) { return '<option value="' + v + '"' + (String(cur) === String(v) ? ' selected' : '') + '>' + l + '</option>'; }
    $('#settings').innerHTML = '<div class="wrap"><h1>設定</h1><p class="lead"><kbd>Esc</kbd> でホームへ。</p><div class="form">' +
      '<label>仕上げる期限</label><div><input type="date" id="set-deadline" value="' + (st.deadline || '') + '" min="' + store.today() + '"></div>' +
      '<div class="hint">期限を変えると、その日を起点にペースを引き直します。</div>' +
      '<label>キーボード配列</label><div><select id="set-layout">' + opt('jis', '日本語配列（JIS）', st.layout) + opt('us', '英語配列（US）', st.layout) + '</select></div>' +
      '<div class="hint">＋ や ＆ などの記号キーの場所が変わるため、ヒントの表示を合わせます。</div>' +
      '<label>効果音</label><div><select id="set-sound">' + opt('1', 'オン', st.sound ? 1 : 0) + opt('0', 'オフ', st.sound ? 1 : 0) + '</select></div>' +
      '<label>進捗データ</label><div class="btns"><button class="btn" data-act="export">書き出す（バックアップ）</button><button class="btn" data-act="import">読み込む</button><button class="btn danger" data-act="reset">最初からやり直す</button></div>' +
      '<div class="hint">進捗はこのブラウザの中にだけ保存されます。別のPC・別のブラウザに移すときは書き出して読み込みます。</div>' +
      '</div><div class="menu"><button data-act="home"><kbd>Esc</kbd> ホームへ</button></div><input type="file" id="set-file" accept=".json,application/json" hidden></div>';
    $('#set-deadline').addEventListener('change', function (e) { store.setDeadline(e.target.value || null); toast('期限を更新しました'); });
    $('#set-layout').addEventListener('change', function (e) { st.layout = e.target.value; store.save(); });
    $('#set-sound').addEventListener('change', function (e) { st.sound = e.target.value === '1'; store.save(); });
    $('#set-file').addEventListener('change', function (e) {
      var f = e.target.files[0]; if (!f) return;
      f.text().then(function (t) { try { store.import(t); toast('読み込みました'); renderSettings(); renderTop(); } catch (err) { toast('読み込めませんでした：' + err.message); } });
    });
  }
  function exportData() {
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([store.export()], { type: 'application/json' }));
    a.download = 'shortcut-dojo-' + store.today() + '.json'; document.body.appendChild(a); a.click(); a.remove();
  }

  // ---------- 初回設定 ----------
  function openOnboard() {
    var st = store.state.settings, days = 60, lay = st.layout;
    function draw() {
      var d = STORE.addDays(store.today(), days);
      $('#modal').innerHTML = '<div class="box"><h2>ショトカ道場へようこそ</h2>' +
        '<p>再現した Excel の画面で、仕事の場面どおりに本物のキーを押して覚える練習です。覚えた技は間隔をあけて何度も出題され、忘れかけた頃に戻ってきます。</p>' +
        '<div class="opt"><b>いつまでに全部の技を仕上げますか？</b><div class="btns">' +
        [30, 60, 90, 120].map(function (n) { return '<button class="btn' + (n === days ? ' primary' : '') + '" data-act="ob-days" data-n="' + n + '">' + n + ' 日後</button>'; }).join('') +
        '<input type="date" id="ob-date" value="' + d + '" min="' + STORE.addDays(store.today(), 14) + '"></div><p style="margin:6px 0 0;font-size:12.5px">期限：' + fmtDate(d) + '。あとから設定で変えられます。</p></div>' +
        '<div class="opt"><b>キーボードの配列は？</b><div class="btns">' +
        '<button class="btn' + (lay === 'jis' ? ' primary' : '') + '" data-act="ob-lay" data-v="jis">日本語配列（JIS）</button><button class="btn' + (lay === 'us' ? ' primary' : '') + '" data-act="ob-lay" data-v="us">英語配列（US）</button></div>' +
        '<p style="margin:6px 0 0;font-size:12.5px">Enter キーの左上に「@」があれば日本語配列です。</p></div>' +
        '<div class="btns" style="margin-top:20px"><button class="btn primary" data-act="ob-go">はじめる <small>Enter</small></button></div></div>';
      $('#ob-date').addEventListener('change', function (e) { var v = e.target.value; if (v) { days = STORE.diffDays(store.today(), v); draw(); } });
    }
    app.modal = { key: function (ev) { if (ev.key === 'Enter') app.modal.act('ob-go'); },
      act: function (a, el) {
        if (a === 'ob-days') { days = +el.dataset.n; draw(); }
        if (a === 'ob-lay') { lay = el.dataset.v; draw(); }
        if (a === 'ob-go') { st.layout = lay; st.onboarded = true; store.setDeadline(STORE.addDays(store.today(), days)); closeModal(); show('home'); }
      } };
    $('#modal').hidden = false; draw();
    if (navigator.keyboard && navigator.keyboard.getLayoutMap) {
      navigator.keyboard.getLayoutMap().then(function (map) { var v = map.get('BracketLeft'); if (v === '@') lay = 'jis'; else if (v === '[') lay = 'us'; if (app.modal) draw(); }, function () {});
    }
  }
  function confirmBox(text, yes, onYes) {
    app.modal = { key: function (ev) { if (ev.key === 'Escape') closeModal(); },
      act: function (a) { if (a === 'cf-yes') { closeModal(); onYes(); } else if (a === 'cf-no') closeModal(); } };
    $('#modal').innerHTML = '<div class="box"><h2>確認</h2><p>' + esc(text) + '</p><div class="btns" style="margin-top:18px"><button class="btn danger" data-act="cf-yes">' + esc(yes) + '</button><button class="btn" data-act="cf-no">やめる <small>Esc</small></button></div></div>';
    $('#modal').hidden = false;
  }
  function closeModal() { app.modal = null; $('#modal').hidden = true; $('#modal').innerHTML = ''; }

  // ---------- 入力の振り分け ----------
  function act(a, el) {
    if (app.modal) { app.modal.act(a, el); return; }
    if (a === 'start') startSession(+el.dataset.min);
    else if (a === 'catalog') show('catalog');
    else if (a === 'settings') show('settings');
    else if (a === 'home') show('home');
    else if (a === 'again') startSession(store.state.settings.minutes);
    else if (a === 'full') toggleFull();
    else if (a === 'bonus') { app.bonusNew += 3; renderHome(); toast('今日の新しい技を 3 個増やしました'); }
    else if (a === 'free') { app.catIdx = +el.dataset.idx; startFree(el.dataset.id); }
    else if (a === 'export') exportData();
    else if (a === 'import') $('#set-file').click();
    else if (a === 'reset') confirmBox('進捗をすべて消して、最初からやり直します。元には戻せません。', '消してやり直す', function () { store.reset(); app.bonusNew = 0; show('home'); openOnboard(); });
  }
  document.addEventListener('click', function (e) { var t = e.target.closest && e.target.closest('[data-act]'); if (t) act(t.dataset.act, t); });

  window.addEventListener('keydown', function (e) {
    if (app.modal) { if (e.target.tagName !== 'INPUT') { if (e.key === 'Enter') e.preventDefault(); app.modal.key(KEYS.norm(e)); } return; }
    if (app.screen === 'session') { sessionKeyDown(e); return; }
    var tag = e.target.tagName;
    if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') { if (e.key === 'Escape') e.target.blur(); return; }
    if (e.ctrlKey || e.altKey || e.metaKey) return;
    var k = e.key, c = e.code;
    if (app.screen === 'home') {
      if (k === 'Enter' || k === ' ') { e.preventDefault(); startSession(store.state.settings.minutes); }
      else if (k === '1') startSession(3); else if (k === '2') startSession(5); else if (k === '3') startSession(10);
      else if (c === 'KeyZ') show('catalog'); else if (c === 'KeyS') show('settings'); else if (c === 'KeyF') toggleFull(); else if (c === 'KeyN') act('bonus');
    } else if (app.screen === 'result') {
      if (k === 'Enter' || k === 'Escape') { e.preventDefault(); show('home'); } else if (c === 'KeyR') startSession(store.state.settings.minutes);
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
  window.addEventListener('blur', function () { var s = app.session; if (s && s.cur) s.cur.m.book.alt = { down: false, used: false }; });
  window.addEventListener('resize', function () { if (app.screen === 'session' && app.session && app.session.cur) renderSession(true); });
  window.addEventListener('beforeunload', function (e) { if (app.screen === 'session' && app.session && app.session.results.length) { e.preventDefault(); e.returnValue = ''; } });

  // ---------- 起動 ----------
  window.DOJO = { app: app, store: store, startSession: startSession, startFree: startFree, startTask: startTask, show: show, endSession: endSession };
  show('home');
  if (!store.state.settings.onboarded && params.get('skip') !== '1') openOnboard();
})();
