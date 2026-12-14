/* store.js — 進捗の保存、出題間隔（間隔反復）、期限に対するペース計算 */
(function (root) {
  'use strict';
  var KEY = 'shortcut-dojo:v1';
  var INTERVALS = [0, 1, 3, 7, 14, 30, 60];   // 箱ごとの次回出題までの日数
  var MASTER_BOX = 3;                          // 別の日に3回続けて成功 = 習得
  var BUFFER_DAYS = 7;                         // 期限のこの日数前までに全項目を出し終える
  var MIN_NEW = 3;                             // 期限が遠くても、1日に出す新しい技の最低数
  var RANKS = [
    { xp: 0, name: 'インターン' }, { xp: 150, name: 'アナリスト' }, { xp: 500, name: 'シニアアナリスト' }, { xp: 1200, name: 'コンサルタント' },
    { xp: 2500, name: 'シニアコンサルタント' }, { xp: 4500, name: 'マネージャー' }, { xp: 7500, name: 'プリンシパル' }, { xp: 12000, name: 'パートナー' }
  ];

  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function ymd(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function parseYmd(s) { var p = s.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  function addDays(s, n) { var d = parseYmd(s); d.setDate(d.getDate() + n); return ymd(d); }
  function diffDays(a, b) { return Math.round((parseYmd(b) - parseYmd(a)) / 86400000); }

  function fresh(today) {
    return { v: 1, settings: { app: 'excel', layout: 'jis', minutes: 5, sound: true, volume: 0.7, keySound: true, kbd: 'hint', kbdModel: 'full', focus: 0, focusBy: {}, deadline: null, bases: {}, started: today, onboarded: false },
      items: {}, stats: { xp: 0, sessions: 0, savedSec: 0, streak: 0, lastDay: null, days: {}, attack: {}, tests: [] } };
  }

  var DEVICE_KEYS = ['layout', 'kbd', 'kbdModel', 'sound', 'volume', 'keySound'];   // 端末ごとに持つ設定（アカウント側の内容で上書きしない）
  function valid(st) { return !!st && st.v === 1 && !!st.items && typeof st.items === 'object' && !!st.settings && typeof st.settings === 'object'; }
  function hasProgress(st) { return !!st && (Object.keys(st.items || {}).length > 0 || ((st.stats || {}).xp || 0) > 0); }
  // 時刻の印がない（この仕組みより前の）データには、最後に練習した日から印を付ける
  function stamp(st) {
    if (typeof st.savedAt === 'number') { if (typeof st.progAt !== 'number') st.progAt = hasProgress(st) ? st.savedAt : 0; return; }
    var day = st.stats && st.stats.lastDay, t = hasProgress(st) ? (day ? parseYmd(day).getTime() + 86399000 : 1) : 0;
    st.savedAt = t; st.progAt = t;
  }
  // 同じ技の記録が 2 つあるとき、どちらを残すか：着手済み → 最後に練習した日が新しい → 練習した回数が多い → 箱が上
  // （新しいほうで間違えて箱が下がっていたら、それが今の実力なので下がったほうを残す）
  function rank(r) { return r ? [r.intro ? 1 : 0, r.last || '', r.seen || 0, r.box || 0] : [-1, '', 0, 0]; }
  function ahead(a, b) { var x = rank(a), y = rank(b); for (var i = 0; i < x.length; i++) if (x[i] !== y[i]) return x[i] > y[i]; return false; }
  function fastest(x, y) { return typeof x === 'number' && typeof y === 'number' ? Math.min(x, y) : (typeof x === 'number' ? x : (typeof y === 'number' ? y : null)); }
  // 2 つの進捗を 1 つにまとめる。土台は進捗の新しいほう。技は最後に練習したほう、XP などは大きいほう、タイムは速いほうを残す
  function mergeStates(a, b) {
    var newer = (a.progAt || 0) >= (b.progAt || 0) ? a : b, older = newer === a ? b : a, out = JSON.parse(JSON.stringify(newer));
    var oi = older.items || {}, S1 = out.stats = out.stats || {}, S2 = older.stats || {};
    out.items = out.items || {};
    Object.keys(oi).forEach(function (id) {
      var mine = out.items[id], best = fastest(mine && mine.best, oi[id] && oi[id].best);
      if (ahead(oi[id], mine)) out.items[id] = JSON.parse(JSON.stringify(oi[id]));
      if (out.items[id]) out.items[id].best = best;
    });
    ['xp', 'sessions', 'savedSec'].forEach(function (k) { S1[k] = Math.max(S1[k] || 0, S2[k] || 0); });
    if ((S2.lastDay || '') > (S1.lastDay || '')) { S1.lastDay = S2.lastDay; S1.streak = S2.streak || 0; }
    S1.days = S1.days || {};
    Object.keys(S2.days || {}).forEach(function (d) { if (!S1.days[d] || (S2.days[d].missions || 0) > (S1.days[d].missions || 0)) S1.days[d] = S2.days[d]; });
    S1.attack = S1.attack || {};
    Object.keys(S2.attack || {}).forEach(function (c) { if (!S1.attack[c] || S2.attack[c].best < S1.attack[c].best) S1.attack[c] = S2.attack[c]; });
    var seen = {}, tests = (S1.tests || []).concat(S2.tests || []).filter(function (t) { var k = [t.day, t.score, t.n, t.ms].join('|'); if (seen[k]) return false; seen[k] = 1; return true; });
    tests.sort(function (x, y) { return x.day < y.day ? -1 : x.day > y.day ? 1 : 0; });
    S1.tests = tests.slice(-30);
    delete out.resetAt;
    return out;
  }

  // catalogs: { excel: [...], ppt: [...] } のように、道場（アプリ）ごとの全項目（出題順）。配列を渡すと Excel だけになる
  function Store(catalogs, opts) {
    opts = opts || {};
    this.catalogs = Array.isArray(catalogs) ? { excel: catalogs } : catalogs;
    this.app = Object.keys(this.catalogs)[0];
    this.catalog = this.catalogs[this.app];   // いま使っている道場の全項目。習得の記録は id で分かれているので、切り替えても混ざらない
    this.bonus = {};
    this.now = opts.now || function () { return new Date(); };
    this.storage = opts.storage !== undefined ? opts.storage : safeStorage();
    this.persistent = !!this.storage;
    this.state = null;
    this.load();
  }
  function safeStorage() {
    try { var s = root.localStorage; if (!s) return null; s.setItem(KEY + ':t', '1'); s.removeItem(KEY + ':t'); return s; } catch (e) { return null; }
  }
  Store.prototype.today = function () { return ymd(this.now()); };
  // 道場を切り替える。期限が決まっていて、その道場のペースの起点がまだなければ、今日を起点にする
  Store.prototype.use = function (app) {
    if (!this.catalogs[app]) app = Object.keys(this.catalogs)[0];
    this.app = app; this.catalog = this.catalogs[app];
    var st = this.state.settings;
    if (st.deadline && !this.base()) { this.setBase({ day: this.today(), intro: this.countIntroduced() }); this.save(); }
    return app;
  };
  // ペースの起点（期限を決めた日と、その時点の着手数）。Excel は以前からの settings.base、ほかは settings.bases に持つ
  Store.prototype.base = function () { var st = this.state.settings; return this.app === 'excel' ? (st.base || null) : ((st.bases || {})[this.app] || null); };
  Store.prototype.setBase = function (b) { var st = this.state.settings; if (this.app === 'excel') st.base = b; else { st.bases = st.bases || {}; st.bases[this.app] = b; } };
  Store.prototype.focus = function () { var st = this.state.settings; return +(this.app === 'excel' ? st.focus : (st.focusBy || {})[this.app]) || 0; };
  Store.prototype.setFocus = function (v) { var st = this.state.settings; if (this.app === 'excel') st.focus = +v; else { st.focusBy = st.focusBy || {}; st.focusBy[this.app] = +v; } this.save(); };
  Store.prototype.load = function () {
    var st = null;
    try { var raw = this.storage && this.storage.getItem(KEY); if (raw) st = JSON.parse(raw); } catch (e) { st = null; }
    if (!st || st.v !== 1) st = fresh(this.today());
    var f = fresh(this.today());
    st.settings = Object.assign(f.settings, st.settings); st.stats = Object.assign(f.stats, st.stats); st.items = st.items || {};
    this.state = st;
    stamp(st);
  };
  // 保存する。progress=true は「進捗が変わった」保存（技の記録・XP・記録・期限・読み込み・やり直し）。設定だけの変更は false
  // savedAt は最後に保存した時刻、progAt は最後に進捗が変わった時刻。アカウント側との突き合わせに使う
  Store.prototype.save = function (progress) {
    var t = Math.max(this.now().getTime(), (this.state.savedAt || 0) + 1);   // 必ず前より大きくする（端末の時計がずれていても、変更があったことが分かるように）
    this.state.savedAt = t; if (progress) this.state.progAt = t;
    this.persist();
    if (this.onSave) { try { this.onSave(); } catch (e) { /* 保存の通知で練習を止めない */ } }
  };
  Store.prototype.persist = function () { try { if (this.storage) this.storage.setItem(KEY, JSON.stringify(this.state)); } catch (e) { this.persistent = false; } };
  Store.prototype.hasProgress = function () { return hasProgress(this.state); };

  // ----- アカウント側の保存との突き合わせ（cloud.js から使う） -----
  // アカウント側へ送る中身。syncAt（どの版と同期済みか）は、この端末だけの覚え書きなので入れない
  Store.prototype.snapshot = function () { var c = JSON.parse(JSON.stringify(this.state)); delete c.syncAt; return JSON.stringify(c); };
  Store.prototype.markSynced = function (at) { this.state.syncAt = at; this.persist(); };
  // アカウント側の内容に入れ替える。いまの手元の進捗は控えに残し、配列や音などこの端末の設定は手元のものを保つ
  Store.prototype.adopt = function (remote, at) {
    var cur = this.state, st = JSON.parse(JSON.stringify(remote));
    if (!valid(st)) throw new Error('形式が違います');
    if (hasProgress(cur)) this.backup(cur);
    if (cur.settings && cur.settings.onboarded) DEVICE_KEYS.forEach(function (k) { if (cur.settings[k] !== undefined) st.settings[k] = cur.settings[k]; });
    this.state = st; this.load_fix(); stamp(st);
    st.syncAt = at; st.savedAt = at;
    this.use(this.catalogs[st.settings.app] ? st.settings.app : this.app);
    this.persist();
  };
  // 手元とアカウント側の両方に、相手の知らない進捗があるとき：技ごとに進んでいるほうを残して 1 つにまとめる
  // at はまとめた相手（アカウント側）の版。まとめたあとの手元は「その版を取り込み済みで、さらに変更あり」になる
  Store.prototype.mergeWith = function (remote, at) {
    if (!valid(remote)) throw new Error('形式が違います');
    this.backup(this.state);
    var merged = mergeStates(this.state, remote);
    DEVICE_KEYS.forEach(function (k) { if (this.state.settings[k] !== undefined) merged.settings[k] = this.state.settings[k]; }, this);
    merged.savedAt = Math.max(merged.savedAt || 0, this.state.savedAt || 0, at || 0);   // まとめた結果は、どちらの版よりも新しい（時計のずれた端末が混ざっていても）
    this.state = merged; this.load_fix();
    merged.syncAt = at;
    this.use(this.catalogs[merged.settings.app] ? merged.settings.app : this.app);
    this.save(true);
  };
  Store.prototype.backup = function (st) { try { if (this.storage) this.storage.setItem(KEY + ':backup', JSON.stringify({ at: this.now().getTime(), state: st })); } catch (e) { /* 控えが取れなくても続ける */ } };
  Store.prototype.export = function () { return JSON.stringify(this.state, null, 1); };
  Store.prototype.import = function (text) {
    var st = JSON.parse(text);
    if (!st || st.v !== 1 || !st.items || !st.settings) throw new Error('形式が違います');
    // 読み込みは「置き換え」。どの版と同期済みかは手元のものを引き継ぐので、アカウント側もこの内容に置き換わる
    var at = this.state && this.state.syncAt;
    if (at !== undefined) st.syncAt = at; else delete st.syncAt;
    st.savedAt = Math.max(+st.savedAt || 0, (this.state && this.state.savedAt) || 0, at || 0);   // 古い書き出しでも「いまの版より新しい変更」として扱う
    delete st.resetAt;
    this.state = st; this.load_fix(); this.save(true);
  };
  Store.prototype.load_fix = function () { var f = fresh(this.today()); this.state.settings = Object.assign(f.settings, this.state.settings); this.state.stats = Object.assign(f.stats, this.state.stats); };
  // 最初からやり直す。resetAt を残すので、アカウント側にも「消した」ことが伝わる（syncAt は保つ）
  Store.prototype.reset = function () {
    var old = this.state || {}, st = fresh(this.today());
    if (old.syncAt !== undefined) st.syncAt = old.syncAt;
    st.savedAt = old.savedAt || 0;
    this.state = st; this.save(true); st.resetAt = st.savedAt; this.persist();
  };

  // ----- 項目の状態 -----
  Store.prototype.rec = function (id) { return this.state.items[id] || null; };
  Store.prototype.introduced = function (id) { var r = this.rec(id); return !!r && !!r.intro; };
  Store.prototype.box = function (id) { var r = this.rec(id); return r ? r.box : 0; };
  Store.prototype.mastered = function (id) { return this.box(id) >= MASTER_BOX; };
  Store.prototype.status = function (id) {
    var r = this.rec(id);
    if (!r || !r.intro) return 'new';
    if (r.box >= MASTER_BOX) return 'mastered';
    return 'learning';
  };

  // 結果を記録する。grade: intro(初回の手ほどき) / good(最短で成功) / hard(成功だが遠回り) / again(ヒント使用・迷子)
  // countsForSchedule=false のときは自由練習（出題間隔は動かさない）
  Store.prototype.grade = function (id, grade, info) {
    info = info || {};
    var today = this.today(), st = this.state, r = st.items[id];
    if (!r) r = st.items[id] = { box: 0, due: today, seen: 0, ok: 0, miss: 0, best: null, intro: null, last: null, retry: false, v: -1 };
    r.seen++; r.last = today;
    if (info.variant !== undefined) r.v = info.variant;
    if (grade === 'intro') { if (!r.intro) r.intro = today; r.due = today; r.retry = true; }
    else if (info.free) { if (grade === 'good') r.ok++; }
    else if (grade === 'good') {
      r.ok++;
      if (!r.intro) r.intro = today;
      if (r.retry) { r.retry = false; r.box = Math.max(1, r.box); r.due = addDays(today, INTERVALS[r.box]); }
      else if (r.due <= today) { r.box = Math.min(INTERVALS.length - 1, r.box + 1); r.due = addDays(today, INTERVALS[r.box]); }
    }
    else if (grade === 'hard') { r.box = Math.max(1, r.box); r.due = addDays(today, 1); r.retry = false; }
    else if (grade === 'again') { r.miss++; r.box = Math.max(1, r.box - 1); r.due = today; r.retry = true; }
    if (grade === 'good' && info.ms && (r.best === null || info.ms < r.best)) r.best = info.ms;
    this.save(true);
    return r;
  };

  // 「もう知ってる」：今日の確認を飛ばし、数日後の復習（ヒントなし）で本当に覚えているか確かめる
  Store.prototype.markKnown = function (id) {
    var today = this.today(), st = this.state, r = st.items[id];
    if (!r) r = st.items[id] = { box: 0, due: today, seen: 0, ok: 0, miss: 0, best: null, intro: null, last: null, retry: false, v: -1 };
    if (!r.intro) r.intro = today;
    r.box = Math.max(r.box, 2); r.due = addDays(today, INTERVALS[r.box]); r.retry = false; r.last = today;
    this.save(true);
    return r;
  };

  // ----- 今日の出題 -----
  Store.prototype.available = function (it, lock) {
    if (it.needsLock && !lock) return false;
    var self = this;
    if (it.requires && !it.requires.every(function (q) { return self.box(q) >= 2; })) return false;
    return true;
  };
  Store.prototype.due = function (lock) {
    var today = this.today(), self = this;
    return this.catalog.filter(function (it) { var r = self.rec(it.id); return r && r.intro && r.due <= today && (!it.needsLock || lock); })
      .sort(function (a, b) { var ra = self.rec(a.id), rb = self.rec(b.id); return ra.due < rb.due ? -1 : ra.due > rb.due ? 1 : ra.box - rb.box || a.order - b.order; });
  };
  Store.prototype.nextNew = function (n, lock) {
    var self = this, out = [];
    for (var i = 0; i < this.catalog.length && out.length < n; i++) { var it = this.catalog[i]; if (!self.introduced(it.id) && self.available(it, lock)) out.push(it); }
    return out;
  };
  Store.prototype.weakest = function (n, lock, exclude) {
    var self = this;
    return this.catalog.filter(function (it) { return self.introduced(it.id) && (!it.needsLock || lock) && (!exclude || exclude.indexOf(it.id) < 0); })
      .sort(function (a, b) { var ra = self.rec(a.id), rb = self.rec(b.id); return ra.box - rb.box || (ra.last < rb.last ? -1 : ra.last > rb.last ? 1 : 0) || a.order - b.order; }).slice(0, n);
  };

  // ----- 期限とペース -----
  Store.prototype.countIntroduced = function () { var self = this; return this.catalog.filter(function (it) { return self.introduced(it.id); }).length; };
  // 期限を決める（決めた日・その時点の着手数を基準に、ペースを引き直す）
  Store.prototype.setDeadline = function (d) {
    var st = this.state.settings, self = this, cur = this.app;
    st.deadline = d || null;
    Object.keys(this.catalogs).forEach(function (a) { self.app = a; self.catalog = self.catalogs[a]; self.setBase(d ? { day: self.today(), intro: self.countIntroduced() } : null); });
    this.app = cur; this.catalog = this.catalogs[cur];
    this.save(true);
  };
  Store.prototype.pace = function () {
    var st = this.state, today = this.today(), total = this.catalog.length, self = this;
    var intro = this.countIntroduced();
    var mastered = this.catalog.filter(function (it) { return self.mastered(it.id); }).length;
    var introToday = this.catalog.filter(function (it) { var r = self.rec(it.id); return r && r.intro === today; }).length;
    var o = { total: total, introduced: intro, mastered: mastered, remainingNew: total - intro, introToday: introToday, deadline: st.settings.deadline, daysLeft: null, perDay: MIN_NEW, ahead: null, expected: null, late: false };
    if (st.settings.deadline) {
      var base = this.base() || { day: st.settings.started, intro: 0 };
      o.daysLeft = diffDays(today, st.settings.deadline);
      var span = Math.max(1, diffDays(base.day, st.settings.deadline) - BUFFER_DAYS);
      var elapsed = Math.max(0, diffDays(base.day, today));
      o.expected = Math.min(total, Math.round(base.intro + (total - base.intro) * Math.min(1, elapsed / span)));
      o.ahead = intro - o.expected;
      var left = Math.max(1, o.daysLeft - BUFFER_DAYS + 1);
      o.perDay = Math.max(MIN_NEW, Math.min(8, Math.ceil((total - intro + introToday) / left)));
      o.late = o.daysLeft < 0;
    }
    o.newToday = Math.max(0, Math.min(o.remainingNew, o.perDay + (this.bonus[this.app] || 0) - introToday));
    return o;
  };

  // ----- 記録 -----
  Store.prototype.logMission = function (grade, savedSec, xp) {
    var st = this.state.stats, today = this.today(), d = st.days[today] || (st.days[today] = { missions: 0, perfect: 0, intro: 0, xp: 0 });
    d.missions++; if (grade === 'good') d.perfect++; if (grade === 'intro') d.intro++; d.xp += xp;
    st.xp += xp; st.savedSec += Math.max(0, savedSec || 0);
    if (st.lastDay !== today) { st.streak = st.lastDay === addDays(today, -1) ? st.streak + 1 : 1; st.lastDay = today; }
    this.save(true);
  };
  Store.prototype.logAttack = function (course, ms) {
    var ta = this.state.stats.attack || (this.state.stats.attack = {}), prev = ta[course] ? ta[course].best : null, isBest = prev === null || ms < prev;
    if (isBest) ta[course] = { best: Math.round(ms), day: this.today() };
    this.save(true);
    return { isBest: isBest, prev: prev };
  };
  Store.prototype.attackBest = function (course) { var ta = this.state.stats.attack || {}; return ta[course] ? ta[course].best : null; };
  Store.prototype.logTest = function (score, n, ms) {
    var t = this.state.stats.tests || (this.state.stats.tests = []);
    t.push({ day: this.today(), score: score, n: n, ms: Math.round(ms) }); if (t.length > 30) t.shift();
    this.save(true);
  };
  Store.prototype.logSession = function () { this.state.stats.sessions++; this.save(true); };
  Store.prototype.streak = function () { var st = this.state.stats, today = this.today(); return (st.lastDay === today || st.lastDay === addDays(today, -1)) ? st.streak : 0; };
  Store.prototype.rank = function () {
    var xp = this.state.stats.xp, i = 0;
    while (i + 1 < RANKS.length && xp >= RANKS[i + 1].xp) i++;
    var next = RANKS[i + 1] || null;
    return { index: i, name: RANKS[i].name, xp: xp, next: next, progress: next ? (xp - RANKS[i].xp) / (next.xp - RANKS[i].xp) : 1 };
  };

  root.STORE = { Store: Store, INTERVALS: INTERVALS, MASTER_BOX: MASTER_BOX, RANKS: RANKS, ymd: ymd, addDays: addDays, diffDays: diffDays, KEY: KEY, DEVICE_KEYS: DEVICE_KEYS, mergeStates: mergeStates, valid: valid };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.STORE;
})(typeof window !== 'undefined' ? window : globalThis);
