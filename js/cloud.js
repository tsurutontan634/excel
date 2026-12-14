/* cloud.js — 進捗をアカウント側にも保存する。Claude のページとして開いたときだけ働き、使えないときは何もしない
   （そのときは store.js がこのブラウザの中に保存するだけ）。
   決まりごと：
   ・アカウント側の「確定した内容」を 1 回読めるまでは、何も書かない（空の手元で上書きしないため）
   ・書くのは進捗が変わったときだけ。続けて変わるときはまとめて 1 回。1 度に 1 つずつ
   ・手元の syncAt（どの版をもとにしているか）とアカウント側の savedAt を比べて、送る／入れ替える／まとめる を決める */
(function (root) {
  'use strict';
  var DEBOUNCE = 2500, MAX_WAIT = 30000, LOAD_WAIT = 10000, RETRY = [4000, 15000, 60000], DOC = 'progress';
  var FATAL = { invalid_argument: 1, quota_exceeded: 1, revoked: 1, not_granted: 1, capability_disabled: 1, capability_removed: 1, transform_error: 1 };
  var LABEL = { off: 'このブラウザに保存', checking: 'アカウントを確認中…', synced: 'アカウントに保存済み', saving: 'アカウントに保存中…', waiting: 'アカウント未接続（このブラウザに保存中）', stopped: 'アカウント保存は停止中（このブラウザに保存中）' };

  function Cloud(store, opts) {
    opts = opts || {};
    this.store = store;
    this.claude = opts.claude !== undefined ? opts.claude : root.claude;
    this.busy = opts.busy || function () { return false; };        // 練習の途中か（途中は進捗を入れ替えない）
    this.onChange = opts.onChange || function () {};               // 状態の表示を更新してもらう
    this.onAdopt = opts.onAdopt || function () {};                 // 進捗を入れ替えた・まとめた（画面を描き直してもらう）
    this.now = opts.now || function () { return Date.now(); };
    this.setT = opts.setTimeout || function (f, ms) { return root.setTimeout(f, ms); };
    this.clearT = opts.clearTimeout || function (t) { root.clearTimeout(t); };
    this.status = 'off'; this.reason = '';
    this.ready = false;        // アカウント側の確定した内容を読めたか
    this.ref = null; this.unsub = null;
    this.remote = null;        // 最後に確定で読めた（か、自分で書いた）内容 { savedAt, json }。なければ null
    this.pending = false;      // 練習中に届いた変更。練習が終わったら突き合わせる
    this.writing = false; this.writingAt = 0; this.lastSync = null;
    this.replaced = {};        // 自分の書き込みで置き換えた版。遅れて届いても使わない
    this.crossed = null;       // 自分が書いている最中に届いた、ほかの端末の版。書き終えたらまとめる
    this.mustMerge = false;    // 次の突き合わせは、入れ替えではなく必ずまとめる（同時に書いたときに、どちらの進捗も落とさない）
    this.timer = null; this.firstDirty = 0; this.loadTimer = null; this.tries = 0; this.resubs = 0;
  }
  Cloud.LABEL = LABEL;
  Cloud.prototype.label = function () { return LABEL[this.status] || ''; };
  Cloud.prototype.set = function (status, reason) {
    if (this.status === status && this.reason === (reason || '')) return;
    this.status = status; this.reason = reason || '';
    try { this.onChange(status); } catch (e) { /* 表示の更新で保存を止めない */ }
  };
  Cloud.prototype.stop = function (status, reason) {
    this.clearT(this.timer); this.clearT(this.loadTimer);
    if (this.unsub) { try { this.unsub(); } catch (e) { /* もう止まっている */ } this.unsub = null; }
    this.ref = status === 'off' || status === 'stopped' ? null : this.ref;
    this.set(status, reason);
  };

  Cloud.prototype.start = function () {
    var self = this, c = this.claude;
    if (!c || typeof c.use !== 'function') { this.set('off'); return Promise.resolve(false); }
    this.set('checking');
    this.loadTimer = this.setT(function () { if (!self.ready && self.status === 'checking') self.set('waiting'); }, LOAD_WAIT);
    return Promise.all([c.use('db'), c.use('user')]).then(function (r) {
      var db = r[0], user = r[1];
      if (!db || !user) { self.stop('off'); return false; }
      return Promise.resolve(user.id()).then(function (uid) {
        if (!uid) { self.stop('off'); return false; }
        self.ref = db.doc('data/users/' + uid + '/' + DOC);
        self.listen();
        return true;
      });
    }).catch(function () { self.stop('off'); return false; });
  };
  Cloud.prototype.listen = function () {
    var self = this;
    this.unsub = this.ref.onSnapshot(function (snap) { self.onSnap(snap); }, function (e) { self.onListenError(e); });
  };
  function parseDoc(d) {
    if (!d || d.v !== 1 || typeof d.json !== 'string' || typeof d.savedAt !== 'number') return { bad: true };
    return { savedAt: d.savedAt, json: d.json };
  }
  Cloud.prototype.onSnap = function (snap) {
    var md = (snap && snap.metadata) || {};
    if (md.fromCache || md.hasPendingWrites) return;               // 前回の控えや、自分の書きかけは使わない。確定した内容だけ
    var r = snap.exists ? parseDoc(snap.data()) : null;
    if (r && !r.bad && this.replaced[r.savedAt]) return;           // 自分がもう置き換えた版（遅れて届いた知らせ）
    this.clearT(this.loadTimer);
    this.ready = true; this.resubs = 0;
    if (this.writing) {                                            // 書き終えてから扱う。いま置き換えようとしている版・自分の書いた版は、ほかの端末の変更ではない
      if (r && !r.bad && r.savedAt !== this.writingAt && !(this.remote && !this.remote.bad && r.savedAt === this.remote.savedAt)) this.crossed = r;
      return;
    }
    this.remote = r;
    this.reconcile();
  };
  Cloud.prototype.onListenError = function (e) {
    var self = this, code = e && e.code;
    this.unsub = null;
    if (!FATAL[code] && this.resubs < 3 && this.ref) { this.resubs++; this.set(this.ready ? this.status : 'waiting'); this.setT(function () { if (self.ref && !self.unsub) self.listen(); }, 5000 * this.resubs); return; }
    this.stop('stopped', code || 'unavailable');
  };

  // 手元とアカウント側を突き合わせる
  Cloud.prototype.reconcile = function () {
    var st = this.store, L = st.state, R = this.remote, RS = null;
    if (!this.ready || this.writing || !this.ref) return;          // 書き込みの途中なら、終わってから見直す
    if (R && !R.bad) { try { RS = JSON.parse(R.json); } catch (e) { RS = null; } if (!STORE_valid(RS)) { R = this.remote = { bad: true }; RS = null; } }
    if (!R || R.bad) {                                             // アカウント側にまだ何もない（か、読めない中身）：手元に進捗があれば送る
      this.pending = false;
      if (this.worth()) this.schedule(0); else this.set('synced');
      return;
    }
    if (R.savedAt === L.syncAt) {                                  // 手元は、いまのアカウント側の版をもとにしている
      this.pending = false;
      if ((L.savedAt || 0) > R.savedAt) this.schedule(); else { this.lastSync = this.lastSync || this.now(); this.set('synced'); }
      return;
    }
    // ここから先は、アカウント側が手元の知らない版になっている（別の端末で進めた／この端末で初めて同期する）
    if (!st.hasProgress() && L.resetAt && L.resetAt > R.savedAt) { st.markSynced(R.savedAt); this.pending = false; this.schedule(0); return; }   // 手元で「最初からやり直す」をしたあと
    if (this.busy()) { this.pending = true; return; }               // 練習中は入れ替えない
    this.pending = false;
    var localNew = st.hasProgress() && ((L.progAt || 0) > (L.syncAt || 0) || this.mustMerge);   // 手元に、相手の知らない進捗がある
    this.mustMerge = false;
    try {
      if (!localNew || (RS.resetAt && RS.resetAt > (L.progAt || 0))) {
        st.adopt(RS, R.savedAt); this.lastSync = this.now();
        this.announce('adopt');
        if ((st.state.savedAt || 0) > R.savedAt) this.schedule(); else this.set('synced');
      } else {
        st.mergeWith(RS, R.savedAt);
        this.announce('merge');
        this.schedule(0);
      }
    } catch (e) { this.stop('stopped', 'data'); }
  };
  // 送る価値のある中身か：進捗がある／最初の設定を済ませた／「最初からやり直す」をした（まっさらな端末の空の状態は送らない）
  Cloud.prototype.worth = function () { var L = this.store.state; return this.store.hasProgress() || !!L.resetAt || !!(L.settings && L.settings.onboarded); };
  function STORE_valid(st) { return !!st && st.v === 1 && !!st.items && typeof st.items === 'object' && !!st.settings && typeof st.settings === 'object'; }
  Cloud.prototype.announce = function (how) { try { this.onAdopt(how); } catch (e) { /* 描き直しの失敗で保存を止めない */ } };

  // store.js が保存するたびに呼ばれる
  // 練習中はこまめに書かず、長くても MAX_WAIT に 1 回。練習が終わったとき（poke）にまとめて書く
  Cloud.prototype.changed = function () {
    if (!this.ref || !this.ready || this.pending || this.status === 'stopped' || this.status === 'off') return;
    if (!this.firstDirty) this.firstDirty = this.now();
    this.schedule(this.busy() ? Math.max(0, this.firstDirty + MAX_WAIT - this.now()) : undefined);
  };
  Cloud.prototype.schedule = function (ms) {
    var self = this;
    if (!this.ref) return;
    this.clearT(this.timer);
    if (!this.firstDirty) this.firstDirty = this.now();
    var wait = ms !== undefined ? ms : Math.max(0, Math.min(DEBOUNCE, this.firstDirty + MAX_WAIT - this.now()));
    this.timer = this.setT(function () { self.timer = null; self.write(); }, wait);
  };
  Cloud.prototype.write = function () {
    var self = this, st = this.store, L = st.state;
    if (!this.ref || !this.ready || this.pending || this.writing) return;
    if (this.remote && !this.remote.bad && this.remote.savedAt !== L.syncAt) { this.reconcile(); return; }   // もとにした版が違う。先に突き合わせる
    if ((!this.remote || this.remote.bad) && !this.worth()) { this.firstDirty = 0; this.set('synced'); return; }   // まっさらな端末の空の状態は送らない
    var at = L.savedAt || this.now(), json = st.snapshot();
    if (this.remote && !this.remote.bad && this.remote.savedAt >= at) { this.firstDirty = 0; this.set('synced'); return; }   // 送るものがない
    var prev = this.remote && !this.remote.bad ? this.remote.savedAt : null;
    this.writing = true; this.writingAt = at; this.firstDirty = 0; this.set('saving');
    this.ref.set({ v: 1, savedAt: at, json: json }).then(function () {
      self.writing = false; self.tries = 0; self.lastSync = self.now();
      if (prev !== null) self.replaced[prev] = 1;
      self.remote = { savedAt: at, json: json };
      st.markSynced(at);
      if (self.crossed) { self.remote = self.crossed; self.crossed = null; self.mustMerge = true; self.reconcile(); return; }   // 書いている間に、ほかの端末も書いていた：まとめ直す
      if ((st.state.savedAt || 0) > at) { self.set('saving'); self.schedule(); } else self.set('synced');
    }, function (e) {
      self.writing = false;
      if (self.crossed) { self.remote = self.crossed; self.crossed = null; }
      var code = e && e.code;
      if (FATAL[code]) { self.stop('stopped', code); return; }
      self.set('waiting', code || 'unavailable');                   // 一時的な失敗：間をあけてもう一度。だめなら次に進捗が変わったときに送る
      if (self.tries < RETRY.length) self.schedule(RETRY[self.tries++] + Math.floor(Math.random() * 1500));
    });
  };
  // 練習が終わった・ホームに戻った：保留していた突き合わせや、送り損ねた分をここで片付ける
  Cloud.prototype.poke = function () {
    if (!this.ref || !this.ready || this.writing) return;
    if (this.pending) { this.reconcile(); return; }
    var L = this.store.state;
    if (this.timer || ((L.savedAt || 0) > (L.syncAt || 0) && this.worth())) { this.tries = 0; this.schedule(0); }
  };
  // ページを閉じる・隠す直前：待たせている書き込みをすぐ出す
  Cloud.prototype.flush = function () { if (this.timer && !this.writing) { this.clearT(this.timer); this.timer = null; this.write(); } };

  root.CLOUD = { Cloud: Cloud, LABEL: LABEL, DEBOUNCE: DEBOUNCE, MAX_WAIT: MAX_WAIT, LOAD_WAIT: LOAD_WAIT };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.CLOUD;
})(typeof window !== 'undefined' ? window : globalThis);
