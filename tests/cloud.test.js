// アカウント側の保存（cloud.js）の検算。ページが使う保存先を、説明書どおりのふるまいで真似て確かめる。 node tests/cloud.test.js
//  ・確定した内容（fromCache でも書きかけでもない知らせ）を読むまでは書かない
//  ・書くのは 1 度に 1 つ。続けて変わるときはまとめて 1 回
//  ・別の端末の進捗は、入れ替えるか、技ごとに進んでいるほうを残してまとめる
const STORE = require('../js/store.js');
const CLOUD = require('../js/cloud.js');
let pass = 0, fail = 0;
function ok(c, msg) { if (c) pass++; else { fail++; console.log('FAIL', msg); } }
const tick = () => new Promise(r => setImmediate(r));
const settle = async () => { for (let i = 0; i < 6; i++) await tick(); };

const CATALOG = { excel: ['a', 'b', 'c', 'd', 'e'].map((id, i) => ({ id, order: i, level: 1 })), ppt: ['p.a', 'p.b'].map((id, i) => ({ id, order: i, level: 1 })) };

// ---- 真似た保存先（アカウントごとに 1 つ。端末はそれぞれ別の「ページ」として同じ保存先につながる） ----
function Server() { this.docs = {}; this.pages = []; this.sets = 0; }
function Page(server, o) {
  o = o || {};
  this.server = server; this.uid = o.uid === undefined ? 'u1' : o.uid; this.listeners = []; this.holdWrites = false; this.held = []; this.failNext = []; this.paths = [];
  this.hasDb = o.db !== false; this.cacheFirst = !!o.cacheFirst; this.silent = !!o.silent;
  server.pages.push(this);
}
Page.prototype.claude = function () {
  const page = this;
  const db = {
    doc(path) {
      page.paths.push(path);
      if (path.split('/').length % 2) throw new TypeError('odd path');
      return {
        path,
        get() { const d = page.server.docs[path]; return Promise.resolve(snapOf(d, false, false)); },
        set(data) {
          if (page.failNext.length) { const code = page.failNext.shift(); return Promise.reject({ code, message: code }); }
          if (!data || typeof data !== 'object' || Array.isArray(data) || JSON.stringify(data).length > 256 * 1024) return Promise.reject({ code: 'invalid_argument', message: 'body' });
          page.emit(path, snapOf(data, false, true));                       // 自分の書きかけは、すぐ自分に見える
          return new Promise(res => {
            const land = () => { page.server.sets++; page.server.docs[path] = JSON.parse(JSON.stringify(data)); page.server.pages.forEach(p => p.emit(path, snapOf(page.server.docs[path], false, false))); res(); };
            if (page.holdWrites) page.held.push(land); else setImmediate(land);
          });
        },
        onSnapshot(next, error) {
          const l = { path, next, error, on: true };
          page.listeners.push(l);
          if (page.cacheFirst) setImmediate(() => l.on && next(snapOf(undefined, true, false)));   // 前回の控え（未確定）
          if (!page.silent) setImmediate(() => l.on && next(snapOf(page.server.docs[path], false, false)));
          return () => { l.on = false; };
        }
      };
    }
  };
  const user = { id: () => Promise.resolve(page.uid) };
  return { use: name => Promise.resolve(name === 'db' ? (page.hasDb ? db : null) : name === 'user' ? user : null) };
};
Page.prototype.emit = function (path, snap) { this.listeners.forEach(l => { if (l.on && l.path === path) l.next(snap); }); };
Page.prototype.deliver = function () { this.listeners.forEach(l => l.on && l.next(snapOf(this.server.docs[l.path], false, false))); };
Page.prototype.release = function () { const h = this.held; this.held = []; h.forEach(f => f()); };
Page.prototype.breakListener = function (code) { this.listeners.forEach(l => { if (l.on) { l.on = false; l.error({ code, message: code }); } }); };
function snapOf(d, fromCache, pending) { const body = d === undefined ? undefined : Object.freeze(JSON.parse(JSON.stringify(d))); return { id: 'progress', exists: body !== undefined, data: () => body, metadata: { fromCache, hasPendingWrites: pending } }; }
Server.prototype.state = function () { const d = this.docs['data/users/u1/progress']; return d ? JSON.parse(d.json) : null; };

// ---- 端末 1 台ぶん（このブラウザの保存・時計・タイマーを持つ） ----
function Device(server, o) {
  o = o || {};
  const self = this;
  this.t = o.t || 1700000000000; this.timers = []; this.mem = o.mem || {}; this.busy = false; this.adopts = []; this.statuses = [];
  this.storage = { getItem: k => (k in self.mem ? self.mem[k] : null), setItem: (k, v) => { self.mem[k] = String(v); }, removeItem: k => { delete self.mem[k]; } };
  this.store = new STORE.Store(CATALOG, { storage: this.storage, now: () => new Date(self.t) });
  this.page = o.page === null ? null : new Page(server, o.pageOpts);
  this.cloud = new CLOUD.Cloud(this.store, {
    claude: o.claude !== undefined ? o.claude : (this.page ? this.page.claude() : undefined),
    busy: () => self.busy, onChange: s => self.statuses.push(s), onAdopt: how => self.adopts.push(how), now: () => self.t,
    setTimeout: (f, ms) => { const id = { f, at: self.t + ms }; self.timers.push(id); return id; }, clearTimeout: id => { self.timers = self.timers.filter(x => x !== id); }
  });
  this.store.onSave = () => self.cloud.changed();
}
Device.prototype.start = async function () { this.cloud.start(); await settle(); return this; };
Device.prototype.advance = async function (ms) {                     // 時計を進めて、時間の来たタイマーを順に動かす
  const end = this.t + ms;
  for (;;) { const due = this.timers.filter(x => x.at <= end).sort((a, b) => a.at - b.at)[0]; if (!due) break; this.timers = this.timers.filter(x => x !== due); this.t = Math.max(this.t, due.at); due.f(); await settle(); }
  this.t = end; await settle();
};
Device.prototype.learn = function (id, n) { this.t += 1000; this.store.grade(id, 'intro', {}); for (let i = 0; i < (n || 0); i++) this.store.grade(id, 'good', { ms: 2000 }); this.store.logMission('good', 3, 10); };
const items = st => Object.keys((st || {}).items || {}).sort().join(',');

(async () => {
  // 1) Claude のページでないとき・保存先が使えないときは、何もしない
  { const d = await new Device(new Server(), { page: null, claude: undefined }).start(); d.learn('a');
    ok(d.cloud.status === 'off' && d.timers.length === 0 && JSON.parse(d.mem[STORE.KEY]).items.a, 'ページの外では働かず、このブラウザの中にだけ保存する'); }
  { const sv = new Server(), d = await new Device(sv, { pageOpts: { db: false } }).start(); d.learn('a'); await d.advance(60000);
    ok(d.cloud.status === 'off' && sv.sets === 0, '保存先が使えないとき（null）は何も書かない'); }
  { const sv = new Server(), d = await new Device(sv, { pageOpts: { uid: null } }).start(); d.learn('a'); await d.advance(60000);
    ok(d.cloud.status === 'off' && sv.sets === 0, '利用者の id が取れないときは何も書かない'); }

  // 2) はじめての同期：手元に進捗があり、アカウント側が空 → 手元を送る
  { const sv = new Server(), d = new Device(sv); d.learn('a', 1); d.learn('b');
    await d.start(); await d.advance(0);
    const doc = sv.docs['data/users/u1/progress'];
    ok(d.page.paths[0] === 'data/users/u1/progress', '保存先は、その人だけが読める場所（data/users/<id>/progress）');
    ok(sv.sets === 1 && doc && doc.v === 1 && typeof doc.savedAt === 'number' && typeof doc.json === 'string' && Object.keys(doc).sort().join() === 'json,savedAt,v', '送る中身は { v, savedAt, json } だけ');
    ok(items(sv.state()) === 'a,b' && sv.state().syncAt === undefined, '手元の進捗がそのまま入る（同期の覚え書きは入れない）');
    ok(d.cloud.status === 'synced' && d.store.state.syncAt === doc.savedAt && JSON.parse(d.mem[STORE.KEY]).syncAt === doc.savedAt, '送り終えると「保存済み」になり、どの版まで送ったかを覚える');
    // 3) 何も変えていなければ、開き直しても書かない
    const d2 = await new Device(sv, { mem: d.mem, t: d.t + 5000 }).start(); await d2.advance(60000);
    ok(sv.sets === 1 && d2.cloud.status === 'synced' && d2.adopts.length === 0, '変更がなければ、開き直しても書かないし入れ替えもしない');
    // 4) 続けて進んでも、まとめて 1 回だけ書く
    d2.learn('c'); d2.learn('d'); d2.store.grade('c', 'good', { ms: 1500 });
    ok(sv.sets === 1 && d2.timers.length === 1, '進捗が変わってもすぐには書かず、少し待つ');
    await d2.advance(CLOUD.DEBOUNCE + 10);
    ok(sv.sets === 2 && items(sv.state()) === 'a,b,c,d' && d2.cloud.status === 'synced', '続けて変わった分は 1 回の書き込みにまとまる');
    // 設定だけの変更も送る（進捗の時刻は動かさない）
    const prog = d2.store.state.progAt; d2.t += 1000; d2.store.state.settings.minutes = 10; d2.store.save(); await d2.advance(CLOUD.DEBOUNCE + 10);
    ok(sv.sets === 3 && sv.state().settings.minutes === 10 && d2.store.state.progAt === prog, '設定だけの変更も保存される'); }

  // 5) 確定した内容を読むまでは書かない（前回の控えや、応答がない間）
  { const sv = new Server(); sv.docs['data/users/u1/progress'] = undefined; delete sv.docs['data/users/u1/progress'];
    const d = new Device(sv, { pageOpts: { cacheFirst: true, silent: true } }); d.learn('a');
    await d.start(); d.learn('b'); await d.advance(CLOUD.MAX_WAIT);
    ok(sv.sets === 0 && d.cloud.ready === false, '控え（fromCache）しか届いていない間は、手元に進捗があっても書かない');
    ok(d.cloud.status === 'waiting', '10 秒たっても確認できなければ「未接続」と表示する');
    d.page.deliver(); await settle(); await d.advance(0);
    ok(sv.sets === 1 && d.cloud.status === 'synced' && items(sv.state()) === 'a,b', '確定した内容が届いたら、そこで初めて送る'); }

  // 6) 新しい端末：手元が空で、アカウント側に進捗がある → アカウント側を読み込む（上書きしない）
  { const sv = new Server(), a = new Device(sv); a.store.state.settings.onboarded = true; a.store.state.settings.layout = 'us'; a.store.setDeadline('2027-03-01'); a.learn('a', 2); a.learn('b');
    await a.start(); await a.advance(0);
    const b = new Device(sv, { t: a.t + 86400000 });
    ok(!b.store.hasProgress() && !b.store.state.settings.onboarded, '（前提）新しい端末は空');
    await b.start(); await b.advance(60000);
    ok(sv.sets === 1 && items(b.store.state) === 'a,b' && b.store.box('a') === a.store.box('a') && b.store.state.stats.xp === a.store.state.stats.xp, '新しい端末は、アカウント側の進捗を読み込む');
    ok(b.store.state.settings.onboarded && b.store.state.settings.deadline === '2027-03-01' && b.store.state.settings.layout === 'us', 'はじめての端末は、設定もアカウント側のものになる');
    ok(b.adopts.join() === 'adopt' && b.cloud.status === 'synced' && b.store.state.syncAt === sv.docs['data/users/u1/progress'].savedAt, '読み込んだことを画面に知らせ、同じ版として覚える');
    // 7) 端末ごとの設定は手元のものを保つ
    const c = new Device(sv, { t: a.t + 2 * 86400000 }); c.store.state.settings.onboarded = true; c.store.state.settings.layout = 'jis'; c.store.state.settings.kbdModel = 'laptop'; c.store.state.settings.sound = false; c.store.save();
    await c.start(); await c.advance(60000);
    ok(items(c.store.state) === 'a,b' && c.store.state.settings.layout === 'jis' && c.store.state.settings.kbdModel === 'laptop' && c.store.state.settings.sound === false && c.store.state.settings.deadline === '2027-03-01', '設定済みの端末では、配列・キーボードの型・音は手元のまま、進捗と期限はアカウント側');
    // 8) b で進める → a を開き直すと、a は b の進捗に入れ替わる（a に未送信の進捗はない）
    const closed = JSON.parse(JSON.stringify(a.mem));                    // a はここで閉じたものとする（このブラウザの中身はこの時点のまま）
    b.learn('c'); b.store.grade('a', 'good', { ms: 900 }); await b.advance(CLOUD.DEBOUNCE + 10);
    const a2 = await new Device(sv, { mem: closed, t: b.t + 3600000 }).start(); await a2.advance(60000);
    ok(items(a2.store.state) === 'a,b,c' && a2.adopts.join() === 'adopt' && a2.store.rec('a').best === 900, '別の端末で進めた分は、開き直したときに反映される');
    ok(JSON.parse(a2.mem[STORE.KEY + ':backup']).state.items.a && !JSON.parse(a2.mem[STORE.KEY + ':backup']).state.items.c, '入れ替える前の手元の進捗は、控えとして残る'); }

  // 9) 開いたままの画面にも、別の端末の変更が届く。練習中は入れ替えず、終わってから
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: a.t + 1000 }).start();
    b.learn('b'); await b.advance(CLOUD.DEBOUNCE + 10);
    ok(items(a.store.state) === 'a,b' && a.adopts.join() === 'adopt', '開いたままの端末にも、別の端末の進捗が届く');
    a.busy = true; b.learn('c'); await b.advance(CLOUD.DEBOUNCE + 10);
    ok(items(a.store.state) === 'a,b' && a.cloud.pending === true, '練習中は進捗を入れ替えない');
    const before = sv.sets; a.learn('d'); await a.advance(CLOUD.MAX_WAIT + 10);
    ok(sv.sets === before, '突き合わせが済むまでは、練習中の進捗も送らない（相手の進捗を上書きしない）');
    a.busy = false; a.cloud.poke(); await a.advance(0);
    ok(items(a.store.state) === 'a,b,c,d' && a.adopts.join() === 'adopt,merge' && items(sv.state()) === 'a,b,c,d', '練習が終わったら、両方の進捗を 1 つにまとめて保存する');
    ok(items(b.store.state) === 'a,b,c,d', 'まとめた結果は、もう一方の端末にも届く'); }

  // 10) 両方に相手の知らない進捗があるとき：技ごとに進んでいるほうを残す
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: a.t + 1000 }).start();
    // a はつながらないまま進める（b と同じ版をもとにしている）
    const off = new Device(sv, { mem: JSON.parse(JSON.stringify(a.mem)), t: a.t + 2000, page: null, claude: undefined });
    off.learn('b', 3); off.store.grade('a', 'good', { ms: 800 }); off.store.logAttack('mix', 50000); off.store.logTest(80, 10, 60000);
    b.t += 500000; b.learn('c'); b.store.grade('a', 'again', {}); b.store.logAttack('mix', 42000); b.store.logAttack('ppt:mix', 70000); b.store.logTest(90, 10, 50000); await b.advance(CLOUD.DEBOUNCE + 10);
    const xa = off.store.state.stats.xp, xb = b.store.state.stats.xp;
    const a2 = await new Device(sv, { mem: off.mem, t: b.t + 1000 }).start(); await a2.advance(0);
    const m = a2.store.state;
    ok(a2.adopts.join() === 'merge' && items(m) === 'a,b,c', 'どちらの技も残る（まとめる）');
    ok(m.items.b.box === off.store.state.items.b.box && m.items.c.intro, '片方にしかない技は、その記録のまま入る');
    ok(m.items.a.seen === Math.max(off.store.state.items.a.seen, b.store.state.items.a.seen), '同じ技は、進んでいるほうの記録を残す');
    ok(m.stats.xp === Math.max(xa, xb) && m.stats.attack.mix.best === 42000 && m.stats.attack['ppt:mix'].best === 70000 && m.stats.tests.length === 2, 'XP は大きいほう、タイムは速いほう、テストの記録は両方');
    ok(items(sv.state()) === 'a,b,c' && a2.cloud.status === 'synced' && a2.store.state.syncAt === sv.docs['data/users/u1/progress'].savedAt, 'まとめた結果をアカウントに保存する');
    ok(items(JSON.parse(a2.mem[STORE.KEY + ':backup']).state) === 'a,b', 'まとめる前の手元の進捗は、控えとして残る'); }

  // 11) 最初からやり直す：アカウント側も消え、別の端末にも伝わる
  { const sv = new Server(), a = new Device(sv); a.learn('a'); a.learn('b'); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: a.t + 1000 }).start();
    a.t += 5000; a.store.reset(); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(items(sv.state()) === '' && typeof sv.state().resetAt === 'number', '「最初からやり直す」は、アカウント側にも空の状態として保存される');
    ok(items(b.store.state) === '' && items(JSON.parse(b.mem[STORE.KEY + ':backup']).state) === 'a,b', '別の端末も空になる（手元には控えが残る）');
    const a2 = await new Device(sv, { mem: a.mem, t: a.t + 1000 }).start(); await a2.advance(60000);
    ok(items(a2.store.state) === '' && a2.adopts.length === 0, 'やり直した端末を開き直しても、消した進捗は戻ってこない');
    // やり直しのあとに別の端末で進めた分は残る
    const c = new Device(sv, { t: a.t + 9000 }); await c.start(); c.learn('e'); await c.advance(CLOUD.DEBOUNCE + 10);
    ok(items(sv.state()) === 'e', 'やり直したあとの新しい進捗は、ふつうに保存される'); }
  { // つながる前にやり直した場合も、消した進捗が戻らない
    const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: a.t + 1000 }).start(); b.learn('b'); await b.advance(CLOUD.DEBOUNCE + 10);
    const off = new Device(sv, { mem: JSON.parse(JSON.stringify(a.mem)), t: b.t + 5000, page: null, claude: undefined }); off.store.reset();
    const a2 = await new Device(sv, { mem: off.mem, t: off.t + 1000 }).start(); await a2.advance(60000);
    ok(items(a2.store.state) === '' && items(sv.state()) === '', 'つながっていない間にやり直しても、あとでアカウント側が空になる'); }

  // 12) 読み込み（書き出したデータ）は置き換え
  { const sv = new Server(), a = new Device(sv); a.learn('a'); const dump = a.store.export(); a.learn('b'); a.learn('c'); await a.start(); await a.advance(0);
    a.t += 1000; a.store.import(dump); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(items(a.store.state) === 'a' && items(sv.state()) === 'a', '読み込んだ内容で、アカウント側も置き換わる'); }

  // 13) 書き込みは 1 度に 1 つ。途中で変わった分は、終わってからもう 1 回
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    a.page.holdWrites = true; a.learn('b'); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(a.page.held.length === 1 && a.cloud.status === 'saving', '書き込み中は「保存中」');
    a.learn('c'); await a.advance(CLOUD.DEBOUNCE + 10); a.learn('d'); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(a.page.held.length === 1 && sv.sets === 1, '前の書き込みが終わるまで、次は出さない');
    a.page.holdWrites = false; a.page.release(); await settle(); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(sv.sets === 3 && items(sv.state()) === 'a,b,c,d' && a.cloud.status === 'synced', '終わってから、たまった分を 1 回で送る'); }

  // 14) 練習中はこまめに書かず、終わったときにまとめて書く
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    a.busy = true;
    for (const id of ['b', 'c', 'd']) { a.learn(id); await a.advance(5000); }
    ok(sv.sets === 1, '練習中は 1 問ごとには書かない');
    a.busy = false; a.cloud.poke(); await a.advance(0);
    ok(sv.sets === 2 && items(sv.state()) === 'a,b,c,d', '練習が終わったらすぐ書く');
    a.busy = true; a.learn('e'); await a.advance(CLOUD.MAX_WAIT + 10);
    ok(sv.sets === 3, '長い練習でも、一定時間ごとには書く');
    a.busy = false; a.t += 1000; a.store.logSession(); a.cloud.flush(); await settle();
    ok(sv.sets === 4, 'ページを閉じる・隠すときは、待たせている分をすぐ書く'); }

  // 15) 失敗したとき
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    a.page.failNext = ['unavailable']; a.learn('b'); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(sv.sets === 1 && a.cloud.status === 'waiting' && JSON.parse(a.mem[STORE.KEY]).items.b, '一時的な失敗：手元には保存済みで、「未接続」と表示');
    await a.advance(6000);
    ok(sv.sets === 2 && items(sv.state()) === 'a,b' && a.cloud.status === 'synced', '間をあけて自動でやり直す');
    a.page.failNext = ['quota_exceeded']; a.learn('c'); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(a.cloud.status === 'stopped' && a.cloud.reason === 'quota_exceeded', '直らない失敗：保存を止めて、そう表示する');
    a.learn('d'); await a.advance(120000);
    ok(sv.sets === 2 && JSON.parse(a.mem[STORE.KEY]).items.d, '止まったあとは書かない（このブラウザの中には保存し続ける）');
    const a2 = await new Device(sv, { mem: a.mem, t: a.t + 1000 }).start(); await a2.advance(CLOUD.DEBOUNCE + 10);
    ok(items(sv.state()) === 'a,b,c,d' && a2.cloud.status === 'synced', '開き直すと、たまっていた分を送る'); }
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    a.page.breakListener('unavailable'); await a.advance(6000);
    ok(a.page.listeners.filter(l => l.on).length === 1 && a.cloud.status === 'synced', '知らせの受け取りが切れたら、つなぎ直す');
    a.page.breakListener('revoked');
    ok(a.cloud.status === 'stopped', '使えなくなったら止める'); }

  // 16) 端末の時計がずれていても、変更は送られる
  { const sv = new Server(), a = new Device(sv, { t: 1800000000000 }); a.learn('a'); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: 1700000000000 }).start();           // b の時計は大きく遅れている
    ok(items(b.store.state) === 'a', '（前提）b は a の進捗を読み込む');
    b.learn('b'); await b.advance(CLOUD.DEBOUNCE + 10);
    ok(items(sv.state()) === 'a,b' && b.cloud.status === 'synced', '時計が遅れている端末の進捗も保存される'); }

  // 17) アカウント側の中身が読めない形のとき
  { const sv = new Server(); sv.docs['data/users/u1/progress'] = { v: 1, savedAt: 5, json: '{broken' };
    const a = new Device(sv); await a.start(); await a.advance(60000);
    ok(sv.sets === 0 && a.cloud.status === 'synced' && !a.store.hasProgress(), '読めない中身は取り込まない');
    a.learn('a'); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(items(sv.state()) === 'a', '手元に進捗ができたら、それで置き換える'); }
  { const sv = new Server(); sv.docs['data/users/u1/progress'] = { hello: 'world' };
    const a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    ok(items(sv.state()) === 'a', '形の違う中身は、手元の進捗で置き換える'); }

  // 18) 同時に書いたとき：どちらの進捗も落とさない
  { const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: a.t + 1000 }).start();
    a.page.holdWrites = true; a.learn('b'); await a.advance(CLOUD.DEBOUNCE + 10);      // a の書き込みが途中のあいだに
    b.learn('c'); await b.advance(CLOUD.DEBOUNCE + 10);                                // b が先に書き終える
    a.page.holdWrites = false; a.page.release(); await settle(); await a.advance(CLOUD.DEBOUNCE + 10); await b.advance(0);
    ok(items(sv.state()) === 'a,b,c' && items(a.store.state) === 'a,b,c' && items(b.store.state) === 'a,b,c', '2 台が同時に書いても、両方の進捗が残る'); }
  { // 自分が置き換えた古い版の知らせが遅れて届いても、巻き戻らない
    const sv = new Server(), a = new Device(sv); a.learn('a'); await a.start(); await a.advance(0);
    const old = JSON.parse(JSON.stringify(sv.docs['data/users/u1/progress']));
    a.learn('b'); await a.advance(CLOUD.DEBOUNCE + 10);
    a.page.emit('data/users/u1/progress', snapOf(old, false, false)); await settle(); await a.advance(60000);
    ok(items(a.store.state) === 'a,b' && items(sv.state()) === 'a,b' && a.adopts.length === 0, '遅れて届いた古い知らせでは巻き戻らない'); }

  // 19) この仕組みより前のデータ（時刻の印なし）
  { const sv = new Server(), legacy = { v: 1, settings: { layout: 'jis', onboarded: true, deadline: null, started: '2026-12-01' }, items: { a: { box: 2, due: '2026-12-20', seen: 4, ok: 3, miss: 0, best: 1500, intro: '2026-12-10', last: '2026-12-12', retry: false, v: 0 } }, stats: { xp: 120, sessions: 3, savedSec: 30, streak: 2, lastDay: '2026-12-12', days: {}, attack: {}, tests: [] } };
    const a = new Device(sv, { mem: { [STORE.KEY]: JSON.stringify(legacy) } });
    ok(a.store.state.progAt > 0 && a.store.state.savedAt === a.store.state.progAt && a.store.state.syncAt === undefined, '前からあるデータには、最後に練習した日から時刻の印を付ける');
    await a.start(); await a.advance(0);
    ok(items(sv.state()) === 'a' && sv.state().stats.xp === 120, '前からあるデータは、最初に開いたときにアカウントへ送られる');
    // 別のブラウザにも前からのデータがあった場合は、まとめる
    const legacy2 = JSON.parse(JSON.stringify(legacy)); legacy2.items = { b: Object.assign({}, legacy.items.a, { box: 1 }) }; legacy2.stats.xp = 60; legacy2.stats.lastDay = '2026-12-05';
    const b = new Device(sv, { mem: { [STORE.KEY]: JSON.stringify(legacy2) }, t: a.t + 1000 }); await b.start(); await b.advance(0);
    ok(b.adopts.join() === 'merge' && items(sv.state()) === 'a,b' && sv.state().stats.xp === 120, '2 つのブラウザに別々の進捗があったときは、1 つにまとまる'); }

  // 20) 大きさ：全部の技を習得して 2 年分の記録があっても、1 つの保存に収まる
  { const sv = new Server(), big = { excel: Array.from({ length: 80 }, (_, i) => ({ id: 'x.item' + i, order: i, level: 1 })), ppt: Array.from({ length: 70 }, (_, i) => ({ id: 'p.item' + i, order: i, level: 1 })) };
    const mem = {}, store = new STORE.Store(big, { storage: { getItem: k => mem[k] || null, setItem: (k, v) => { mem[k] = v; }, removeItem() {} }, now: () => new Date(1700000000000) });
    big.excel.concat(big.ppt).forEach(it => { store.grade(it.id, 'intro', {}); store.grade(it.id, 'good', { ms: 1234 }); });
    for (let i = 0; i < 730; i++) store.state.stats.days[STORE.addDays('2026-01-01', i)] = { missions: 40, perfect: 30, intro: 3, xp: 400 };
    for (let i = 0; i < 40; i++) store.logAttack('course' + i, 60000 + i);
    const size = JSON.stringify({ v: 1, savedAt: 1, json: store.snapshot() }).length;
    ok(size < 128 * 1024, '保存 1 つの大きさは上限（256 KiB）の半分以下：' + Math.round(size / 1024) + ' KiB'); }

  // 21) 同じ技を両方の端末で練習していたとき：あとで練習したほうを残す（箱が下がっていても、それが今の実力）
  { const sv = new Server(), a = new Device(sv); a.learn('a', 4); a.store.state.items.a.box = 4; a.store.save(true); await a.start(); await a.advance(0);
    const b = await new Device(sv, { t: a.t + 1000 }).start();
    const high = a.store.box('a');
    const off = new Device(sv, { mem: JSON.parse(JSON.stringify(a.mem)), t: a.t + 2000, page: null, claude: undefined });
    off.store.grade('a', 'good', { ms: 700 });                                            // 古いほう：速いタイムだけ出している
    b.t += 3 * 86400000; b.store.grade('a', 'again', {}); b.store.grade('a', 'again', {}); b.store.logMission('again', 1, 2); await b.advance(CLOUD.DEBOUNCE + 10);   // 3 日後に間違えて箱が下がった
    const low = b.store.box('a');
    const a2 = await new Device(sv, { mem: off.mem, t: b.t + 1000 }).start(); await a2.advance(0);
    ok(low < high && a2.adopts.join() === 'merge' && a2.store.box('a') === low && a2.store.rec('a').last === b.store.rec('a').last, 'あとで練習したほうの記録（下がった箱）を残す');
    ok(a2.store.rec('a').best === 700 && JSON.parse(sv.docs['data/users/u1/progress'].json).items.a.best === 700, '最速タイムは、どちらの端末で出したものでも残る'); }
  { const r = (o) => Object.assign({ box: 1, due: '2026-12-20', seen: 3, ok: 2, miss: 0, best: null, intro: '2026-12-01', last: '2026-12-10', retry: false, v: 0 }, o);
    const base = { v: 1, settings: {}, stats: {}, progAt: 5 };
    const m = STORE.mergeStates(Object.assign({}, base, { items: { x: r({ last: '2026-12-10', box: 4 }), y: r({ seen: 9, box: 1 }), z: r({ intro: null, box: 0, last: '2026-12-12' }), w: r({ best: 1500 }) } }),
      Object.assign({}, base, { progAt: 9, items: { x: r({ last: '2026-12-12', box: 1 }), y: r({ seen: 4, box: 3 }), z: r({ last: '2026-12-01' }), w: r({ best: null }) } }));
    ok(m.items.x.box === 1 && m.items.y.seen === 9 && m.items.z.intro && m.items.w.best === 1500, 'まとめ方：着手済み → 練習した日が新しい → 回数が多い、の順で決める'); }

  // 22) 時計の進んだ端末が先に保存していても、まとめた結果・読み込んだ結果は必ず送られる
  { const sv = new Server(), a = new Device(sv, { t: 1700000000000 }); a.learn('a'); await a.start(); await a.advance(0);
    const off = new Device(sv, { mem: JSON.parse(JSON.stringify(a.mem)), t: a.t + 1000, page: null, claude: undefined }); off.learn('b');
    const fast = await new Device(sv, { t: 1900000000000 }).start(); fast.learn('c'); await fast.advance(CLOUD.DEBOUNCE + 10);   // 時計が何年も進んだ端末
    const a2 = await new Device(sv, { mem: off.mem, t: off.t + 1000 }).start(); await a2.advance(0);
    ok(a2.adopts.join() === 'merge' && items(sv.state()) === 'a,b,c' && a2.cloud.status === 'synced' && a2.store.state.syncAt === sv.docs['data/users/u1/progress'].savedAt, '時計の進んだ端末の版とまとめても、結果はアカウントに保存される');
    const dump = JSON.stringify({ v: 1, savedAt: 5, progAt: 5, settings: { onboarded: true }, items: {}, stats: { xp: 7 } });
    a2.t += 1000; a2.store.import(dump); await a2.advance(CLOUD.DEBOUNCE + 10);
    ok(items(sv.state()) === '' && sv.state().stats.xp === 7 && a2.cloud.status === 'synced', '古い書き出しを読み込んでも、アカウント側がその内容に置き換わる'); }

  // 23) 書き込みの途中に、いま置き換えようとしている版の知らせが届いても、まとめ直さない
  { const sv = new Server(), a = new Device(sv); a.learn('a', 3); await a.start(); await a.advance(0);
    const old = JSON.parse(JSON.stringify(sv.docs['data/users/u1/progress']));
    a.page.holdWrites = true; a.t += 86400000; a.store.grade('a', 'again', {}); await a.advance(CLOUD.DEBOUNCE + 10);
    a.page.emit('data/users/u1/progress', snapOf(old, false, false)); await settle();
    const before = sv.sets; a.page.holdWrites = false; a.page.release(); await settle(); await a.advance(60000);
    ok(a.adopts.length === 0 && sv.sets === before + 1 && a.cloud.status === 'synced' && sv.state().items.a.box === a.store.box('a'), '自分の前の版を「ほかの端末の変更」と取り違えない'); }

  // 24) まっさらな端末は何も送らない。最初の設定を済ませたら、進捗がなくても送る
  { const sv = new Server(), a = await new Device(sv).start();
    a.t += 1000; a.store.state.settings.sound = false; a.store.save(); await a.advance(60000);
    ok(sv.sets === 0 && a.cloud.status === 'synced', '最初の設定がまだの端末は、設定を触っても何も送らない');
    a.t += 1000; a.store.state.settings.onboarded = true; a.store.setDeadline('2027-02-01'); await a.advance(CLOUD.DEBOUNCE + 10);
    ok(sv.sets === 1 && sv.state().settings.deadline === '2027-02-01', '最初の設定（期限など）は、練習する前でも保存される');
    const b = await new Device(sv, { t: a.t + 5000 }).start();
    ok(b.store.state.settings.onboarded && b.store.state.settings.deadline === '2027-02-01' && b.adopts.join() === 'adopt', '別の端末は、その設定を引き継ぐ（最初の設定をやり直さない）'); }

  // 25) 表示の文言がそろっている
  ok(['off', 'checking', 'synced', 'saving', 'waiting', 'stopped'].every(k => !!CLOUD.LABEL[k]), '状態ごとの表示がある');

  console.log(`cloud: ${pass} passed, ${fail} failed`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.log('ERROR', e && e.stack || e); process.exit(1); });
