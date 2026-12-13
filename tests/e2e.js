/* e2e.js — 本物のブラウザ（Chromium）で、実際のキー入力を使って全課題と各モードの流れを確認する
   実行: node tests/e2e.js   （Playwright が必要） SHOTS=<フォルダ> で画面を保存 */
const { chromium } = require('playwright');
const path = require('path');
const URL = 'file://' + path.resolve(__dirname, '..', 'index.html') + '?skip=1';
const SHOTS = process.env.SHOTS || null;

function combo(ev) {
  const p = [];
  if (ev.ctrl) p.push('Control'); if (ev.alt) p.push('Alt'); if (ev.shift) p.push('Shift');
  p.push(ev.code || ev.key);
  return p.join('+');
}

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
  const errors = []; let pass = 0, fail = 0;
  const ok = (cond, msg) => { if (cond) pass++; else { fail++; console.log('  NG: ' + msg); } };
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  const shot = async name => { if (SHOTS) await page.screenshot({ path: path.join(SHOTS, name + '.png') }); };
  const cur = expr => page.evaluate('(function(){var s=DOJO.app.session,c=s&&s.cur;return ' + expr + '})()');
  const ev = expr => page.evaluate('(function(){var s=DOJO.app.session,st=DOJO.store;return ' + expr + '})()');
  const screen = () => page.evaluate(() => DOJO.app.screen);
  const inSession = () => page.waitForFunction(() => DOJO.app.screen === 'session' && DOJO.app.session && DOJO.app.session.cur, null, { timeout: 5000 });
  async function play(events) { for (const e of events) { if (e.altTap) await page.keyboard.press('Alt'); else await page.keyboard.press(combo(e)); } }
  const solve = async () => play(await cur("KEYS.toEvents(c.m.keys,'us')"));
  const next = async () => { await page.waitForTimeout(270); if (await cur('!!(c&&c.done)')) await page.keyboard.press('Enter'); };
  // 進捗を消して、US 配列・音なし・期限 60 日で始める。learn に指定した数だけ「覚えた」状態にする
  async function fresh(learn) {
    await page.evaluate(n => {
      DOJO.app.session = null; DOJO.app.bonusNew = 0; DOJO.store.reset();
      const s = DOJO.store.state.settings; s.layout = 'us'; s.onboarded = true; s.sound = false;
      DOJO.store.setDeadline(STORE.addDays(DOJO.store.today(), 60));
      EXCEL.ITEMS.slice(0, n || 0).forEach(it => { DOJO.store.grade(it.id, 'intro', {}); DOJO.store.grade(it.id, 'good', { ms: 2000 }); });
      DOJO.show('home');
    }, learn);
  }

  await page.goto(URL);
  await fresh(0);

  // 1) 全項目・全バリエーションを、ヒントどおりの実キー入力でクリアできるか（自由練習）
  const items = await page.evaluate(() => EXCEL.ITEMS.map(it => ({ id: it.id, n: it.variants.length })));
  let runs = 0;
  for (const it of items) {
    await page.evaluate(id => DOJO.startFree(id), it.id);
    for (let vi = 0; vi < it.n; vi++) for (const seed of [11, 4242]) {
      await page.evaluate(([id, v, s]) => DOJO.startTask({ id: id, mode: 'free' }, v, s), [it.id, vi, seed]);
      const events = await cur("KEYS.toEvents(c.m.keys,'us')");
      await play(events);
      const r = await cur('({done:c.done, strokes:c.strokes, par:c.m.par, hinted:c.hinted, resets:c.resets, kstep:c.kstep})');
      runs++;
      ok(r.done && r.strokes === events.length && r.strokes <= r.par + 2 && !r.hinted && r.resets === 0, it.id + ' v' + vi + ' seed' + seed + ' ' + JSON.stringify(r) + ' keys=' + events.length);
      ok(r.kstep === events.length, it.id + ' v' + vi + ' 押し方の案内が最後の手まで進む ' + r.kstep + '/' + events.length);
      if (r.done) { await page.waitForTimeout(260); await page.keyboard.press('Enter'); }
    }
    await page.evaluate(() => DOJO.endSession());
  }
  console.log('実キー入力での課題クリア: ' + runs + ' 回');

  // 2) 時間を決めてやる：新しい技 → 定着チェック → おさらい → 時間切れで結果
  await fresh(0);
  await shot('home');
  await page.keyboard.press('2'); await inSession();
  ok(await cur('c.task.mode') === 'lesson', '最初は新しい技の手ほどきから始まる');
  ok(await page.evaluate(() => !document.querySelector('#kbd').hidden && document.querySelectorAll('#kbd .kk.L, #kbd .kk.R').length > 0), '新しい技ではキーボード図に押すキーが色で出る');
  ok(await page.evaluate(() => /手で|指で/.test(document.querySelector('#brief .how').textContent)), '押し方（どの手・どの指か）が文章で出る');
  await page.keyboard.down('Control');
  ok(await page.evaluate(() => !!document.querySelector('#kbd .kk.down[data-code="ControlLeft"]')), '押しているキーが図の上で反応する');
  await page.keyboard.up('Control');
  await shot('session-lesson');
  const modes = [];
  for (let i = 0; i < 16; i++) {
    const info = await cur('({mode:c.task.mode,id:c.it.id})'); modes.push(info.mode);
    if (info.mode !== 'lesson' && modes.indexOf('retry') < 0 && !modes.hinted) {   // ヒントを使うと、あとでもう一度出る
      modes.hinted = true; await page.keyboard.press('F1'); await shot('session-hint');
      ok(await page.evaluate(() => !document.querySelector('#kbd').hidden), 'ヒントを出すとキーボード図も出る');
    }
    if (i === 1) {
      await page.keyboard.press('ArrowRight'); await page.keyboard.press('Shift+F1');
      ok(await cur('c.strokes') === 0 && await cur('c.resets') === 1, 'Shift+F1 で盤面と手数が戻る');
    }
    if (i === 6) {
      await page.keyboard.press('F9'); ok(await ev('s.paused'), 'F9 でメニュー'); await shot('session-menu');
      await page.keyboard.press('Enter'); ok(!(await ev('s.paused')), 'Enter で再開');
    }
    await solve();
    ok(await cur('c.done'), '課題 ' + info.id + ' (' + info.mode + ') をクリア');
    if (i === 0) await shot('session-feedback');
    if (i === 13) await ev('(s.endsAt = Date.now() - 1)');
    await next();
    if (await screen() !== 'session') break;
  }
  console.log('時間を決めて: ' + modes.join(' → '));
  ok(modes.indexOf('check') > 0, '手ほどきのあとに定着チェックが出る');
  ok(modes.indexOf('recap') > 0, '新しい技 3 つのあとに、おさらいが出る');
  ok(modes.indexOf('retry') > 0, 'ヒントを使った技がもう一度出る');
  ok(await screen() === 'result', '時間切れで結果画面へ');
  await shot('result');
  const st = await page.evaluate(() => ({ intro: DOJO.store.countIntroduced(), xp: DOJO.store.state.stats.xp, sessions: DOJO.store.state.stats.sessions, saved: !!localStorage.getItem(STORE.KEY) }));
  ok(st.intro === 3 && st.xp > 0 && st.sessions === 1 && st.saved, '進捗が保存される ' + JSON.stringify(st));

  // 3) セッション中に「知ってる → 次へ」「＋新しい技」
  await fresh(0);
  await page.keyboard.press('1'); await inSession();
  const firstId = await cur('c.it.id');
  await page.click('#hud [data-act="known"]');
  ok(await page.evaluate(id => DOJO.store.box(id) >= 2 && DOJO.store.rec(id).due > DOJO.store.today(), firstId), '「知ってる」にした技は、数日後の復習に回る');
  ok(await cur('c.it.id') !== firstId && await cur('c.task.mode') === 'lesson', '知ってる → すぐ次の新しい技が出る');
  ok(await ev('s.results[0].grade') === 'known', '結果に「知ってる」として残る');
  await page.keyboard.press('F9'); await page.keyboard.press('k');          // メニューからも同じことができる
  ok(await ev('s.results.length') === 2 && await ev('st.countIntroduced()') === 2, 'F9 → K でも「知ってる」にできる');
  const before = await cur('c.it.id');
  await page.click('#hud [data-act="add-new"]');
  ok(await ev('s.queue[0].mode') === 'lesson' && await ev('s.queue[0].id') !== before, '＋新しい技 で、次に新しい技が入る');
  await solve(); await next();
  ok(await cur('c.task.mode') === 'lesson', '足した新しい技が次に出る');
  await page.keyboard.press('F9'); await page.keyboard.press('n');
  ok(!(await ev('s.paused')) && await ev('s.queue[0].mode') === 'lesson', 'F9 → N でも新しい技を足せる');
  await page.keyboard.press('F9'); await page.keyboard.press('b');
  ok(await ev("st.state.settings.kbd") === 'always', 'F9 → B でキーボード図の出し方を切り替えられる');
  await page.keyboard.press('b'); await page.keyboard.press('b'); await page.keyboard.press('Enter');
  ok(await ev("st.state.settings.kbd") === 'hint' && !(await ev('s.paused')), 'キーボード図の設定が一巡して元に戻る');
  // キーボードの型：外付け（テンキー付き）⇔ ノートPC（Fn＋矢印で Home など）
  await page.keyboard.press('F9'); await page.keyboard.press('b'); await page.keyboard.press('Enter');
  ok(await page.evaluate(() => !!document.querySelector('#kbd .kb.full .kb-num .kk[data-code="NumpadAdd"]') && !!document.querySelector('#kbd .kb-nav .kk[data-code="Home"]')), '外付けの図にはテンキーと Home の島がある');
  await page.keyboard.press('F9');
  ok(await page.evaluate(() => /外付けでの押し方/.test(document.querySelector('#pause .tips').textContent)), 'F9 メニューに、そのキーボードでの押し方が出る');
  await page.keyboard.press('m');
  ok(await ev("st.state.settings.kbdModel") === 'laptop' && await page.evaluate(() => /ノートPCでの押し方/.test(document.querySelector('#pause .tips').textContent)), 'F9 → M でキーボードの型を切り替えられる');
  await page.keyboard.press('Enter');
  ok(await page.evaluate(() => !!document.querySelector('#kbd .kb.laptop') && !document.querySelector('#kbd .kb-num') && !document.querySelector('#kbd .kk[data-code="Home"]') && !!document.querySelector('#kbd .kstack .kk[data-code="ArrowUp"]')), 'ノートPCの図にはテンキーも Home キーもなく、↑↓ は半分の高さで重なる');
  await page.keyboard.down('Home');
  ok(await page.evaluate(() => !!document.querySelector('#kbd .kk.down[data-code="Fn"]') && !!document.querySelector('#kbd .kk.down[data-code="ArrowLeft"]')), 'ノートPCの図では、Home を押すと Fn と ← が反応する');
  await page.keyboard.up('Home');
  ok(await page.evaluate(() => !document.querySelector('#kbd .kk.down')), 'キーを離すと図の反応も消える');
  await shot('session-laptop-kbd');
  await page.keyboard.press('F9'); await page.keyboard.press('m'); await page.keyboard.press('b'); await page.keyboard.press('b'); await page.keyboard.press('Enter');
  ok(await ev("st.state.settings.kbdModel") === 'full' && await ev("st.state.settings.kbd") === 'hint' && !(await ev('s.paused')), 'キーボードの型と図の設定を元に戻せる');
  await page.keyboard.press('F9'); await page.keyboard.press('h');
  ok(await screen() === 'home', 'F9 → H でホームに戻る');

  // 4) どんどん進む（時間なし）
  await fresh(0);
  await page.keyboard.press('d'); await inSession();
  ok(await ev('s.kind') === 'endless' && await page.evaluate(() => document.querySelector('#timer').textContent === ''), 'どんどん進む：時計が出ない');
  const em = [];
  for (let i = 0; i < 22; i++) { em.push(await cur('c.task.mode')); await solve(); await next(); }
  console.log('どんどん進む: ' + em.join(' → '));
  const lessons = em.filter(m => m === 'lesson').length;
  ok(lessons >= 8, '時間の区切りなしで新しい技が出続ける（22 問中 ' + lessons + ' 個）');
  ok(em.indexOf('recap') > 0, 'どんどん進む：3 つ覚えるごとにおさらいが入る');
  ok(await screen() === 'session', '自分で終えるまで続く');
  await shot('session-endless');
  await page.keyboard.press('F9'); await page.keyboard.press('q');
  ok(await screen() === 'result', 'F9 → Q で結果へ');
  await page.keyboard.press('Enter');

  // 4b) 「関数を先に覚える」にすると、新しい技が Lv8 から出る
  await fresh(0);
  await page.evaluate(() => { DOJO.store.state.settings.focus = 8; DOJO.show('home'); });
  ok(await page.evaluate(() => !!document.querySelector('.road .pri')), 'ホームの道のりに「先に覚える」の印が出る');
  await page.keyboard.press('d'); await inSession();
  ok(await cur('c.it.level') === 8 && await cur('c.task.mode') === 'lesson', '優先レベル（関数）の技が最初に出る');
  await solve(); await next(); await solve(); await next();
  ok(await ev('s.results.every(function (x) { return EXCEL.byId[x.id].level === 8; })'), '続きも優先レベルから出る');
  ok(await ev("s.results.filter(function (x) { return x.grade === 'intro'; }).length") >= 1, '関数の手ほどきをクリアできる');
  await page.keyboard.press('F9'); await page.keyboard.press('h');

  // 5) 復習だけ
  await fresh(8);
  await page.keyboard.press('r'); await inSession();
  const rn = await ev('s.total');
  ok(await ev('s.kind') === 'review' && rn > 0 && /第 1 問/.test(await page.evaluate(() => document.querySelector('#hud .remain').textContent)), '復習だけ：問題数が出る（' + rn + ' 問）');
  for (let i = 0; i < rn + 6 && await screen() === 'session'; i++) { ok(await cur('c.task.mode') !== 'lesson', '復習だけでは新しい技が勝手に出ない'); await solve(); await next(); }
  ok(await screen() === 'result', '復習が終わると結果へ');
  await page.keyboard.press('Enter');

  // 6) テスト
  await fresh(8);
  await page.keyboard.press('t'); await inSession();
  ok(await ev('s.kind') === 'test' && await ev('s.total') === 10, 'テストは 10 問');
  ok(await page.evaluate(() => document.querySelector('#kbd').hidden && !document.querySelector('#hud [data-act="known"]')), 'テスト中はキーボード図も「知ってる」ボタンも出ない');
  for (let i = 0; i < 10; i++) {
    if (i === 0) { await page.keyboard.press('F1'); ok(await cur('c.hinted'), 'テスト中の F1 は答えの表示'); await shot('session-test-answer'); }
    await solve(); await next();
  }
  ok(await screen() === 'result', 'テストが終わると結果へ');
  const score = await page.evaluate(() => ({ s: DOJO.app.last.score, shown: document.querySelector('.big-res .num').textContent, logged: DOJO.store.state.stats.tests.length }));
  ok(score.s === 90 && score.shown === '90' && score.logged === 1, '答えを見た 1 問だけ不正解で 90 点 ' + JSON.stringify(score));
  await shot('result-test');
  await page.keyboard.press('Enter');

  // 7) タイムアタック
  await page.keyboard.press('a');
  ok(await page.evaluate(() => document.querySelectorAll('#modal .course').length >= 2), 'タイムアタック：コースを選べる（おまかせ＋覚え終えたレベル）');
  await shot('attack-courses');
  await page.keyboard.press('1'); await inSession();
  ok(await ev('s.kind') === 'attack' && await ev('s.total') === 10, 'タイムアタックは 10 問');
  const dueBefore = await page.evaluate(() => JSON.stringify(EXCEL.ITEMS.map(it => { const r = DOJO.store.rec(it.id); return r ? [r.box, r.due] : 0; })));
  for (let i = 0; i < 10; i++) {
    if (i === 2) { await page.keyboard.press('F1'); ok(await ev('s.penalty') === 10000, 'ヒントは +10 秒'); }
    if (i === 3) await shot('session-attack');
    await solve(); await page.waitForTimeout(420);
  }
  await page.waitForFunction(() => DOJO.app.screen === 'result', null, { timeout: 4000 });
  const ta = await page.evaluate(() => ({ time: DOJO.app.last.time, best: DOJO.store.attackBest('mix'), isBest: DOJO.app.last.record.isBest, shown: document.querySelector('.big-res .num').textContent }));
  ok(ta.time >= 10000 && ta.best === Math.round(ta.time) && ta.isBest && /^\d+:\d\d\.\d$/.test(ta.shown), 'タイムが記録され、自己ベストになる ' + JSON.stringify(ta));
  ok(dueBefore === await page.evaluate(() => JSON.stringify(EXCEL.ITEMS.map(it => { const r = DOJO.store.rec(it.id); return r ? [r.box, r.due] : 0; }))), 'タイムアタックは復習の予定を動かさない');
  await shot('result-attack');
  await page.keyboard.press('Enter');

  // 7b) 実務課題（集大成）：やることリスト・手本・タイムの記録
  const caseIds = await page.evaluate(() => EXCEL.CASES.map(c => c.id));
  ok(await page.evaluate(() => /実務課題/.test(document.querySelector('#home .deck.one').textContent) && document.querySelectorAll('#home .road li').length === EXCEL.LEVELS.length + 1), 'ホームに実務課題の入口がある');
  await page.keyboard.press('j');
  ok(await page.evaluate(() => document.querySelectorAll('#modal .course').length) === caseIds.length, '実務課題：' + caseIds.length + ' つから選べる');
  await shot('case-list');
  await page.keyboard.press('Escape');
  const introBefore = await page.evaluate(() => JSON.stringify(DOJO.store.state.items));
  for (let k = 0; k < caseIds.length; k++) {
    await page.keyboard.press('j'); await page.keyboard.press(String(k + 1)); await inSession();
    ok(await ev('s.kind') === 'case' && await cur('c.it.id') === caseIds[k], caseIds[k] + ' が始まる');
    const nst = await cur('c.m.stages.length');
    ok(await page.evaluate(() => !document.querySelector('#tasks').hidden && document.querySelectorAll('#tasks li').length) === nst && await page.evaluate(() => document.querySelectorAll('#tasks li.ok').length) === 0, caseIds[k] + '：やることが ' + nst + ' 個、最初は全部未完了');
    if (k === 0) {
      await shot('case-start');
      await page.keyboard.press('ArrowRight'); await page.keyboard.press('Shift+F1');
      ok(await cur('c.strokes') === 0 && await cur('c.resets') === 1 && await cur('c.m.book.activeA1()') === await cur('c.m.stages[0].at.split(":")[0]'), '実務課題でも Shift+F1 で盤面が最初に戻る');
      await page.keyboard.press('F1');
      ok(await ev('s.penalty') === 15000 && await cur('c.hinted') && await cur('c.m.ghost') === await cur('c.m.stages[0].at'), '手本は +15 秒で、選ぶ範囲が盤面に出る');
      ok(await page.evaluate(() => /を選ぶ/.test(document.querySelector('#brief .help').textContent) && !!document.querySelector('#xl .ghost')), '手本に「まず選ぶ範囲」とキーが出る');
      await page.keyboard.press('F1');
      ok(await ev('s.penalty') === 15000, '同じ項目の手本は 2 回押しても加算されない');
      await shot('case-hint');
    }
    for (let i = 0; i < nst; i++) {
      // 範囲選びは課題の本筋ではないので直接選び、技のキーだけ実際に押す
      const keys = await page.evaluate(i => { const c = DOJO.app.session.cur, st = c.m.stages[i]; if (st.at) c.m.book.select(st.at); return KEYS.toEvents(st.keys, 'us'); }, i);
      await play(keys);
      ok(await cur('c.m.checks(c.m.book)[' + i + '][1]'), caseIds[k] + ' の ' + (i + 1) + ' 番めが手本のキーで完了になる');
      if (k === 0 && i === 0) ok(!(await cur('c.hinted')) && await cur('c.m.ghost') === null, 'その項目が終わると手本は消える');
      if (k === caseIds.length - 1 && i === 5) await shot('case-mid');
    }
    ok(await cur('c.done'), caseIds[k] + '：全部そろうと完成');
    await page.waitForTimeout(450); await page.keyboard.press('Enter');
    await page.waitForFunction(() => DOJO.app.screen === 'result', null, { timeout: 4000 });
    const cr = await page.evaluate(id => ({ time: DOJO.app.last.time, best: DOJO.store.attackBest('case:' + id), isBest: DOJO.app.last.record.isBest, shown: document.querySelector('.big-res .num').textContent, rows: document.querySelectorAll('#result table.list tr').length, pen: DOJO.app.last.penalty }), caseIds[k]);
    ok(cr.best === Math.round(cr.time) && cr.isBest && /^\d+:\d\d\.\d$/.test(cr.shown) && cr.rows === nst + 1 && cr.pen === (k === 0 ? 15000 : 0), caseIds[k] + '：タイムが記録され、手本の一覧が出る ' + JSON.stringify(cr));
    if (k === 0) await shot('case-result');
    await page.keyboard.press('Enter');
  }
  ok(introBefore === await page.evaluate(() => JSON.stringify(DOJO.store.state.items)), '実務課題は復習の予定を動かさない');
  ok(await page.evaluate(() => document.querySelectorAll('#home .road li:last-child .dot.mastered').length) === caseIds.length, 'クリアした課題がホームの道のりに付く');
  await page.keyboard.press('j'); await page.keyboard.press('1'); await inSession();
  await page.keyboard.press('F9'); await page.keyboard.press('q');
  ok(await screen() === 'home', '途中でやめたら記録は付かずホームへ');

  // 8) 再読み込みしても進捗が残る／図鑑・設定・書き出し
  await page.reload();
  ok(await page.evaluate(() => DOJO.store.countIntroduced()) === 8 && await page.evaluate(() => DOJO.store.attackBest('mix')) === Math.round(ta.time), '再読み込み後も進捗と記録が残る');
  await page.keyboard.press('z'); ok(await screen() === 'catalog', 'Z で図鑑'); await shot('catalog');
  await page.keyboard.press('ArrowDown'); await page.keyboard.press('Enter');
  ok(await page.evaluate(() => DOJO.app.screen === 'session' && DOJO.app.session.kind === 'free'), '図鑑から自由練習に入れる');
  await page.keyboard.press('F9'); await page.keyboard.press('h');
  ok(await screen() === 'catalog', '自由練習から図鑑に戻る');
  await page.keyboard.press('Escape'); await page.keyboard.press('s');
  ok(await screen() === 'settings', 'S で設定'); await shot('settings');
  await page.click('[data-act="export"]');
  const dump = await page.evaluate(() => document.querySelector('#data-text').value);
  ok(dump.length > 100 && JSON.parse(dump).items, '進捗を文字として書き出せる');
  await page.keyboard.press('Escape');
  await page.evaluate(() => DOJO.store.reset());
  await page.click('[data-act="import"]'); await page.fill('#data-text', dump); await page.click('[data-act="d-load"]');
  ok(await page.evaluate(() => DOJO.store.countIntroduced()) === 8, '書き出したデータを読み込める');

  ok(errors.length === 0, 'ページ内エラーなし: ' + errors.join(' | '));
  console.log('e2e: ' + pass + ' passed, ' + fail + ' failed');
  await browser.close();
  process.exit(fail ? 1 : 0);
})();
