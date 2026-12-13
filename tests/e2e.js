/* e2e.js — 本物のブラウザ（Chromium）で、実際のキー入力を使って全課題と各モードの流れを確認する
   実行: node tests/e2e.js   （Playwright が必要） SHOTS=<フォルダ> で画面を保存、PART=ppt で PowerPoint 編だけ */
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
      DOJO.app.session = null; DOJO.store.reset(); DOJO.store.bonus = {}; DOJO.useDojo('excel');
      const s = DOJO.store.state.settings; s.layout = 'us'; s.onboarded = true; s.sound = false;
      DOJO.store.setDeadline(STORE.addDays(DOJO.store.today(), 60));
      EXCEL.ITEMS.slice(0, n || 0).forEach(it => { DOJO.store.grade(it.id, 'intro', {}); DOJO.store.grade(it.id, 'good', { ms: 2000 }); });
      DOJO.show('home');
    }, learn);
  }

  await page.goto(URL);
  await fresh(0);

  if (process.env.PART !== 'ppt') {   // PART=ppt で PowerPoint 編だけを確認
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

  }

  // 9) PowerPoint 編：道場の切り替え・全課題・クリックで選ぶ実務課題・記録の分かれ方
  await fresh(3);                                                             // Excel を 3 つ覚えた状態から
  const xlRecs = () => page.evaluate(() => JSON.stringify(EXCEL.ITEMS.map(it => DOJO.store.rec(it.id) || 0)));
  const xlBefore = await xlRecs();
  await page.keyboard.press('p');
  ok(await page.evaluate(() => DOJO.dojo().id === 'ppt' && DOJO.store.state.settings.app === 'ppt' && /PowerPoint/.test(document.querySelector('#top .chip.dj').textContent)), 'ホームで P を押すと PowerPoint 編に切り替わる');
  ok(await page.evaluate(() => document.querySelectorAll('#home .road li').length === PPT.LEVELS.length + 1 && DOJO.store.countIntroduced() === 0), 'PowerPoint 編の道のりは別で、Excel の習得は数えない');
  await shot('ppt-home');

  // 9a) 全項目・全バリエーションを実キー入力でクリア
  const pitems = await page.evaluate(() => PPT.ITEMS.map(it => ({ id: it.id, n: it.variants.length })));
  let pruns = 0;
  for (const it of pitems) {
    await page.evaluate(id => DOJO.startFree(id), it.id);
    for (let vi = 0; vi < it.n; vi++) for (const seed of [11, 4242]) {
      await page.evaluate(([id, v, s]) => DOJO.startTask({ id: id, mode: 'free' }, v, s), [it.id, vi, seed]);
      const events = await cur("KEYS.toEvents(c.m.keys,'us')");
      await play(events);
      const r = await cur('({done:c.done, strokes:c.strokes, par:c.m.par, hinted:c.hinted, resets:c.resets, kstep:c.kstep})');
      pruns++;
      ok(r.done && r.strokes === events.length && r.strokes <= r.par + 2 && !r.hinted && r.resets === 0, it.id + ' v' + vi + ' seed' + seed + ' ' + JSON.stringify(r) + ' keys=' + events.length);
      ok(r.kstep === events.length, it.id + ' v' + vi + ' 押し方の案内が最後の手まで進む ' + r.kstep + '/' + events.length);
      if (r.done) { await page.waitForTimeout(260); await page.keyboard.press('Enter'); }
    }
    await page.evaluate(() => DOJO.endSession());
  }
  console.log('PowerPoint 編・実キー入力での課題クリア: ' + pruns + ' 回');

  // 9b) どんどん進む：PowerPoint の画面で、手ほどき → 定着チェック → おさらい
  await page.evaluate(() => DOJO.show('home'));
  await page.keyboard.press('d'); await inSession();
  ok(await page.evaluate(() => !document.querySelector('#pp').hidden && document.querySelector('#xl').hidden && !!document.querySelector('#pp .pp-slide') && !!document.querySelector('#pp .pp-thumb')), 'PowerPoint の画面（スライドとサムネイル）で始まる');
  ok(await cur('c.task.mode') === 'lesson' && await cur('c.it.id.indexOf("p.")') === 0, 'PowerPoint の新しい技の手ほどきから始まる');
  ok(await page.evaluate(() => !document.querySelector('#kbd').hidden && /手で|指で/.test(document.querySelector('#brief .how').textContent)), 'PowerPoint 編でもキーボード図と押し方が出る');
  // ふつうの課題ではクリックで図形を選べない（キーボードで選ぶ練習）
  const pt0 = await page.evaluate(() => { const el = [].slice.call(document.querySelectorAll('#pp .pp-stage [data-id]')).filter(e => DOJO.app.session.cur.m.book.sel.indexOf(e.dataset.id) < 0)[0], r = el.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
  const sel0 = await cur('JSON.stringify(c.m.book.sel)');
  await page.mouse.click(pt0.x, pt0.y);
  ok(await cur('JSON.stringify(c.m.book.sel)') === sel0 && await cur('c.strokes') === 0, 'ふつうの課題ではクリックしても選択は変わらない');
  ok(await page.evaluate(() => /Tab で選べます/.test(document.querySelector('#toast').textContent)), 'クリックすると「キーボードで選ぶ」と案内が出る');
  await shot('ppt-lesson');
  const pm = [];
  for (let i = 0; i < 12; i++) { pm.push(await cur('c.task.mode')); ok(await cur('c.it.id.indexOf("p.")') === 0, 'PowerPoint 編では PowerPoint の技だけが出る'); await solve(); await next(); }
  console.log('PowerPoint 編・どんどん進む: ' + pm.join(' → '));
  ok(pm.indexOf('check') > 0 && pm.indexOf('recap') > 0, 'PowerPoint 編でも定着チェックとおさらいが入る');
  await page.keyboard.press('F9'); await page.keyboard.press('q');
  ok(await screen() === 'result', 'PowerPoint 編：F9 → Q で結果へ');
  await page.keyboard.press('Enter');
  const pIntro = await page.evaluate(() => DOJO.store.countIntroduced());
  ok(pIntro >= 4 && xlBefore === await xlRecs(), 'PowerPoint の技を覚えても Excel の記録は変わらない（PowerPoint ' + pIntro + ' 個）');

  // 9c) F9 はメニュー、Alt+F9 / Shift+F9 は PowerPoint のガイド・グリッド線
  await page.evaluate(() => { DOJO.startFree('p.tab'); DOJO.startTask({ id: 'p.tab', mode: 'free' }, 0, 11); });
  await page.keyboard.press('Alt+F9');
  ok(!(await ev('s.paused')) && await cur('c.m.book.guides') === true, 'Alt+F9 はガイドの表示（メニューは開かない）');
  await page.keyboard.press('Shift+F9');
  ok(!(await ev('s.paused')) && await cur('c.m.book.grid') === true, 'Shift+F9 はグリッド線の表示（メニューは開かない）');
  await page.keyboard.press('F9');
  ok(await ev('s.paused'), 'F9 だけならメニューが開く');
  await page.keyboard.press('Enter');
  ok(!(await ev('s.paused')), 'Enter で再開');
  // リボンのキーヒント：Alt → H → G → A で配置のサブメニューが窓の中に収まる
  await page.keyboard.press('Alt'); await page.keyboard.press('h'); await page.keyboard.press('g'); await page.keyboard.press('a');
  const subBox = await page.evaluate(() => { const m = document.querySelector('#pp .xl-menu.sub'), w = document.querySelector('#pp .xl'); if (!m || !w) return null; const a = m.getBoundingClientRect(), b = w.getBoundingClientRect(); return { n: m.querySelectorAll('.xl-mi').length, inside: a.top >= b.top && a.bottom <= b.bottom && a.left >= b.left && a.right <= b.right }; });
  ok(subBox && subBox.n === 8 && subBox.inside, '配置のサブメニュー 8 項目が窓の中に全部見える ' + JSON.stringify(subBox));
  await shot('ppt-align-menu');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape'); await page.keyboard.press('Escape'); await page.keyboard.press('Escape');
  await page.evaluate(() => DOJO.endSession());

  // 9d) タイムアタックの記録は Excel と別の名前で残る
  await page.evaluate(() => { PPT.ITEMS.slice(0, 10).forEach(it => { DOJO.store.grade(it.id, 'intro', {}); DOJO.store.grade(it.id, 'good', { ms: 2000 }); }); DOJO.show('home'); });
  await page.keyboard.press('a'); await page.keyboard.press('1'); await inSession();
  ok(await ev('s.kind') === 'attack' && await ev('s.total') === 10 && await cur('c.it.id.indexOf("p.")') === 0, 'PowerPoint 編のタイムアタックは PowerPoint の 10 問');
  for (let i = 0; i < 10; i++) { await solve(); await page.waitForTimeout(420); }
  await page.waitForFunction(() => DOJO.app.screen === 'result', null, { timeout: 4000 });
  ok(await page.evaluate(() => DOJO.store.attackBest('ppt:mix') === Math.round(DOJO.app.last.time) && DOJO.store.attackBest('mix') === null), 'タイムは PowerPoint 編の記録として残り、Excel の記録には混ざらない');
  await page.keyboard.press('Enter');

  // 9e) 実務課題：図形は本当のクリック（2 つ目からは Shift＋クリック）で選び、技のキーを押す
  const pcases = await page.evaluate(() => PPT.CASES.map(c => c.id));
  await page.keyboard.press('j');
  ok(await page.evaluate(() => document.querySelectorAll('#modal .course').length) === pcases.length, 'PowerPoint 編の実務課題：' + pcases.length + ' つから選べる');
  await shot('ppt-case-list');
  await page.keyboard.press('Escape');
  // その図形が見えている場所（ほかの図形に隠れていない点）を探す
  const pointOf = id => page.evaluate(id => {
    const el = document.querySelector('#pp .pp-stage [data-id="' + id + '"]'); if (!el) return null;
    const r = el.getBoundingClientRect(), fr = [0.5, 0.08, 0.92, 0.2, 0.8, 0.35, 0.65, 0.03, 0.97];
    for (const fy of fr) for (const fx of fr) {
      const x = r.left + r.width * fx, y = r.top + r.height * fy, t = document.elementFromPoint(x, y), hit = t && t.closest('[data-id]');
      if (hit && hit.dataset.id === id) return { x: x, y: y };
    }
    return null;
  }, id);
  for (let k = 0; k < pcases.length; k++) {
    await page.keyboard.press('j'); await page.keyboard.press(String(k + 1)); await inSession();
    ok(await ev('s.kind') === 'case' && await cur('c.it.id') === pcases[k], pcases[k] + ' が始まる');
    const nst = await cur('c.m.stages.length');
    ok(await page.evaluate(() => !document.querySelector('#tasks').hidden && document.querySelectorAll('#tasks li').length) === nst && await page.evaluate(() => document.querySelectorAll('#tasks li.ok').length) === 0, pcases[k] + '：やることが ' + nst + ' 個、最初は全部未完了');
    if (k === 0) {
      await shot('ppt-case-start');
      await page.keyboard.press('F1');
      ok(await ev('s.penalty') === 15000 && await cur('c.hinted') && await page.evaluate(() => document.querySelectorAll('#pp .pp-slide .ghost').length) >= 1, '手本は +15 秒で、選ぶ図形にオレンジの枠が出る');
      ok(await page.evaluate(() => /クリック/.test(document.querySelector('#brief .help').textContent)), '手本に「まず選ぶもの」とキーが出る');
      await shot('ppt-case-hint');
    }
    for (let i = 0; i < nst; i++) {
      const info = await page.evaluate(i => { const c = DOJO.app.session.cur, st = c.m.stages[i], d = c.m.book; return { slide: st.slide === undefined ? null : st.slide, ids: st.pick ? st.pick(d) : null, keys: KEYS.toEvents(st.keys, 'us') }; }, i);
      if (info.slide !== null) for (let g = 0; g < 8 && await cur('c.m.book.cur') !== info.slide; g++) await page.keyboard.press(await cur('c.m.book.cur') < info.slide ? 'PageDown' : 'PageUp');
      if (info.ids) {
        let first = true;
        for (const id of info.ids) {
          if (!first && await cur('c.m.book.sel.indexOf(' + JSON.stringify(id) + ') >= 0')) continue;   // 同じグループの図形は 1 回のクリックでまとめて選ばれる
          const pt = await pointOf(id);
          ok(!!pt, pcases[k] + ' の ' + (i + 1) + ' 番め：図形 ' + id + ' にクリックできる場所がある');
          if (!pt) continue;
          if (first) await page.mouse.click(pt.x, pt.y);
          else { await page.keyboard.down('Shift'); await page.mouse.click(pt.x, pt.y); await page.keyboard.up('Shift'); }
          first = false;
        }
      }
      ok(await cur('c.m.atOk(c.m.stages[' + i + '])'), pcases[k] + ' の ' + (i + 1) + ' 番め：クリックで選んだ状態が手本の出発点になる');
      await play(info.keys);
      ok(await cur('c.m.checks(c.m.book)[' + i + '][1]'), pcases[k] + ' の ' + (i + 1) + ' 番めが手本のキーで完了になる');
      if (k === 1 && i === 4) await shot('ppt-case-mid');
    }
    ok(await cur('c.done'), pcases[k] + '：全部そろうと完成');
    if (k === pcases.length - 1) await shot('ppt-case-show');
    await page.waitForTimeout(450); await page.keyboard.press('Enter');
    await page.waitForFunction(() => DOJO.app.screen === 'result', null, { timeout: 4000 });
    const cr = await page.evaluate(id => ({ time: DOJO.app.last.time, best: DOJO.store.attackBest('case:' + id), isBest: DOJO.app.last.record.isBest, rows: document.querySelectorAll('#result table.list tr').length, pen: DOJO.app.last.penalty }), pcases[k]);
    ok(cr.best === Math.round(cr.time) && cr.isBest && cr.rows === nst + 1 && cr.pen === (k === 0 ? 15000 : 0), pcases[k] + '：タイムが記録され、手本の一覧が出る ' + JSON.stringify(cr));
    if (k === 0) await shot('ppt-case-result');
    await page.keyboard.press('Enter');
  }
  ok(await page.evaluate(() => document.querySelectorAll('#home .road li:last-child .dot.mastered').length) === pcases.length, 'クリアした PowerPoint の課題がホームの道のりに付く');

  // 9f) 図鑑・設定は開いている道場のもの。E で Excel 編に戻ると Excel の進み具合がそのまま出る
  await page.keyboard.press('z');
  ok(await screen() === 'catalog' && await page.evaluate(() => /PowerPoint/.test(document.querySelector('#catalog').textContent)), 'PowerPoint 編の図鑑が開く');
  await shot('ppt-catalog');
  await page.keyboard.press('Escape');
  await page.reload();
  ok(await page.evaluate(() => DOJO.dojo().id === 'ppt' && DOJO.store.attackBest('ppt:mix') !== null), '再読み込みしても PowerPoint 編のまま、記録も残る');
  await page.keyboard.press('e');
  ok(await page.evaluate(() => DOJO.dojo().id === 'excel' && DOJO.store.countIntroduced() === 3 && document.querySelectorAll('#home .road li').length === EXCEL.LEVELS.length + 1) && xlBefore === await xlRecs(), 'E で Excel 編に戻ると、Excel の進み具合は元のまま');

  ok(errors.length === 0, 'ページ内エラーなし: ' + errors.join(' | '));
  console.log('e2e: ' + pass + ' passed, ' + fail + ' failed');
  await browser.close();
  process.exit(fail ? 1 : 0);
})();
