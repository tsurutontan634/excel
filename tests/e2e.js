/* e2e.js — 本物のブラウザ（Chromium）で、実際のキー入力を使って全課題と1セッションの流れを確認する
   実行: node tests/e2e.js   （Playwright が必要） */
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
async function play(page, events) {
  for (const ev of events) {
    if (ev.altTap) await page.keyboard.press('Alt'); else await page.keyboard.press(combo(ev));
  }
}
const cur = (page, expr) => page.evaluate('(function(){var c=DOJO.app.session&&DOJO.app.session.cur;return ' + expr + '})()');

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1440, height: 900 } });
  const errors = []; let pass = 0, fail = 0;
  const ok = (cond, msg) => { if (cond) pass++; else { fail++; console.log('  NG: ' + msg); } };
  page.on('pageerror', e => errors.push(e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(m.text()); });
  const shot = async name => { if (SHOTS) await page.screenshot({ path: path.join(SHOTS, name + '.png') }); };

  await page.goto(URL);
  await page.evaluate(() => { const s = DOJO.store.state.settings; s.layout = 'us'; s.onboarded = true; s.sound = false; DOJO.store.setDeadline(STORE.addDays(DOJO.store.today(), 60)); DOJO.show('home'); });

  // 1) 全項目・全バリエーションを、ヒントどおりの実キー入力でクリアできるか（自由練習モード）
  const items = await page.evaluate(() => EXCEL.ITEMS.map(it => ({ id: it.id, n: it.variants.length })));
  let runs = 0;
  for (const it of items) {
    await page.evaluate(id => DOJO.startFree(id), it.id);
    for (let vi = 0; vi < it.n; vi++) for (const seed of [11, 4242]) {
      await page.evaluate(([id, v, s]) => DOJO.startTask({ id: id, mode: 'free' }, v, s), [it.id, vi, seed]);
      const events = await cur(page, "KEYS.toEvents(c.m.keys,'us')");
      await play(page, events);
      const r = await cur(page, '({done:c.done, strokes:c.strokes, par:c.m.par, hinted:c.hinted, resets:c.resets})');
      runs++;
      ok(r.done && r.strokes === events.length && r.strokes <= r.par + 2 && !r.hinted && r.resets === 0, it.id + ' v' + vi + ' seed' + seed + ' ' + JSON.stringify(r) + ' keys=' + events.length);
      if (r.done) { await page.waitForTimeout(260); await page.keyboard.press('Enter'); }
    }
    await page.evaluate(() => DOJO.endSession());
  }
  console.log('実キー入力での課題クリア: ' + runs + ' 回');

  // 2) 1セッションの流れ（新しい技 → 定着チェック → 結果）
  await page.evaluate(() => { DOJO.store.reset(); const s = DOJO.store.state.settings; s.layout = 'us'; s.onboarded = true; s.sound = false; DOJO.store.setDeadline(STORE.addDays(DOJO.store.today(), 60)); DOJO.show('home'); });
  await shot('home');
  await page.keyboard.press('2');
  await page.waitForFunction(() => DOJO.app.screen === 'session' && DOJO.app.session && DOJO.app.session.cur, null, { timeout: 5000 });
  ok(await cur(page, "c.task.mode") === 'lesson', '最初は新しい技の手ほどきから始まる');
  await shot('session-lesson');
  const modes = [];
  for (let i = 0; i < 14; i++) {
    const info = await cur(page, "({mode:c.task.mode,id:c.it.id})"); modes.push(info.mode);
    if (i === 3) {                       // ヒントを使うと「again」になり、あとで再出題される
      await page.keyboard.press('F1'); await shot('session-hint');
    }
    if (i === 5) {                       // やり直し（Shift+F1）で盤面が戻る
      await page.keyboard.press('ArrowRight'); await page.keyboard.press('Shift+F1');
      ok(await cur(page, 'c.strokes') === 0 && await cur(page, 'c.resets') === 1, 'Shift+F1 で盤面と手数が戻る');
    }
    if (i === 6) {                       // 中断と再開
      await page.keyboard.press('F9'); ok(await page.evaluate(() => DOJO.app.session.paused), 'F9 で中断'); await shot('session-pause');
      await page.keyboard.press('Enter'); ok(!(await page.evaluate(() => DOJO.app.session.paused)), 'Enter で再開');
    }
    await play(page, await cur(page, "KEYS.toEvents(c.m.keys,'us')"));
    ok(await cur(page, 'c.done'), 'セッション中の課題 ' + info.id + ' (' + info.mode + ') をクリア');
    if (i === 0) await shot('session-feedback');
    if (i === 12) await page.evaluate(() => { DOJO.app.session.endsAt = Date.now() - 1; });
    await page.waitForTimeout(260); await page.keyboard.press('Enter');
    if (await page.evaluate(() => DOJO.app.screen) !== 'session') break;
  }
  console.log('出題の並び: ' + modes.join(' → '));
  ok(modes.indexOf('check') > 0, '手ほどきのあとに定着チェックが出る');
  ok(modes.indexOf('retry') > 0, 'ヒントを使った技がもう一度出る');
  ok(await page.evaluate(() => DOJO.app.screen) === 'result', '時間切れで結果画面へ');
  await shot('result');
  const st = await page.evaluate(() => ({ intro: DOJO.store.countIntroduced(), xp: DOJO.store.state.stats.xp, sessions: DOJO.store.state.stats.sessions, saved: !!localStorage.getItem(STORE.KEY) }));
  ok(st.intro === 3 && st.xp > 0 && st.sessions === 1 && st.saved, '進捗が保存される ' + JSON.stringify(st));

  // 3) 再読み込みしても進捗が残る／図鑑・設定が開く
  await page.reload();
  ok(await page.evaluate(() => DOJO.store.countIntroduced()) === 3, '再読み込み後も進捗が残る');
  await page.keyboard.press('z'); ok(await page.evaluate(() => DOJO.app.screen) === 'catalog', 'Z で図鑑'); await shot('catalog');
  await page.keyboard.press('ArrowDown'); await page.keyboard.press('Enter');
  ok(await page.evaluate(() => DOJO.app.screen === 'session' && DOJO.app.session.mode === 'free'), '図鑑から自由練習に入れる');
  await page.keyboard.press('F9'); await page.keyboard.press('h');
  ok(await page.evaluate(() => DOJO.app.screen) === 'catalog', '自由練習から図鑑に戻る');
  await page.keyboard.press('Escape'); await page.keyboard.press('s');
  ok(await page.evaluate(() => DOJO.app.screen) === 'settings', 'S で設定'); await shot('settings');

  ok(errors.length === 0, 'ページ内エラーなし: ' + errors.join(' | '));
  console.log('e2e: ' + pass + ' passed, ' + fail + ' failed');
  await browser.close();
  process.exit(fail ? 1 : 0);
})();
