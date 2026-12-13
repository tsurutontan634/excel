// 全ミッションの検算: ヒントどおりに押せばゴールに届くか、手数が「最短」と合っているか。 node tests/missions.test.js
const XL = require('../js/sheet.js');
const KEYS = require('../js/keys.js');
const EX = require('../js/missions-excel.js');
let pass = 0, fail = 0, count = 0;
function bad(msg) { fail++; console.log('FAIL', msg); }
function run(book, ev) { if (ev.altTap) { book.handleKey({ key: 'Alt', code: 'AltLeft', alt: true }); book.handleKeyUp({ key: 'Alt' }); } else book.handleKey(ev); }
for (const layout of ['jis', 'us']) {
  for (const it of EX.ITEMS) {
    if (!it.title || !it.what || !it.when || !it.keys || !it.level) bad(it.id + ' missing text');
    it.variants.forEach((_, vi) => {
      for (let seed = 1; seed <= 25; seed++) {
        const m = EX.build(it.id, vi, seed * 7717 + vi);
        const tag = `${it.id}#${vi} seed=${m.seed} ${layout}`;
        count++;
        let pre;
        try { pre = m.goal(m.book); } catch (e) { bad(tag + ' goal threw at start: ' + e.message); continue; }
        if (pre) {
          if (it.id === 'alt.sort') { pass++; continue; } // たまたま最初から並んでいる盤面はゲーム側で引き直す
          bad(tag + ' goal already true at start'); continue;
        }
        const evs = KEYS.toEvents(m.keys, layout);
        let reachedAt = -1;
        try {
          evs.forEach((ev, i) => { run(m.book, ev); if (reachedAt < 0 && m.goal(m.book)) reachedAt = i + 1; });
        } catch (e) { bad(tag + ' threw: ' + e.stack); continue; }
        if (!m.goal(m.book)) { bad(tag + ' goal NOT reached by hint keys ' + JSON.stringify(m.keys) + ' sel=' + m.book.selA1() + ' mode=' + m.book.mode); continue; }
        if (reachedAt !== evs.length) { bad(tag + ` goal reached early at ${reachedAt}/${evs.length}`); continue; }
        const slack = it.combo ? 2 : 0;
        if (evs.length > m.par || m.par - evs.length > slack) { bad(tag + ` par=${m.par} but hint takes ${evs.length}`); continue; }
        if (m.ghost) { try { XL.parseRange(m.ghost); } catch (e) { bad(tag + ' bad ghost'); continue; } }
        pass++;
      }
    });
  }
}
// 実務課題：項目ごとに、手本の範囲を選んで手本のキーを押せば完了になるか。前の項目を壊さないか。最後の項目で初めて完成になるか
let caseRuns = 0;
for (const layout of ['jis', 'us']) for (const cs of EX.CASES) for (let seed = 1; seed <= 25; seed++) {
  const m = EX.buildCase(cs.id, seed * 911), tag = `${cs.id} seed=${m.seed} ${layout}`;
  caseRuns++;
  if (!cs.title || !cs.sub || !cs.minutes) { bad(cs.id + ' missing text'); continue; }
  if (m.goal(m.book) || m.checks(m.book).some(c => c[1])) { bad(tag + ' something already done at start'); continue; }
  let good = true;
  m.stages.forEach((st, i) => {
    if (!good) return;
    if (st.at) { try { XL.parseRange(st.at); } catch (e) { bad(tag + ' bad range ' + st.at); good = false; return; } m.book.select(st.at); if (!m.atOk(st)) { bad(tag + ' atOk false after selecting ' + st.at); good = false; return; } }
    try { KEYS.toEvents(st.keys, layout).forEach(ev => run(m.book, ev)); } catch (e) { bad(tag + ' stage ' + i + ' threw: ' + e.message); good = false; return; }
    const ch = m.checks(m.book);
    for (let j = 0; j <= i; j++) if (!ch[j][1]) { bad(tag + ` after stage ${i} ("${st.label}"), check ${j} ("${ch[j][0]}") is not done`); good = false; return; }
    if (i < m.stages.length - 1 && m.goal(m.book)) { bad(tag + ' complete before the last stage'); good = false; }
  });
  if (good && !m.goal(m.book)) { bad(tag + ' not complete after all stages'); good = false; }
  if (good && m.par !== KEYS.strokes(m.keys, layout)) { bad(tag + ' par mismatch'); good = false; }
  if (good) pass++;
}
const ids = new Set(EX.ITEMS.map(i => i.id));
EX.ITEMS.forEach(it => (it.requires || []).forEach(r => { if (!ids.has(r)) bad(it.id + ' requires unknown ' + r); }));
console.log(`missions: ${EX.ITEMS.length} items, ${EX.ITEMS.reduce((a, i) => a + i.variants.length, 0)} variants, ${EX.CASES.length} cases, ${count + caseRuns} runs, ${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
