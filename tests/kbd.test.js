// キーボード図の検算: 案内するキーが必ず図の上にあるか、同じ指を二重に使っていないか。 node tests/kbd.test.js
const XL = require('../js/sheet.js');
const KEYS = require('../js/keys.js');
const EX = require('../js/missions-excel.js');
const PP = require('../js/deck.js');
const PT = require('../js/missions-ppt.js');
const KBD = require('../js/kbd.js');
let pass = 0, fail = 0;
function ok(c, msg) { if (c) pass++; else { fail++; console.log('FAIL', msg); } }
function codesOf(md) {
  const set = new Set();
  [md.main, md.nav, md.num].forEach(b => (b || []).forEach(row => row.forEach(k => { if (k.stack) k.stack.forEach(x => set.add(x.code)); else if (k.code) set.add(k.code); })));
  return set;
}
const width = row => +row.reduce((a, k) => a + (k.gap || k.w), 0).toFixed(3);

for (const layout of ['jis', 'us']) for (const kind of ['full', 'laptop']) {
  const md = KBD.model(layout, kind), on = codesOf(md), tag = layout + '/' + kind;
  ok(md.main.length === 6 && md.main.every(r => width(r) === 15), tag + ' 文字キーの各段は同じ幅');
  if (md.nav) ok(md.nav.length === 6 && md.nav.every(r => width(r) === 3), tag + ' Home の島の各段は同じ幅');
  if (md.num) ok(md.num.length === 6 && md.num.every(r => width(r) === 4), tag + ' テンキーの各段は同じ幅');
  ok(KBD.tips(layout, kind).length >= 4, tag + ' 押し方のコツがある');
  // 全ミッションの手本のキー：図にあるキーだけで案内できる
  let steps = 0;
  const all = [];
  for (const D of [EX, PT]) {
    for (const it of D.ITEMS) it.variants.forEach((_, vi) => all.push({ id: it.id + '#' + vi, keys: D.build(it.id, vi, 4242 + vi).keys }));
    for (const cs of D.CASES) { const m = D.buildCase(cs.id, 4242); m.stages.forEach((st, i) => all.push({ id: cs.id + '/' + (i + 1), keys: st.keys })); }
  }
  for (const it of all) {
    KEYS.toEvents(it.keys, layout).forEach(ev => {
      const p = KBD.plan(ev, { layout, model: kind }); steps++;
      const where = `${tag} ${it.id} ${JSON.stringify(ev)}`;
      ok(p.presses.length > 0 && !!p.text, where + ' 押し方が出る');
      p.presses.forEach(x => ok(on.has(x.code), where + ' 図にないキーを案内している: ' + x.code));
      const named = p.presses.filter(x => x.finger).map(x => x.hand + x.finger);
      ok(new Set(named).size === named.length, where + ' 同じ指を二重に使っている: ' + named.join(','));
      const mods = p.presses.filter(x => x.role === 'mod' && /^(Control|Alt)/.test(x.code));
      ok(mods.every(x => /Left$/.test(x.code) && x.hand === 'L'), where + ' Ctrl・Alt は左側を左手で');
    });
  }
  ok(steps > 600, tag + ' 手本のキーを一通り確認した（' + steps + ' 手）');
}

// 2 台それぞれの決まりごと
const P = (step, model) => KBD.plan(KEYS.toEvents([step], 'jis')[0], { layout: 'jis', model });
const codes = p => p.presses.map(x => x.code + ':' + x.hand + x.finger).join(' ');
ok(codes(P('Ctrl+Home', 'full')) === 'ControlLeft:L小指 Home:R', '外付け: Ctrl+Home は左の Ctrl と Home キー');
ok(codes(P('Ctrl+Home', 'laptop')) === 'ControlLeft:L小指 Fn:L薬指 ArrowLeft:R人差し指', 'ノートPC: Ctrl+Home は Ctrl＋Fn＋←');
ok(/Fn＋← が Home/.test(P('Ctrl+Home', 'laptop').text), 'ノートPC: Fn＋← が Home だと書く');
ok(codes(P('Ctrl+PageDown', 'laptop')) === 'ControlLeft:L小指 Fn:L薬指 ArrowDown:R中指', 'ノートPC: Ctrl+PageDown は Ctrl＋Fn＋↓');
ok(codes(P('End', 'laptop')) === 'Fn:L小指 ArrowRight:R薬指', 'ノートPC: End は Fn＋→');
ok(codes(P('Ctrl+Shift+End', 'laptop')) === 'ControlLeft:L小指 Fn:L薬指 ShiftLeft:L中指 ArrowRight:R薬指', 'ノートPC: Ctrl+Shift+End は左手 3 本＋→');
ok(/テンキー/.test(P('Ctrl+{plus}', 'full').text) && !/テンキー/.test(P('Ctrl+{plus}', 'laptop').text), 'テンキーの ＋ の案内は外付けだけ');
ok(/Enter の右/.test(P('Delete', 'full').text) && /右上/.test(P('Delete', 'laptop').text), 'Delete の場所を型ごとに言う');
const full = codesOf(KBD.model('jis', 'full')), lap = codesOf(KBD.model('jis', 'laptop'));
ok(full.has('NumpadAdd') && full.has('Home') && full.has('AltRight') && !full.has('ContextMenu'), '外付け: テンキー・Home の島・右 Alt があり、メニューキーはない');
ok(!lap.has('Home') && !lap.has('AltRight') && lap.has('Fn') && lap.has('ControlRight') && lap.has('Delete'), 'ノートPC: Home キーと右 Alt はなく、Fn・右 Ctrl・Delete がある');

console.log(`kbd: ${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
