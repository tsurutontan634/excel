// 覚え方の検算: Alt のあとに押す文字すべてに英語名があり、下線を引く文字がその名前の中にあるか。 node tests/memo.test.js
global.XL = require('../js/sheet.js');
const KEYS = require('../js/keys.js');
global.PP = require('../js/deck.js');
const EX = require('../js/missions-excel.js');
const PT = require('../js/missions-ppt.js');
const MEMO = require('../js/memo.js');
let pass = 0, fail = 0;
function ok(c, msg) { if (c) pass++; else { fail++; console.log('FAIL', msg); } }

// 辞書そのもの：英語名・日本語名があり、文字が英語名の中にあるか、なければ語呂（say）がある
for (const app of ['excel', 'ppt']) {
  for (const path of Object.keys(MEMO.TIPS[app])) {
    const def = MEMO.TIPS[app][path], k = path.split(' ').pop();
    ok(def[0] && def[1], app + ' ' + path + ' 英語名と日本語名がある');
    ok(def[2] ? MEMO.spot(def[0], k) < 0 : MEMO.spot(def[0], k) >= 0, app + ' ' + path + ' の文字 ' + k + ' が「' + def[0] + '」の中にある（ない場合だけ語呂を付ける）');
    const parent = path.split(' ').slice(0, -1).join(' ');
    ok(!parent || !!MEMO.TIPS[app][parent], app + ' ' + path + ' の手前（' + parent + '）も載っている');
  }
  for (const key of Object.keys(MEMO.COMBOS[app])) {
    const def = MEMO.COMBOS[app][key], k = key.split('+').pop();
    ok(MEMO.spot(def[0], k) >= 0, app + ' ' + key + ' の文字が「' + def[0] + '」の中にある');
  }
}
ok(MEMO.spot('Format', 'O') === 1 && MEMO.spot('AutoFit Column Width', 'I') === 5 && MEMO.spot('All Borders', 'A') === 0 && MEMO.spot('Bring Forward', 'F') === 6 && MEMO.spot('Fill Color', 'H') === -1, '下線の位置：単語の頭を優先し、なければ最初に出てくる場所');

// 全課題・実務課題：Alt の手順は最後の文字まで覚え方が出て、まとまりの位置が実際の手数と合う
let alts = 0, combos = 0;
for (const [app, D] of [['excel', EX], ['ppt', PT]]) {
  const lists = [];
  for (const it of D.ITEMS) it.variants.forEach((_, vi) => lists.push([it.id + '#' + vi, D.build(it.id, vi, 4242 + vi).keys]));
  for (const cs of D.CASES) D.buildCase(cs.id, 4242).stages.forEach((st, i) => lists.push([cs.id + '/' + (i + 1), st.keys]));
  for (const [id, keys] of lists) {
    const ch = MEMO.chunks(app, keys), evs = KEYS.toEvents(keys, 'jis');
    for (let i = 0; i < keys.length; i++) if (keys[i] === 'Alt') {
      let n = 0; while (/^[A-Z0-9]$/.test(keys[i + 1 + n] || '')) n++;
      const pos = KEYS.strokes(keys.slice(0, i)), c = ch.find(x => x.kind === 'alt' && x.at === pos);
      ok(!!c && c.parts.length === n, app + ' ' + id + ' の Alt → ' + keys.slice(i + 1, i + 1 + n).join(' → ') + ' に、最後の文字まで覚え方がある');
      if (c) { alts++; ok(evs[c.at].altTap && c.parts.every((p, k) => String(evs[c.at + 1 + k].key).toUpperCase() === p.k), app + ' ' + id + ' まとまりの位置が手本の手と合う'); }
    }
    for (const c of ch) {
      ok(c.at + c.n <= evs.length, app + ' ' + id + ' まとまりが手本の長さに収まる');
      if (c.kind === 'combo') { combos++; ok(String(evs[c.at].key).toUpperCase() === c.parts[0].k, app + ' ' + id + ' ' + c.key + ' の位置が手本の手と合う'); }
      for (let s = c.at; s < c.at + c.n; s++) ok(MEMO.at(ch, s) === c, app + ' ' + id + ' ' + s + ' 手目で、そのまとまりの覚え方が選ばれる');
    }
  }
}
ok(alts > 30 && combos > 30, '覚え方が付く手順を確認した（Alt ' + alts + ' 件・組み合わせ ' + combos + ' 件）');

// 表示の中身の例
const c1 = MEMO.chunks('excel', ['Alt', 'H', 'O', 'I'])[0];
ok(c1.parts.map(p => p.k + '=' + p.en).join(' / ') === 'H=Home / O=Format / I=AutoFit Column Width' && c1.at === 0 && c1.n === 4, 'Excel：Alt → H → O → I は Home / Format / AutoFit Column Width');
const c2 = MEMO.chunks('ppt', ['Ctrl+G', 'Alt', 'H', 'G', 'A', 'C']);
ok(c2.length === 2 && c2[0].kind === 'combo' && c2[0].parts[0].en === 'Group' && c2[1].at === 1 && c2[1].parts.map(p => p.en).join('/') === 'Home/Arrange/Align/Center', 'PowerPoint：Ctrl+G のあとの Alt → H → G → A → C');
ok(MEMO.at(c2, 0) === c2[0] && MEMO.at(c2, 3) === c2[1] && MEMO.at(MEMO.chunks('excel', ['Ctrl+Home', 'Ctrl+S']), 0).key === 'Ctrl+S', 'いまの手に合うまとまり（なければ次に出てくるもの）を選ぶ');
ok(MEMO.chunks('excel', ['Ctrl+Shift+Down', 'type:120', 'Enter']).length === 0 && MEMO.at([], 0) === null, '覚え方のない手順では何も出さない');
ok(MEMO.chunks('excel', ['Alt', 'H', 'H'])[0].parts[1].say && MEMO.chunks('excel', ['Alt', 'H', 'H'])[0].parts[1].hl === -1, '英語名に文字がないものは語呂で補う（塗りつぶしの H）');

console.log(`memo: ${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
