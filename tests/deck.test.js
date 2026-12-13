// スライド編集エンジンの単体テスト: node tests/deck.test.js
const PP = require('../js/deck.js');
let pass = 0, fail = 0;
function eq(a, b, msg) { const A = JSON.stringify(a), B = JSON.stringify(b); if (A === B) pass++; else { fail++; console.log('FAIL', msg, '\n  got ', A, '\n  want', B); } }
const SYM = { '[': 'BracketLeft', ']': 'BracketRight', '{': 'BracketLeft', '}': 'BracketRight', '>': 'Period', '<': 'Comma' };
function ev(combo) {
  const parts = combo.split('+').map(s => s.trim()); let key = parts.pop();
  const e = { ctrl: parts.includes('Ctrl'), shift: parts.includes('Shift'), alt: parts.includes('Alt') };
  const map = { Up: 'ArrowUp', Down: 'ArrowDown', Left: 'ArrowLeft', Right: 'ArrowRight', Space: ' ', Esc: 'Escape' };
  key = map[key] || key; e.key = key;
  if (key === ' ') e.code = 'Space';
  else if (/^[a-zA-Z]$/.test(key)) { e.code = 'Key' + key.toUpperCase(); e.key = e.shift ? key.toUpperCase() : key.toLowerCase(); }
  else if (/^\d$/.test(key)) e.code = 'Digit' + key;
  else e.code = SYM[key] || key;
  return e;
}
function press(d, ...combos) { for (const c of combos) { if (c === 'Alt') { d.handleKey({ key: 'Alt', code: 'AltLeft', alt: true }); d.handleKeyUp({ key: 'Alt' }); } else d.handleKey(ev(c)); } }
function type(d, text) { for (const ch of text) d.handleKey({ key: ch, code: /[a-z]/i.test(ch) ? 'Key' + ch.toUpperCase() : /\d/.test(ch) ? 'Digit' + ch : ch === ' ' ? 'Space' : '' }); }
// 3 つの箱（A, B, C）が横に並んだスライド
function three() {
  const d = new PP.Deck();
  const a = d.add({ kind: 'rect', x: 100, y: 100, w: 120, h: 60, text: 'A' });
  const b = d.add({ kind: 'rect', x: 300, y: 140, w: 120, h: 60, text: 'B' });
  const c = d.add({ kind: 'rect', x: 640, y: 200, w: 120, h: 60, text: 'C' });
  return { d, a, b, c };
}
const pos = s => [s.x, s.y, s.w, s.h];
const order = d => d.slide.shapes.map(s => d.plain(s.id)).join('');
let t, d;

// 選択
t = three(); d = t.d;
press(d, 'Tab'); eq(d.sel, [t.a.id], 'Tab で最初（いちばん奥）の図形');
press(d, 'Tab'); eq(d.sel, [t.b.id], 'Tab で次へ');
press(d, 'Shift+Tab'); eq(d.sel, [t.a.id], 'Shift+Tab で戻る');
press(d, 'Shift+Tab'); eq(d.sel, [t.c.id], '先頭から戻ると最後へ回る');
press(d, 'Tab'); eq(d.sel, [t.a.id], '最後の次は最初');
press(d, 'Ctrl+a'); eq(d.sel.length, 3, 'Ctrl+A ですべて');
press(d, 'Esc'); eq(d.sel, [], 'Esc で選択解除');
d.pick(t.b.id); eq(d.sel, [t.b.id], 'クリックで選ぶ');
d.pick(t.c.id, true); eq(d.sel, [t.b.id, t.c.id], 'Shift+クリックで足す');
d.pick(t.b.id, true); eq(d.sel, [t.c.id], 'もう一度 Shift+クリックで外す');
d.pick(null); eq(d.sel, [], '何もないところをクリックで解除');

// 移動・サイズ・回転
t = three(); d = t.d; d.select([t.a.id]);
press(d, 'Right', 'Right', 'Down'); eq(pos(t.a), [112, 106, 120, 60], '矢印で 6pt ずつ');
press(d, 'Ctrl+Left'); eq(pos(t.a), [111, 106, 120, 60], 'Ctrl+矢印で 1pt');
press(d, 'Shift+Right'); eq(pos(t.a), [108, 106, 126, 60], 'Shift+→ で幅が広がる（中心は動かない）');
press(d, 'Shift+Up', 'Shift+Up'); eq(pos(t.a), [108, 100, 126, 72], 'Shift+↑ で高さが増える');
press(d, 'Shift+Left', 'Shift+Down'); eq(pos(t.a), [111, 103, 120, 66], 'Shift+← / ↓ で縮む');
press(d, 'Ctrl+Shift+Right'); eq(t.a.w, 121, 'Ctrl+Shift+矢印で 1pt');
press(d, 'Alt+Right'); eq(t.a.rot, 15, 'Alt+→ で 15 度'); press(d, 'Alt+Left', 'Alt+Left'); eq(t.a.rot, 345, 'Alt+← で逆回り');
press(d, 'Ctrl+z'); eq(d.shape(t.a.id).rot, 0, '元に戻す（1 回）');
press(d, 'Ctrl+y'); eq(d.shape(t.a.id).rot, 345, 'やり直し');
t = three(); d = t.d; press(d, 'Right'); eq([pos(t.a), d.toast && /先に図形/.test(d.toast.text)], [[100, 100, 120, 60], true], '何も選んでいないと動かない');

// 複製・コピー・削除
t = three(); d = t.d; d.select([t.a.id]);
press(d, 'Ctrl+d'); eq([d.slide.shapes.length, pos(d.shape(d.sel[0]))], [4, [118, 118, 120, 60]], 'Ctrl+D で少しずれた複製');
press(d, 'Right', 'Right', 'Up', 'Up', 'Up'); press(d, 'Ctrl+d'); eq(pos(d.shape(d.sel[0])), [160, 100, 120, 60], '動かしてからもう一度 Ctrl+D で同じ間隔');
press(d, 'Ctrl+d'); eq(pos(d.shape(d.sel[0])), [190, 100, 120, 60], '続けても同じ間隔');
press(d, 'Delete'); eq([d.slide.shapes.length, d.sel], [5, []], 'Delete で消える');
t = three(); d = t.d; d.select([t.b.id]); press(d, 'Ctrl+c', 'Ctrl+v'); eq([d.slide.shapes.length, pos(d.shape(d.sel[0]))], [4, [318, 158, 120, 60]], 'コピーして貼り付け');
press(d, 'Ctrl+v'); eq(pos(d.shape(d.sel[0])), [336, 176, 120, 60], '続けて貼るとさらにずれる');
t = three(); d = t.d; d.select([t.b.id]); press(d, 'Ctrl+x'); eq(d.slide.shapes.length, 2, '切り取り'); press(d, 'Ctrl+m', 'Ctrl+v');
eq([d.cur, d.slide.shapes.length, pos(d.shape(d.sel[0]))], [1, 3, [300, 140, 120, 60]], '別のスライドには同じ位置に貼られる');

// 書式
t = three(); d = t.d; d.select([t.a.id]);
press(d, 'Ctrl+b', 'Ctrl+i'); eq([t.a.st.b, t.a.st.i], [true, true], '太字・斜体'); press(d, 'Ctrl+b'); eq(t.a.st.b, undefined, '太字を外す');
press(d, 'Ctrl+Shift+>'); eq(t.a.st.size, 20, '文字を大きく'); press(d, 'Ctrl+Shift+<', 'Ctrl+Shift+<'); eq(t.a.st.size, 16, '文字を小さく');
press(d, 'Ctrl+r'); eq(t.a.st.al, 'r', '右揃え'); press(d, 'Ctrl+l'); eq(t.a.st.al, 'l', '左揃え'); press(d, 'Ctrl+e'); eq(t.a.st.al, 'c', '中央揃え');
t.a.st.fill = '#ffd966'; press(d, 'Ctrl+Shift+c'); d.select([t.b.id, t.c.id]); press(d, 'Ctrl+Shift+v');
eq([t.b.st.fill, t.c.st.fill, t.c.st.i], ['#ffd966', '#ffd966', true], '書式のコピー / 貼り付け');

// グループ
t = three(); d = t.d; d.select([t.a.id, t.c.id]); press(d, 'Ctrl+g');
eq([!!t.a.g, t.a.g === t.c.g, order(d), d.units().length], [true, true, 'BAC', 2], 'グループ化（手前の図形の位置にまとまる）');
d.select([]); press(d, 'Tab', 'Tab'); eq(d.sel.length, 2, 'Tab でグループごと選ばれる');
d.pick(t.a.id); eq(d.sel.length, 2, 'クリックでもグループごと');
press(d, 'Right'); eq([t.a.x, t.c.x], [106, 646], 'グループごと動く');
press(d, 'Ctrl+Shift+g'); eq([t.a.g, t.c.g, d.sel.length], [null, null, 2], 'グループ解除');
press(d, 'Ctrl+Shift+g'); eq(/グループ/.test(d.toast.text), true, 'グループでないものは解除できない');
t = three(); d = t.d; d.select([t.a.id]); press(d, 'Ctrl+g'); eq([t.a.g, /2 つ以上/.test(d.toast.text)], [null, true], '1 つではグループにできない');

// 重なり順
t = three(); d = t.d; d.select([t.a.id]);
press(d, 'Ctrl+]'); eq(order(d), 'BAC', 'Ctrl+] で 1 つ前面へ');
press(d, 'Ctrl+['); eq(order(d), 'ABC', 'Ctrl+[ で 1 つ背面へ');
press(d, 'Ctrl+Shift+]'); eq(order(d), 'BCA', 'Ctrl+Shift+] で最前面');
press(d, 'Ctrl+Shift+['); eq(order(d), 'ABC', 'Ctrl+Shift+[ で最背面');
d.handleKey({ ctrl: true, shift: true, key: '}', code: 'Backslash' }); eq(order(d), 'BCA', 'JIS 配列の ] の位置（code が違っても key で判定）');

// 配置（Alt → H → G → A → …）
t = three(); d = t.d; d.select([t.a.id, t.b.id, t.c.id]);
press(d, 'Alt', 'h', 'g', 'a', 't'); eq([t.a.y, t.b.y, t.c.y, d.keytip], [100, 100, 100, null], '上揃え');
press(d, 'Alt', 'h', 'g', 'a', 'h'); eq([t.a.x, t.b.x, t.c.x], [100, 370, 640], '左右に整列（すき間が同じ）');
press(d, 'Alt', 'h', 'g', 'a', 'l'); eq([t.a.x, t.b.x, t.c.x], [100, 100, 100], '左揃え');
t = three(); d = t.d; d.select([t.a.id, t.b.id, t.c.id]);
press(d, 'Alt', 'h', 'g', 'a', 'm'); eq([t.a.y, t.b.y, t.c.y], [150, 150, 150], '上下中央揃え（選んだ図形の範囲の中央）');
press(d, 'Alt', 'h', 'g', 'a', 'r'); eq([t.a.x, t.b.x, t.c.x], [640, 640, 640], '右揃え');
t = three(); d = t.d; d.select([t.a.id, t.b.id, t.c.id]); press(d, 'Alt', 'h', 'g', 'a', 'b', 'Alt', 'h', 'g', 'a', 'c'); eq([t.a.y, t.b.y, t.a.x, t.c.x], [200, 200, 370, 370], '下揃え・左右中央揃え');
t = three(); d = t.d; d.select([t.a.id]); press(d, 'Alt', 'h', 'g', 'a', 'c'); eq(t.a.x, 420, '1 つだけならスライドの中央');
press(d, 'Alt', 'h', 'g', 'a', 'm'); eq(t.a.y, 240, '1 つだけならスライドの上下中央');
t = three(); d = t.d; d.select([t.a.id, t.b.id]); press(d, 'Alt', 'h', 'g', 'a', 'h'); eq([/3 つ以上/.test(d.toast.text), t.b.x], [true, 300], '2 つでは等間隔にできない');
t = three(); d = t.d; t.a.y = 100; t.b.y = 150; t.c.y = 400; d.select([t.a.id, t.b.id, t.c.id]); press(d, 'Alt', 'h', 'g', 'a', 'v'); eq([t.a.y, t.b.y, t.c.y], [100, 250, 400], '上下に整列');
// キーヒントの途中
t = three(); d = t.d; d.select([t.a.id, t.b.id]);
press(d, 'Alt'); eq(d.keytip && d.keytip.tab, null, 'Alt でキーヒント');
press(d, 'h', 'g'); eq(d.keytip.menu.label, '配置', 'G で配置メニュー');
press(d, 'a'); eq(d.keytip.sub.label, '配置', 'A でサブメニュー');
press(d, 'Esc'); eq([d.keytip.sub, !!d.keytip.menu], [null, true], 'Esc で 1 段戻る');
press(d, 'g'); eq([d.keytip, !!t.a.g], [null, true], 'Alt, H, G, G でグループ化');
press(d, 'Alt', 'h', 'g', 'u'); eq(t.a.g, null, 'Alt, H, G, U でグループ解除');
d.select([t.a.id]); press(d, 'Alt', 'h', 'g', 'r'); eq(order(d), 'BCA', 'Alt, H, G, R で最前面'); press(d, 'Alt', 'h', 'g', 'k'); eq(order(d), 'ABC', 'Alt, H, G, K で最背面');
press(d, 'Alt', 'h', '1'); eq(t.a.st.b, true, 'Alt, H, 1 で太字');
press(d, 'Alt', 'h', 'a', 'r'); eq(t.a.st.al, 'r', '2 文字のキーヒント（AR = 右揃え）');
press(d, 'Alt+h'); eq(d.keytip && d.keytip.tab, 'home', 'Alt を押したまま H でも入れる'); press(d, 'Esc', 'Esc', 'Esc'); eq(d.keytip, null, 'Esc で抜ける');

// 文字
t = three(); d = t.d; d.select([t.a.id]);
press(d, 'Enter'); eq([d.mode, d.edit.all], ['text', true], 'Enter で文字を全部選んで編集');
type(d, 'Plan'); eq([d.plain(t.a.id), d.edit.o], ['Plan', 4], '打つと置き換わる');
press(d, 'Esc'); eq([d.mode, d.sel], ['ready', [t.a.id]], 'Esc で図形の選択に戻る');
press(d, 'F2'); eq([d.mode, d.edit.all], ['text', true], 'F2 でも文字の編集に入る'); press(d, 'End'); type(d, ' B'); eq(d.plain(t.a.id), 'Plan B', 'End で選択を外して末尾に続ける');
press(d, 'Backspace', 'Left', 'Left', 'Delete'); eq(d.plain(t.a.id), 'Pla ', 'BS / Delete');
press(d, 'Esc', 'Ctrl+z'); eq(d.plain(t.a.id), 'Plan ', 'カーソルを動かしたあとの打ち込みは別の 1 回'); press(d, 'Ctrl+z'); eq(d.plain(t.a.id), 'Plan', '続けて打った分はまとめて 1 回で戻る'); press(d, 'Ctrl+z'); eq(d.plain(t.a.id), 'A', 'その前も戻る');
t = three(); d = t.d; d.select([t.b.id]); type(d, 'x'); eq([d.mode, d.plain(t.b.id)], ['text', 'Bx'], '選んだまま打ち始めると末尾に入る');
press(d, 'Ctrl+b'); eq([t.b.st.b, d.mode], [true, 'text'], '編集中の Ctrl+B');
press(d, 'Ctrl+d'); eq([d.slide.shapes.length, /Esc/.test(d.toast.text)], [3, true], '編集中は複製できない（Esc してから）');
// プレースホルダーと箇条書き
d = new PP.Deck(); d.slides = []; d.addSlide('', ''); d.cur = 0;
press(d, 'Ctrl+Enter'); eq([d.mode, d.shape(d.edit.id).kind], ['text', 'title'], 'Ctrl+Enter でタイトルへ');
type(d, 'Agenda'); press(d, 'Ctrl+Enter'); eq(d.shape(d.edit.id).kind, 'body', 'もう一度で本文へ');
type(d, 'one'); press(d, 'Enter'); type(d, 'two'); press(d, 'Enter', 'Tab'); type(d, 'sub');
let body = d.slide.shapes[1];
eq(body.text.map(p => p.lv + p.t), ['0one', '0two', '1sub'], 'Enter で次の行、行頭の Tab でレベルを下げる');
press(d, 'Enter'); eq(body.text[3].lv, 1, '次の行は同じレベル'); press(d, 'Shift+Tab'); eq(body.text[3].lv, 0, 'Shift+Tab でレベルを上げる'); type(d, 'three');
press(d, 'Alt+Shift+Right'); eq(body.text[3].lv, 1, 'Alt+Shift+→ は行の途中でも効く'); press(d, 'Alt+Shift+Left'); eq(body.text[3].lv, 0, 'Alt+Shift+←');
press(d, 'Alt+Shift+Up'); eq(body.text.map(p => p.t), ['one', 'two', 'three', 'sub'], 'Alt+Shift+↑ で行を上へ'); press(d, 'Alt+Shift+Down'); eq(body.text.map(p => p.t), ['one', 'two', 'sub', 'three'], 'Alt+Shift+↓ で行を下へ');
press(d, 'Ctrl+Enter'); eq([d.slides.length, d.cur, d.shape(d.edit.id).kind], [2, 1, 'title'], '最後のプレースホルダーで Ctrl+Enter → 新しいスライドのタイトル');
type(d, 'Next'); eq(d.plain(d.slide.shapes[0].id), 'Next', '新しいスライドにそのまま打てる');

// スライド
t = three(); d = t.d;
press(d, 'Ctrl+m'); eq([d.slides.length, d.cur, d.slide.shapes.map(s => s.kind)], [2, 1, ['title', 'body']], 'Ctrl+M で新しいスライド');
press(d, 'PageUp'); eq(d.cur, 0, 'PageUp'); press(d, 'PageDown', 'PageDown'); eq(d.cur, 1, 'PageDown（端で止まる）');
press(d, 'PageUp', 'Ctrl+Shift+d'); eq([d.slides.length, d.cur, d.slide.shapes.length, d.slide.shapes[0].id !== t.a.id], [3, 1, 3, true], 'Ctrl+Shift+D でスライドを複製');
press(d, 'Ctrl+z'); eq([d.slides.length, d.cur], [2, 0], 'スライドの複製を戻す');
press(d, 'Ctrl+s'); eq([d.saved, d.saveCount], [true, 1], '保存'); d.select([t.a.id]); press(d, 'Right'); eq(d.saved, false, '変更すると未保存になる');
press(d, 'Alt+F9'); eq(d.guides, true, 'Alt+F9 でガイド'); press(d, 'Shift+F9'); eq(d.grid, true, 'Shift+F9 でグリッド線');

// スライドショー
d = new PP.Deck(); d.slides = []; ['a', 'b', 'c', 'd'].forEach(x => d.addSlide(x, x)); d.cur = 2;
press(d, 'Shift+F5'); eq(d.show.idx, 2, 'Shift+F5 で今のスライドから'); press(d, 'Esc'); eq([d.show, d.cur], [null, 2], 'Esc で終了');
press(d, 'F5'); eq(d.show.idx, 0, 'F5 で最初から');
press(d, 'Enter', 'Space', 'n'); eq(d.show.idx, 3, 'Enter / Space / N で次へ'); press(d, 'p', 'Left'); eq(d.show.idx, 1, 'P / ← で前へ');
press(d, '4', 'Enter'); eq(d.show.idx, 3, '番号 + Enter でそのスライドへ'); press(d, '1', '2', 'Enter'); eq(d.show.idx, 3, '範囲外の番号は最後のスライド');
press(d, '2', 'Enter', 'b'); eq([d.show.idx, d.show.black], [1, 'b'], 'B で黒い画面'); press(d, 'b'); eq([d.show.idx, d.show.black], [1, null], 'もう一度で戻る');
press(d, 'w'); eq(d.show.black, 'w', 'W で白い画面'); press(d, 'Space'); eq([d.show.idx, d.show.black], [1, null], '白い画面からはどのキーでも戻る（進まない）');
press(d, 'End', 'Right'); eq(d.show.end, true, '最後の次は終了の画面'); press(d, 'Right'); eq([d.show, d.cur], [null, 3], 'もう一度で編集画面に戻る');
press(d, 'F5', 'n', 'n', 'Esc'); eq(d.cur, 2, 'Esc で抜けると、見ていたスライドが開く');
press(d, 'F5'); press(d, 'Alt'); eq(d.keytip, null, 'スライドショー中は Alt でキーヒントを出さない'); press(d, 'Esc');
press(d, 'Alt', 's', 'b'); eq(d.show && d.show.idx, 0, 'Alt, S, B で最初から'); press(d, 'Esc'); d.go(2); press(d, 'Alt', 's', 'c'); eq(d.show && d.show.idx, 2, 'Alt, S, C で現在のスライドから');

console.log(`deck: ${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
