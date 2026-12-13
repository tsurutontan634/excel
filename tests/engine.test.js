// エンジン単体テスト: node tests/engine.test.js
const XL = require('../js/sheet.js');
let pass = 0, fail = 0;
function eq(a, b, msg) { const A = JSON.stringify(a), B = JSON.stringify(b); if (A === B) pass++; else { fail++; console.log('FAIL', msg, '\n  got ', A, '\n  want', B); } }
const SHIFTED = { '!': 'Digit1', '%': 'Digit5', '$': 'Digit4', '+': 'Semicolon', '&': 'Digit6', '_': 'IntlRo', '=': 'Minus', '~': 'Equal', '(': 'Digit8' };
function ev(combo) {
  const parts = combo.split('+').map(s => s.trim()); let key = parts.pop(); if (key === '') { key = '+'; parts.pop(); }
  const e = { ctrl: parts.includes('Ctrl'), shift: parts.includes('Shift'), alt: parts.includes('Alt') };
  const map = { Up: 'ArrowUp', Down: 'ArrowDown', Left: 'ArrowLeft', Right: 'ArrowRight', Space: ' ', Esc: 'Escape' };
  key = map[key] || key;
  e.key = key;
  if (key === ' ') e.code = 'Space';
  else if (/^[a-zA-Z]$/.test(key)) { e.code = 'Key' + key.toUpperCase(); e.key = e.shift ? key.toUpperCase() : key.toLowerCase(); }
  else if (/^\d$/.test(key)) e.code = 'Digit' + key;
  else if (SHIFTED[key]) e.code = SHIFTED[key];
  else e.code = key;
  return e;
}
function press(b, ...combos) { for (const c of combos) { if (c === 'Alt') { b.handleKey({ key: 'Alt', code: 'AltLeft', alt: true }); b.handleKeyUp({ key: 'Alt' }); } else b.handleKey(ev(c)); } }
function type(b, text) { for (const ch of text) b.handleKey({ key: ch, code: /[a-z]/i.test(ch) ? 'Key' + ch.toUpperCase() : /\d/.test(ch) ? 'Digit' + ch : '' }); }
function table() {
  const b = new XL.Book();
  b.load([['店舗', '4月', '5月', '6月', '合計'], ['渋谷', 100, 110, 120, '=C3+D3+E3'], ['新宿', 200, 210, 220, ''], ['池袋', 300, 310, 320, ''], ['横浜', 400, 410, 420, '']], 'B2');
  b.select('B2');
  return b;
}
let b;

// 移動
b = table(); press(b, 'Ctrl+Down'); eq(b.activeA1(), 'B6', 'ctrl down');
press(b, 'Ctrl+Down'); eq(b.activeA1(), 'B1048576', 'ctrl down to bottom');
press(b, 'Ctrl+Up'); eq(b.activeA1(), 'B6', 'ctrl up back');
press(b, 'Ctrl+Right'); eq(b.activeA1(), 'E6', 'ctrl right (F6 empty)');
press(b, 'Ctrl+Home'); eq(b.activeA1(), 'A1', 'ctrl home');
// 選択
b = table(); b.select('C3'); press(b, 'Ctrl+Shift+Down'); eq(b.selA1(), 'C3:C6', 'ctrl shift down');
press(b, 'Ctrl+Shift+Right'); eq(b.selA1(), 'C3:E6', 'ctrl shift right');
press(b, 'Shift+Left'); eq(b.selA1(), 'C3:D6', 'shift left shrinks');
b = table(); b.select('D4'); press(b, 'Ctrl+a'); eq(b.selA1(), 'B2:F6', 'ctrl a region');
press(b, 'Ctrl+a'); eq([b.sh.sel.fullRow, b.sh.sel.fullCol], [true, true], 'ctrl a twice = all');
b = table(); b.select('D4'); press(b, 'Ctrl+Space'); eq([b.sh.sel.fullCol, b.sh.sel.c1, b.sh.sel.c2], [true, 4, 4], 'col select');
press(b, 'Shift+Right'); eq([b.sh.sel.c1, b.sh.sel.c2, b.sh.sel.r2], [4, 5, XL.MAXR], 'col extend');
b = table(); b.select('D4'); press(b, 'Shift+Space'); eq([b.sh.sel.fullRow, b.sh.sel.r1, b.sh.sel.r2], [true, 4, 4], 'row select');
press(b, 'Shift+Down', 'Shift+Down'); eq([b.sh.sel.r1, b.sh.sel.r2], [4, 6], 'row extend');
// 行挿入・削除と数式
b = table(); b.load([['合計', '=SUM(C3:C6)']], 'B7'); eq(b.val('C7'), 1000, 'sum');
b.select('D4'); press(b, 'Shift+Space', 'Ctrl+Shift++'); eq(b.val('B4'), '', 'inserted row empty'); eq(b.val('B5'), '新宿', 'shifted down');
eq(b.cell('C8').f, '=SUM(C3:C7)', 'sum range grew'); eq(b.val('C8'), 1000, 'sum same');
press(b, 'F4'); eq(b.val('B6'), '新宿', 'F4 repeats insert');
press(b, 'Ctrl+z'); eq(b.val('B5'), '新宿', 'undo'); press(b, 'Ctrl+y'); eq(b.val('B6'), '新宿', 'redo');
press(b, 'Ctrl+-'); eq(b.val('B5'), '新宿', 'delete row');
b = table(); b.select('D4'); press(b, 'Ctrl+Space', 'Ctrl+-'); eq(b.val('D2'), '6月', 'delete col'); eq(b.cell('E3').f, '=C3+#REF!+D3', 'ref broken');
// 編集
b = table(); b.select('C3'); press(b, 'F2'); type(b, '0'); press(b, 'Enter'); eq([b.val('C3'), b.activeA1()], [1000, 'C4'], 'F2 append');
b = table(); b.select('C8'); type(b, '12'); press(b, 'Tab'); type(b, '15'); press(b, 'Tab'); type(b, '18'); press(b, 'Enter');
eq([b.val('C8'), b.val('D8'), b.val('E8'), b.activeA1()], [12, 15, 18, 'C9'], 'tab tab enter returns');
b = table(); b.select('C3'); type(b, '999'); press(b, 'Esc'); eq([b.val('C3'), b.mode], [100, 'ready'], 'esc cancels');
b = table(); b.select('C3:C6'); press(b, 'Delete'); eq(b.val('C4'), '', 'delete'); press(b, 'Ctrl+z'); eq(b.val('C4'), 200, 'undo delete');
b = table(); b.select('H3:H5'); type(b, '0'); press(b, 'Ctrl+Enter'); eq([b.val('H3'), b.val('H5'), b.selA1()], [0, 0, 'H3:H5'], 'ctrl enter');
// コピー
b = table(); b.select('C3:C5'); press(b, 'Ctrl+c', 'Right', 'Right', 'Right', 'Right', 'Right', 'Ctrl+v'); eq([b.val('H3'), b.val('H5'), b.selA1()], [100, 300, 'H3:H5'], 'copy paste');
b = table(); b.select('C3:C5'); press(b, 'Ctrl+x', 'Right', 'Right', 'Right', 'Right', 'Right', 'Ctrl+v'); eq([b.val('H4'), b.val('C4'), b.clip], [200, '', null], 'cut paste');
b = table(); b.select('F3:F6'); press(b, 'Ctrl+d'); eq([b.cell('F6').f, b.val('F6')], ['=C6+D6+E6', 1230], 'fill down');
b = table(); b.load([['計', '=SUM(C3:C6)']], 'B7'); b.select('C7:E7'); press(b, 'Ctrl+r'); eq([b.cell('E7').f, b.val('E7')], ['=SUM(E3:E6)', 1080], 'fill right');
b = table(); b.select('F3'); press(b, 'Ctrl+c'); b.select('H3'); press(b, 'Ctrl+Alt+v'); eq(b.dialog.type, 'pasteSpecial', 'paste special opens');
press(b, 'v', 'Enter'); eq([b.cell('H3').f, b.val('H3')], [undefined, 330], 'paste values');
// 書式
b = table(); b.select('B2:F2'); press(b, 'Ctrl+b'); eq(b.cell('D2').fmt.b, true, 'bold'); press(b, 'Ctrl+b'); eq(!!(b.cell('D2').fmt || {}).b, false, 'unbold');
b = table(); b.select('C3:E6'); press(b, 'Ctrl+Shift+!'); eq(b.cell('C3').fmt.nf, 'comma', 'comma'); b.cell('C3').v = 12345; eq(b.display(3, 3), '12,345', 'comma display');
press(b, 'Ctrl+Shift+%'); eq(b.display(4, 3), '20000%', 'percent');
press(b, 'Ctrl+Shift+&'); eq([b.cell('C3').fmt.bd, b.cell('E6').fmt.bd, b.cell('D4').fmt.bd], [{ t: 1, l: 1 }, { b: 1, r: 1 }, undefined], 'outline');
press(b, 'Ctrl+Shift+_'); eq(b.cell('C3').fmt.bd, undefined, 'no border');
press(b, 'Ctrl+1'); eq(b.dialog.type, 'format', 'format dialog'); press(b, 'Up', 'Enter'); eq(b.cell('C4').fmt.nf, 'currency', 'currency via dialog');
// Alt
b = table(); b.select('B2:F6'); press(b, 'Alt', 'h', 'b', 'a'); eq([b.cell('D4').fmt.bd, b.keytip], [{ t: 1, b: 1, l: 1, r: 1 }, null], 'alt h b a');
b = table(); b.sh.colW[2] = 20; b.select('B2'); press(b, 'Alt', 'h', 'o', 'i'); eq(b.sh.colW[2] > 30, true, 'autofit');
b = table(); b.select('C3'); press(b, 'Alt', 'w', 'f', 'f'); eq(b.sh.freeze, { r: 2, c: 2 }, 'freeze');
press(b, 'Alt', 'w', 'v', 'g'); eq(b.sh.gridlines, false, 'gridlines');
b = table(); b.select('B2:F2'); press(b, 'Alt', 'h', 'a', 'c'); eq(b.cell('C2').fmt.al, 'c', 'center');
b = table(); b.select('B2:F2'); press(b, 'Alt', 'h', 'h'); eq(b.dialog.type, 'palette', 'palette'); press(b, 'Right', 'Right', 'Enter'); eq(b.cell('C2').fmt.fill, '#bdd7ee', 'fill');
b.select('B4'); press(b, 'F4'); eq(b.cell('B4').fmt.fill, '#bdd7ee', 'F4 repeat fill');
b = table(); b.select('D4'); press(b, 'Alt', 'a', 's', 'd'); eq([b.val('B3'), b.val('B6'), b.val('B2')], ['横浜', '渋谷', '店舗'], 'sort desc');
b = table(); b.select('D4'); press(b, 'Ctrl+Shift+l'); eq(b.sh.filter, { r: 2, c1: 2, c2: 6, r2: 6 }, 'filter');
b = table(); press(b, 'Alt', 'h', 'o', 'r'); type(b, 'PL'); press(b, 'Enter'); eq(b.sh.name, 'PL', 'rename');
b = table(); b.handleKey({ key: 'Alt', code: 'AltLeft', alt: true }); b.handleKey({ key: 'h', code: 'KeyH', alt: true }); b.handleKeyUp({ key: 'Alt' }); eq(b.keytip && b.keytip.tab, 'home', 'alt+h held'); press(b, 'Esc', 'Esc'); eq(b.keytip, null, 'esc exits keytip');
// 数式
b = table(); b.load([['計']], 'B7'); b.select('C7'); press(b, 'Alt+Shift+='); eq(b.edit.text, '=SUM(C3:C6)', 'autosum'); press(b, 'Enter'); eq(b.val('C7'), 1000, 'autosum value');
b = table(); b.load([['計']], 'B7'); b.select('C7:E7'); press(b, 'Alt+Shift+='); eq([b.val('C7'), b.val('E7'), b.mode], [1000, 1080, 'ready'], 'autosum multi');
b = table(); b.load([['=C3/C6']], 'H3'); b.select('H3'); press(b, 'F2', 'F4', 'Enter'); eq(b.cell('H3').f, '=C3/$C$6', 'F4 abs');
// シート・非表示
b = table(); press(b, 'Shift+F11'); eq([b.sheets.length, b.sh.name], [2, 'Sheet2'], 'new sheet'); press(b, 'Ctrl+PageDown'); eq(b.sh.name, 'Sheet1', 'next sheet');
b = table(); b.select('B3:B4'); press(b, 'Ctrl+9'); eq(Object.keys(b.sh.hiddenRows), ['3', '4'], 'hide rows'); b.select('B2'); press(b, 'Down'); eq(b.activeA1(), 'B5', 'skip hidden');
b.select('B2:B5'); press(b, 'Ctrl+Shift+('); eq(Object.keys(b.sh.hiddenRows), [], 'unhide');
b = table(); press(b, 'Ctrl+s'); eq(b.saveCount, 1, 'save');
// スクロール
b = new XL.Book(); const rows = []; for (let i = 0; i < 80; i++) rows.push(['x' + i, i]); b.load(rows, 'A1'); b.select('A1'); press(b, 'Ctrl+Down'); eq([b.activeA1(), b.sh.scrollR], ['A80', 63], 'scroll on jump');

console.log(`engine: ${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
