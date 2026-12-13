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

// ----- 関数 -----
function fx() {
  const b = new XL.Book();
  b.load([['地域', '店舗', '売上', '目標', '区分'], ['East', '渋谷', 120, 100, 'A'], ['West', '梅田', 80, 100, 'B'], ['East', '新宿', 200, 150, 'A'], ['West', '難波', 150, 150, 'B'], ['East', '池袋', 90, 100, 'B'], ['North', '札幌', '', 50, 'A']], 'A1');
  b.load([['コード', '名前', '単価'], [101, 'りんご', 120], [102, 'みかん', 80], [103, 'ぶどう', 450], [205, 'もも', 300]], 'H1');
  return b;
}
function calc(b, f) { b.setRaw(20, 12, f); return b.val('L20'); }
b = fx();
eq([calc(b, '=IF(C2>=D2,"OK","NG")'), calc(b, '=if(c3>=d3,"OK","NG")'), calc(b, '=IF(C2>1000,1)')], ['OK', 'NG', false], 'IF');
eq([calc(b, '=IF(D2=0,"",C2/D2)'), calc(b, '=IF(1=1,5,1/0)')], [1.2, 5], 'IF は使わない側を計算しない');
eq([calc(b, '=C2/0'), calc(b, '=IFERROR(C2/0,"-")'), calc(b, '=IFERROR(C2/D2,0)'), calc(b, '=IFERROR(VLOOKUP(999,H2:J5,2,FALSE),"なし")')], ['#DIV/0!', '-', 1.2, 'なし'], 'IFERROR');
eq([calc(b, '=AND(C2>100,D2=100)'), calc(b, '=OR(C2>500,D2>500)'), calc(b, '=NOT(C2>100)'), calc(b, '=IF(AND(C2>=D2,E2="A"),"S","-")')], [true, false, false, 'S'], 'AND OR NOT');
eq([calc(b, '=SUMIF(A2:A7,"East",C2:C7)'), calc(b, '=SUMIF(A:A,"west",C:C)'), calc(b, '=SUMIF(C2:C7,">=120")'), calc(b, '=SUMIF(A2:A7,A3,C2:C7)')], [410, 230, 470, 230], 'SUMIF');
eq([calc(b, '=COUNTIF(A2:A7,"East")'), calc(b, '=COUNTIF(C2:C7,">100")'), calc(b, '=COUNTIF(E2:E7,"<>A")'), calc(b, '=COUNTIF(B2:B7,"*谷")'), calc(b, '=COUNTA(C2:C7)'), calc(b, '=COUNTBLANK(C2:C7)')], [3, 3, 3, 1, 5, 1], 'COUNTIF COUNTA');
eq([calc(b, '=SUMIFS(C2:C7,A2:A7,"East",E2:E7,"A")'), calc(b, '=COUNTIFS(A2:A7,"East",C2:C7,">=100")'), calc(b, '=AVERAGEIF(A2:A7,"West",C2:C7)'), calc(b, '=AVERAGEIFS(C2:C7,A2:A7,"East",E2:E7,"A")')], [320, 2, 115, 160], 'SUMIFS COUNTIFS AVERAGEIF');
eq([calc(b, '=VLOOKUP(102,H2:J5,2,FALSE)'), calc(b, '=VLOOKUP(103,$H$2:$J$5,3,0)'), calc(b, '=VLOOKUP(999,H2:J5,2,FALSE)'), calc(b, '=VLOOKUP(150,H2:J5,2)'), calc(b, '=VLOOKUP(102,H2:J5,4,FALSE)')], ['みかん', 450, '#N/A', 'ぶどう', '#REF!'], 'VLOOKUP');
eq([calc(b, '=XLOOKUP(205,H2:H5,I2:I5)'), calc(b, '=XLOOKUP("もも",I2:I5,J2:J5)'), calc(b, '=XLOOKUP(1,H2:H5,I2:I5)'), calc(b, '=XLOOKUP(1,H2:H5,I2:I5,"なし")')], ['もも', 300, '#N/A', 'なし'], 'XLOOKUP');
eq([calc(b, '=MATCH(103,H2:H5,0)'), calc(b, '=INDEX(I2:I5,3)'), calc(b, '=INDEX(H2:J5,2,3)'), calc(b, '=INDEX(J2:J5,MATCH("ぶどう",I2:I5,0))'), calc(b, '=INDEX(H2:J5,9,1)'), calc(b, '=MATCH(7,H2:H5,0)')], [3, 'ぶどう', 80, 450, '#REF!', '#N/A'], 'INDEX MATCH');
eq([calc(b, '=ROUND(2.675,2)'), calc(b, '=ROUND(-2.5,0)'), calc(b, '=ROUNDUP(1234.1,-2)'), calc(b, '=ROUNDDOWN(1299.9,-2)'), calc(b, '=ROUND(1234567/1000,0)'), calc(b, '=ROUNDUP(0.1+0.2,1)'), calc(b, '=INT(-1.5)'), calc(b, '=ABS(-3)'), calc(b, '=MOD(10,3)')], [2.68, -3, 1300, 1200, 1235, 0.3, -2, 3, 1], '丸め');
eq([calc(b, '=B2&"店"'), calc(b, '=A2&"-"&C2'), calc(b, '=LEFT(A2,2)'), calc(b, '=RIGHT(A2,2)'), calc(b, '=MID(A2,2,2)'), calc(b, '=LEN(B2)'), calc(b, '=UPPER(A2)'), calc(b, '=CONCAT(A2,B2)')], ['渋谷店', 'East-120', 'Ea', 'st', 'as', 2, 'EAST', 'East渋谷'], '文字列');
eq([calc(b, '=C2>D2'), calc(b, '=C3<>D3'), calc(b, '=A2="east"'), calc(b, '=1+2=3'), calc(b, '=C2>=120'), calc(b, '=C7=0')], [true, true, true, true, true, true], '比較');
eq([calc(b, '=SUMPRODUCT(C2:C6,D2:D6)'), calc(b, '=MEDIAN(C2:C6)'), calc(b, '=LARGE(C2:C6,2)'), calc(b, '=RANK(C2,C2:C6)'), calc(b, '=MAX(C2:C7)-MIN(C2:C7)')], [81500, 120, 150, 3, 120], 'SUMPRODUCT ほか');
eq([calc(b, '=NOPE(1)'), calc(b, '=SUM(C2:C7'), calc(b, '=IF(')], ['#NAME?', 640, '#VALUE!'], 'エラーと、閉じ忘れカッコの補完');
b = fx(); b.setRaw(20, 1, '=sumif(a2:a7,"East",c2:c7'); eq(b.cell('A20').f, '=SUMIF(A2:A7,"East",C2:C7)', '確定時に大文字化＋カッコ補完（文字列の中はそのまま）');
b = fx(); b.setRaw(21, 1, '=C2/0'); b.setRaw(20, 1, '=SUM(A21,1)'); eq([b.val('A20'), b.display(20, 1)], ['#DIV/0!', '#DIV/0!'], 'エラーは伝わる');
b = fx(); b.setRaw(20, 1, '=C2>D2'); eq(b.display(20, 1), 'TRUE', 'TRUE の表示');
// ----- 矢印でセルを指す（ポイントモード） -----
b = fx(); b.select('F2'); type(b, '='); press(b, 'Left', 'Left', 'Left'); eq([b.edit.text, b.mode, XL.rangeA1(b.pointRange())], ['=C2', 'enter', 'C2'], '= のあと矢印で参照が入る');
type(b, '-'); press(b, 'Left', 'Left'); eq(b.edit.text, '=C2-D2', '演算子のあと、また指せる'); press(b, 'Enter'); eq([b.val('F2'), b.activeA1(), b.cell('F2').f], [20, 'F3', '=C2-D2'], '指して作った数式が確定する');
b = fx(); b.select('D8'); type(b, '=sum('); press(b, 'Up', 'Ctrl+Shift+Up'); eq(b.edit.text, '=sum(D1:D7', 'Ctrl+Shift+矢印で範囲を指す'); press(b, 'Enter'); eq([b.cell('D8').f, b.val('D8')], ['=SUM(D1:D7)', 650], '範囲を指して SUM');
b = fx(); b.select('D8'); type(b, '=sum('); press(b, 'Up', 'Shift+Up', 'Shift+Up'); eq([b.edit.text, XL.rangeA1(b.pointRange())], ['=sum(D5:D7', 'D5:D7'], 'Shift+矢印で範囲を広げる');
b = fx(); b.select('F2'); type(b, '=c2/'); press(b, 'Down', 'Down', 'Left', 'Left', 'F4'); eq(b.edit.text, '=c2/$D$4', '指している参照に F4 で $ が付く'); press(b, 'F4'); eq(b.edit.text, '=c2/D$4', 'F4 をもう一度で行だけ固定');
b = fx(); b.select('F2'); type(b, '=c2'); press(b, 'Right'); eq([b.mode, b.activeA1(), b.cell('F2').f], ['ready', 'G2', '=C2'], '参照を打ち終えたあとの矢印は、確定して移動');
b = fx(); b.select('F2'); type(b, '='); press(b, 'Left'); type(b, '*2'); eq([b.edit.text, b.pointRange()], ['=E2*2', null], '文字を打つと指す動きは終わる');
b = fx(); b.select('F2'); type(b, '=sum('); press(b, 'F2', 'Left'); eq([b.edit.text, b.edit.caret, b.mode], ['=sum(', 4, 'edit'], 'F2 のあとは矢印でカーソルが動く（指さない）');

console.log(`engine: ${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
