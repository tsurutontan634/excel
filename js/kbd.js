/* kbd.js — 画面に出すキーボード図と「どの手・どの指で押すか」の案内 */
(function (root) {
  'use strict';
  function K(code, label, w, sub) { return { code: code, label: label, w: w || 1, sub: sub || '' }; }
  function G(w) { return { gap: w }; }
  function letters(s) { return s.split('').map(function (c) { return K('Key' + c, c); }); }
  function fkeys(a, b) { var o = []; for (var i = a; i <= b; i++) o.push(K('F' + i, 'F' + i)); return o; }

  var F_FULL = [K('Escape', 'Esc'), G(1)].concat(fkeys(1, 4), [G(0.5)], fkeys(5, 8), [G(0.5)], fkeys(9, 12));
  var NAV = [
    [G(3)],
    [K('Insert', 'Ins'), K('Home', 'Home'), K('PageUp', 'PgUp')],
    [K('Delete', 'Del'), K('End', 'End'), K('PageDown', 'PgDn')],
    [G(3)],
    [G(1), K('ArrowUp', '↑'), G(1)],
    [K('ArrowLeft', '←'), K('ArrowDown', '↓'), K('ArrowRight', '→')]
  ];
  var JIS_MAIN = [
    [K('Backquote', '半/全'), K('Digit1', '1', 1, '!'), K('Digit2', '2', 1, '"'), K('Digit3', '3', 1, '#'), K('Digit4', '4', 1, '$'), K('Digit5', '5', 1, '%'), K('Digit6', '6', 1, '&'), K('Digit7', '7', 1, "'"), K('Digit8', '8', 1, '('), K('Digit9', '9', 1, ')'), K('Digit0', '0'), K('Minus', '-', 1, '='), K('Equal', '^', 1, '~'), K('IntlYen', '¥', 1, '|'), K('Backspace', 'BS')],
    [K('Tab', 'Tab', 1.5)].concat(letters('QWERTYUIOP'), [K('BracketLeft', '@', 1, '`'), K('BracketRight', '[', 1, '{'), K('Enter', 'Enter', 1.5)]),
    [K('CapsLock', 'Caps', 1.75)].concat(letters('ASDFGHJKL'), [K('Semicolon', ';', 1, '+'), K('Quote', ':', 1, '*'), K('Backslash', ']', 1, '}'), K('Enter', '', 1.25)]),
    [K('ShiftLeft', 'Shift', 2.25)].concat(letters('ZXCVBNM'), [K('Comma', ',', 1, '<'), K('Period', '.', 1, '>'), K('Slash', '/', 1, '?'), K('IntlRo', 'ろ', 1, '_'), K('ShiftRight', 'Shift', 1.75)])
  ];
  var US_MAIN = [
    [K('Backquote', '`', 1, '~'), K('Digit1', '1', 1, '!'), K('Digit2', '2', 1, '@'), K('Digit3', '3', 1, '#'), K('Digit4', '4', 1, '$'), K('Digit5', '5', 1, '%'), K('Digit6', '6', 1, '^'), K('Digit7', '7', 1, '&'), K('Digit8', '8', 1, '*'), K('Digit9', '9', 1, '('), K('Digit0', '0', 1, ')'), K('Minus', '-', 1, '_'), K('Equal', '=', 1, '+'), K('Backspace', 'BS', 2)],
    [K('Tab', 'Tab', 1.5)].concat(letters('QWERTYUIOP'), [K('BracketLeft', '[', 1, '{'), K('BracketRight', ']', 1, '}'), K('Backslash', '\\', 1.5, '|')]),
    [K('CapsLock', 'Caps', 1.75)].concat(letters('ASDFGHJKL'), [K('Semicolon', ';', 1, ':'), K('Quote', "'", 1, '"'), K('Enter', 'Enter', 2.25)]),
    [K('ShiftLeft', 'Shift', 2.25)].concat(letters('ZXCVBNM'), [K('Comma', ',', 1, '<'), K('Period', '.', 1, '>'), K('Slash', '/', 1, '?'), K('ShiftRight', 'Shift', 2.75)])
  ];
  var BOTTOM = {
    jis: [K('ControlLeft', 'Ctrl', 1.5), K('MetaLeft', 'Win', 1.25), K('AltLeft', 'Alt', 1.25), K('NonConvert', '無変換', 1.25), K('Space', '', 3), K('Convert', '変換', 1.25), K('KanaMode', 'かな', 1.25), K('AltRight', 'Alt', 1.25), K('ContextMenu', '≡', 1), K('ControlRight', 'Ctrl', 1.75)],
    us: [K('ControlLeft', 'Ctrl', 1.5), K('MetaLeft', 'Win', 1.25), K('AltLeft', 'Alt', 1.25), K('Space', '', 6.25), K('AltRight', 'Alt', 1.25), K('ContextMenu', '≡', 1.25), K('ControlRight', 'Ctrl', 2.25)],
    // ノートPC（仮）：左下に Fn があり、矢印キーが右下に並ぶ型。Home / End / PgUp / PgDn は Fn＋矢印
    jisLaptop: [K('ControlLeft', 'Ctrl', 1.25), K('Fn', 'Fn', 1), K('MetaLeft', 'Win', 1), K('AltLeft', 'Alt', 1), K('NonConvert', '無変換', 1), K('Space', '', 2.75), K('Convert', '変換', 1), K('KanaMode', 'かな', 1), K('AltRight', 'Alt', 1), K('ArrowLeft', '←', 1), K('ArrowUp', '↑', 1), K('ArrowDown', '↓', 1), K('ArrowRight', '→', 1)],
    usLaptop: [K('ControlLeft', 'Ctrl', 1.25), K('Fn', 'Fn', 1), K('MetaLeft', 'Win', 1), K('AltLeft', 'Alt', 1.25), K('Space', '', 5.5), K('AltRight', 'Alt', 1), K('ArrowLeft', '←', 1), K('ArrowUp', '↑', 1), K('ArrowDown', '↓', 1), K('ArrowRight', '→', 1)]
  };
  var F_LAPTOP = [K('Escape', 'Esc')].concat(fkeys(1, 12), [K('Delete', 'Del')]).map(function (k) { k.w = 15 / 14; return k; });
  var FN_MAP = { Home: 'ArrowLeft', End: 'ArrowRight', PageUp: 'ArrowUp', PageDown: 'ArrowDown' };

  // model: full（外付け・テンキーなしの並び）/ laptop（Fn＋矢印型・仮）
  function model(layout, kind) {
    var main = layout === 'us' ? US_MAIN : JIS_MAIN;
    if (kind === 'laptop') return { main: [F_LAPTOP].concat(main, [BOTTOM[layout === 'us' ? 'usLaptop' : 'jisLaptop']]), nav: null, fn: FN_MAP };
    return { main: [F_FULL].concat(main, [BOTTOM[layout === 'us' ? 'us' : 'jis']]), nav: NAV, fn: null };
  }

  // ---------- 指の割り当て（タッチタイピングの標準） ----------
  var FINGER = {};
  function F(hand, finger, codes) { codes.split(' ').forEach(function (c) { FINGER[c] = { hand: hand, finger: finger }; }); }
  F('L', '小指', 'Escape Backquote Digit1 Tab KeyQ CapsLock KeyA ShiftLeft KeyZ ControlLeft Fn');
  F('L', '薬指', 'Digit2 KeyW KeyS KeyX MetaLeft');
  F('L', '中指', 'Digit3 KeyE KeyD KeyC');
  F('L', '人差し指', 'Digit4 Digit5 KeyR KeyT KeyF KeyG KeyV KeyB');
  F('L', '親指', 'AltLeft NonConvert');
  F('R', '親指', 'Space Convert KanaMode AltRight');
  F('R', '人差し指', 'Digit6 Digit7 KeyY KeyU KeyH KeyJ KeyN KeyM ArrowLeft');
  F('R', '中指', 'Digit8 KeyI KeyK Comma ArrowDown ArrowUp');
  F('R', '薬指', 'Digit9 KeyO KeyL Period ArrowRight');
  F('R', '小指', 'Digit0 Minus Equal IntlYen Backspace KeyP BracketLeft BracketRight Enter Semicolon Quote Backslash Slash IntlRo ShiftRight ControlRight ContextMenu');
  F('R', '', 'Insert Home PageUp Delete End PageDown F6 F7 F8 F9 F10 F11 F12');
  F('L', '', 'F1 F2 F3 F4 F5');
  var ORDER = ['小指', '薬指', '中指', '人差し指'];

  // 文字 → [押す場所, Shift が要るか]
  var CHARS = {
    jis: { '!': ['Digit1', 1], '"': ['Digit2', 1], '#': ['Digit3', 1], '$': ['Digit4', 1], '%': ['Digit5', 1], '&': ['Digit6', 1], "'": ['Digit7', 1], '(': ['Digit8', 1], ')': ['Digit9', 1], '=': ['Minus', 1], '-': ['Minus', 0], '^': ['Equal', 0], '~': ['Equal', 1], '@': ['BracketLeft', 0], '[': ['BracketRight', 0], ';': ['Semicolon', 0], '+': ['Semicolon', 1], ':': ['Quote', 0], '*': ['Quote', 1], ']': ['Backslash', 0], ',': ['Comma', 0], '<': ['Comma', 1], '.': ['Period', 0], '>': ['Period', 1], '/': ['Slash', 0], '?': ['Slash', 1], '_': ['IntlRo', 1], ' ': ['Space', 0] },
    us: { '!': ['Digit1', 1], '@': ['Digit2', 1], '#': ['Digit3', 1], '$': ['Digit4', 1], '%': ['Digit5', 1], '^': ['Digit6', 1], '&': ['Digit7', 1], '*': ['Digit8', 1], '(': ['Digit9', 1], ')': ['Digit0', 1], '-': ['Minus', 0], '_': ['Minus', 1], '=': ['Equal', 0], '+': ['Equal', 1], '[': ['BracketLeft', 0], ']': ['BracketRight', 0], ';': ['Semicolon', 0], ':': ['Semicolon', 1], "'": ['Quote', 0], '"': ['Quote', 1], ',': ['Comma', 0], '<': ['Comma', 1], '.': ['Period', 0], '>': ['Period', 1], '/': ['Slash', 0], '?': ['Slash', 1], ' ': ['Space', 0] }
  };
  var NAMES = { ControlLeft: 'Ctrl', ShiftLeft: 'Shift', ShiftRight: '右の Shift', AltLeft: 'Alt', Space: 'Space', Enter: 'Enter', Escape: 'Esc', Backspace: 'BackSpace', Delete: 'Delete', Tab: 'Tab', ArrowLeft: '←', ArrowRight: '→', ArrowUp: '↑', ArrowDown: '↓', PageUp: 'PageUp', PageDown: 'PageDown', Home: 'Home', End: 'End', Fn: 'Fn', IntlRo: 'ろ', Backquote: '半角/全角' };
  function nameOf(code, layout, shifted) {
    if (NAMES[code] && !(shifted && code === 'IntlRo')) return NAMES[code];
    if (/^Key[A-Z]$/.test(code)) return code.slice(3);
    if (/^Digit\d$/.test(code) && !shifted) return code.slice(5);
    if (/^F\d+$/.test(code)) return code;
    var rows = layout === 'us' ? US_MAIN : JIS_MAIN;
    for (var i = 0; i < rows.length; i++) for (var j = 0; j < rows[i].length; j++) if (rows[i][j].code === code) return rows[i][j].label + (shifted && rows[i][j].sub ? '（' + rows[i][j].sub + '）' : '');
    return code;
  }

  // 1手ぶんのキー（KEYS.toEvents の1要素）→ どのキーをどの手・指で押すか
  function plan(ev, opts) {
    opts = opts || {};
    var layout = opts.layout || 'jis', md = model(layout, opts.model || 'full'), out = [], note = '';
    function P(code, hand, finger, role) { out.push({ code: code, hand: hand, finger: finger, role: role }); }
    if (!ev) return { presses: [], text: '' };
    if (ev.altTap) { P('AltLeft', 'L', '親指', 'key'); return { presses: out, text: '左手の親指で Alt を「押して離す」（押しっぱなしにしない）' }; }
    var code = ev.code, shift = !!ev.shift, typed = false;
    if (!code && ev.key && CHARS[layout][ev.key]) { code = CHARS[layout][ev.key][0]; shift = shift || !!CHARS[layout][ev.key][1]; typed = true; }
    if (!code) return { presses: [], text: '' };
    var kf = FINGER[code] || { hand: 'R', finger: '' };
    // 修飾キーは左手にまとめる。文字を打つだけの Shift は、反対の手で押す
    var used = {};
    if (ev.ctrl) { P('ControlLeft', 'L', '小指', 'mod'); used['小指'] = 1; }
    if (ev.alt) { P('AltLeft', 'L', '親指', 'mod'); used['親指'] = 1; }
    if (shift) {
      if (!ev.ctrl && !ev.alt && kf.hand === 'L' && (typed || /^(Key|Digit)/.test(code))) P('ShiftRight', 'R', '小指', 'mod');
      else { var sf = used['小指'] ? '薬指' : '小指'; P('ShiftLeft', 'L', sf, 'mod'); used[sf] = 1; }
    }
    var leftBusy = out.some(function (p) { return p.hand === 'L'; });
    if (md.fn && md.fn[code]) {
      note = '（この型のキーボードでは Fn＋' + nameOf(md.fn[code], layout) + ' が ' + nameOf(code, layout) + '）';
      P('Fn', 'L', used['小指'] ? '薬指' : '小指', 'mod'); code = md.fn[code]; kf = FINGER[code]; leftBusy = true;
    }
    var finger = kf.finger;
    if (kf.hand === 'L' && leftBusy && ORDER.indexOf(finger) >= 0) {
      var i = ORDER.indexOf(finger); while (i < ORDER.length - 1 && used[ORDER[i]]) i++; finger = ORDER[i];
    }
    P(code, kf.hand, finger, 'key');
    // 文章にする
    var mods = out.filter(function (p) { return p.role === 'mod'; }), key = out[out.length - 1], text;
    function nm(p) { return nameOf(p.code, layout, p.role === 'key' && shift); }
    function one(p) { return (p.hand === 'L' ? '左手' : '右手') + (p.finger ? 'の' + p.finger : '') + 'で ' + nm(p); }
    if (!mods.length) text = one(key);
    else {
      var first = mods[0], ms = mods.map(function (p, n) { return n === 0 ? one(p) : (p.hand === first.hand ? p.finger + 'で ' + nm(p) : one(p)); }).join('、');
      var sameHand = mods.every(function (p) { return p.hand === key.hand; });
      text = ms + ' を押さえたまま、' + (sameHand ? '同じ手の' + (key.finger || '指') + 'で ' + nm(key) : one(key));
    }
    return { presses: out, text: text + note };
  }

  // ---------- 描画 ----------
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function rowHTML(row) {
    return '<div class="kb-row">' + row.map(function (k) {
      if (k.gap) return '<span class="kg" style="flex:' + k.gap + ' 1 0"></span>';
      return '<span class="kk' + (k.label.length > 2 ? ' sm' : '') + '" data-code="' + k.code + '" style="flex:' + k.w + ' 1 0">' + (k.sub ? '<i>' + esc(k.sub) + '</i>' : '') + '<b>' + esc(k.label) + '</b></span>';
    }).join('') + '</div>';
  }
  function Board(el) { this.el = el; this.sig = ''; }
  Board.prototype.draw = function (layout, kind) {
    var sig = layout + '/' + kind; if (sig === this.sig) return; this.sig = sig;
    var md = model(layout, kind);
    this.el.innerHTML = '<div class="kb' + (md.nav ? '' : ' nonav') + '"><div class="kb-main">' + md.main.map(rowHTML).join('') + '</div>' + (md.nav ? '<div class="kb-nav">' + md.nav.map(rowHTML).join('') + '</div>' : '') + '</div>';
  };
  // presses: plan().presses。押す場所を左手・右手の色で示す
  Board.prototype.mark = function (presses) {
    var el = this.el;
    Array.prototype.forEach.call(el.querySelectorAll('.kk.L, .kk.R'), function (n) { n.classList.remove('L', 'R', 'mod'); });
    (presses || []).forEach(function (p) {
      Array.prototype.forEach.call(el.querySelectorAll('.kk[data-code="' + p.code + '"]'), function (n) { n.classList.add(p.hand); if (p.role === 'mod') n.classList.add('mod'); });
    });
  };
  // 実際に押しているキーを光らせる
  Board.prototype.press = function (code, down) {
    var side = { Control: 'ControlLeft', Shift: 'ShiftLeft', Alt: 'AltLeft' };
    Array.prototype.forEach.call(this.el.querySelectorAll('.kk[data-code="' + (side[code] || code) + '"]'), function (n) { n.classList.toggle('down', !!down); });
  };
  Board.prototype.release = function () { Array.prototype.forEach.call(this.el.querySelectorAll('.kk.down'), function (n) { n.classList.remove('down'); }); };

  root.KBD = { Board: Board, plan: plan, model: model, nameOf: nameOf, CHARS: CHARS };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.KBD;
})(typeof window !== 'undefined' ? window : globalThis);
