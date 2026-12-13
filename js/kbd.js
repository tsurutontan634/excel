/* kbd.js — 画面に出すキーボード図と「どの手・どの指で押すか」の案内 */
(function (root) {
  'use strict';
  function K(code, label, w, sub, cls) { return { code: code, label: label, w: w || 1, sub: sub || '', cls: cls || '' }; }
  function G(w) { return { gap: w }; }
  function ST(a, b, w) { return { stack: [a, b], w: w || 1 }; }   // 上下に半分ずつ重なる 2 キー（ノートPCの ↑↓）
  function letters(s) { return s.split('').map(function (c) { return K('Key' + c, c); }); }
  function fkeys(a, b) { var o = []; for (var i = a; i <= b; i++) o.push(K('F' + i, 'F' + i)); return o; }

  // --- 外付け（フルサイズ）：文字キー / 矢印と Home の島 / テンキー ---
  var F_FULL = [K('Escape', 'Esc'), G(1)].concat(fkeys(1, 4), [G(0.5)], fkeys(5, 8), [G(0.5)], fkeys(9, 12));
  var NAV = [
    [K('PrintScreen', 'PrtSc', 1, '', 'dimk'), K('ScrollLock', 'ScrLk', 1, '', 'dimk'), K('Pause', 'Pause', 1, '', 'dimk')],
    [K('Insert', 'Ins'), K('Home', 'Home'), K('PageUp', 'PgUp')],
    [K('Delete', 'Del'), K('End', 'End'), K('PageDown', 'PgDn')],
    [G(3)],
    [G(1), K('ArrowUp', '↑'), G(1)],
    [K('ArrowLeft', '←'), K('ArrowDown', '↓'), K('ArrowRight', '→')]
  ];
  function np(n) { return K('Numpad' + n, String(n)); }
  var NUM = [
    [K('AudioVolumeMute', '', 1, '', 'dimk'), K('AudioVolumeDown', '', 1, '', 'dimk'), K('AudioVolumeUp', '', 1, '', 'dimk'), K('LaunchApp2', '', 1, '', 'dimk')],
    [K('NumLock', 'Num'), K('NumpadDivide', '/'), K('NumpadMultiply', '*'), K('NumpadSubtract', '-')],
    [np(7), np(8), np(9), K('NumpadAdd', '+', 1, '', 'jt')],
    [np(4), np(5), np(6), K('NumpadAdd', '', 1, '', 'jb')],
    [np(1), np(2), np(3), K('NumpadEnter', 'Ent', 1, '', 'jt')],
    [K('Numpad0', '0', 2), K('NumpadDecimal', '.'), K('NumpadEnter', '', 1, '', 'jb')]
  ];
  // first: 数字の段の左端のキーに書いてある文字（外付けは「E/J」、ノートPCは「半/全」。どちらも 半角/全角）
  function jisMain(first) {
    return [
      [K('Backquote', first), K('Digit1', '1', 1, '!'), K('Digit2', '2', 1, '"'), K('Digit3', '3', 1, '#'), K('Digit4', '4', 1, '$'), K('Digit5', '5', 1, '%'), K('Digit6', '6', 1, '&'), K('Digit7', '7', 1, "'"), K('Digit8', '8', 1, '('), K('Digit9', '9', 1, ')'), K('Digit0', '0'), K('Minus', '-', 1, '='), K('Equal', '^', 1, '~'), K('IntlYen', '¥', 1, '|'), K('Backspace', 'BS')],
      [K('Tab', 'Tab', 1.5)].concat(letters('QWERTYUIOP'), [K('BracketLeft', '@', 1, '`'), K('BracketRight', '[', 1, '{'), K('Enter', 'Enter', 1.5)]),
      [K('CapsLock', 'Caps', 1.75)].concat(letters('ASDFGHJKL'), [K('Semicolon', ';', 1, '+'), K('Quote', ':', 1, '*'), K('Backslash', ']', 1, '}'), K('Enter', '', 1.25)]),
      [K('ShiftLeft', 'Shift', 2.25)].concat(letters('ZXCVBNM'), [K('Comma', ',', 1, '<'), K('Period', '.', 1, '>'), K('Slash', '/', 1, '?'), K('IntlRo', '\\', 1, '_'), K('ShiftRight', 'Shift', 1.75)])
    ];
  }
  var JIS_MAIN = jisMain('半/全'), JIS_FULL = jisMain('E/J');
  var US_MAIN = [
    [K('Backquote', '`', 1, '~'), K('Digit1', '1', 1, '!'), K('Digit2', '2', 1, '@'), K('Digit3', '3', 1, '#'), K('Digit4', '4', 1, '$'), K('Digit5', '5', 1, '%'), K('Digit6', '6', 1, '^'), K('Digit7', '7', 1, '&'), K('Digit8', '8', 1, '*'), K('Digit9', '9', 1, '('), K('Digit0', '0', 1, ')'), K('Minus', '-', 1, '_'), K('Equal', '=', 1, '+'), K('Backspace', 'BS', 2)],
    [K('Tab', 'Tab', 1.5)].concat(letters('QWERTYUIOP'), [K('BracketLeft', '[', 1, '{'), K('BracketRight', ']', 1, '}'), K('Backslash', '\\', 1.5, '|')]),
    [K('CapsLock', 'Caps', 1.75)].concat(letters('ASDFGHJKL'), [K('Semicolon', ';', 1, ':'), K('Quote', "'", 1, '"'), K('Enter', 'Enter', 2.25)]),
    [K('ShiftLeft', 'Shift', 2.25)].concat(letters('ZXCVBNM'), [K('Comma', ',', 1, '<'), K('Period', '.', 1, '>'), K('Slash', '/', 1, '?'), K('ShiftRight', 'Shift', 2.75)])
  ];
  var BOTTOM = {
    // 外付け：右下は Alt・Fn・Ctrl の順（メニューキーはない）。Fn はショートカットでは使わない
    jis: [K('ControlLeft', 'Ctrl', 1.35), K('MetaLeft', 'Win', 1.2), K('AltLeft', 'Alt', 1.2), K('NonConvert', '無変換', 1.3), K('Space', '', 3.6), K('Convert', '変換', 1.25), K('KanaMode', 'かな', 1.25), K('AltRight', 'Alt', 1.25), K('Fn', 'Fn', 1.4, '', 'dimk'), K('ControlRight', 'Ctrl', 1.2)],
    us: [K('ControlLeft', 'Ctrl', 1.5), K('MetaLeft', 'Win', 1.25), K('AltLeft', 'Alt', 1.25), K('Space', '', 6.25), K('AltRight', 'Alt', 1.25), K('ContextMenu', '≡', 1.25), K('ControlRight', 'Ctrl', 2.25)],
    // ノートPC：左下は Ctrl・Fn・Win・Alt。右下は Ctrl のあとに半分の高さの矢印（Home / End / PgUp / PgDn は Fn＋矢印）。右 Alt はない
    jisLaptop: [K('ControlLeft', 'Ctrl', 1.25), K('Fn', 'Fn', 1), K('MetaLeft', 'Win', 1), K('AltLeft', 'Alt', 1), K('NonConvert', '無変換', 1), K('Space', '', 3.25), K('Convert', '変換', 1), K('KanaMode', 'カナ', 1), K('ControlRight', 'Ctrl', 1.5),
      K('ArrowLeft', '←', 1, 'Home', 'half lo'), ST(K('ArrowUp', '↑', 1, 'PgUp', 'half'), K('ArrowDown', '↓', 1, 'PgDn', 'half')), K('ArrowRight', '→', 1, 'End', 'half lo')],
    usLaptop: [K('ControlLeft', 'Ctrl', 1.25), K('Fn', 'Fn', 1), K('MetaLeft', 'Win', 1), K('AltLeft', 'Alt', 1.25), K('Space', '', 5.25), K('AltRight', 'Alt', 1), K('ControlRight', 'Ctrl', 1.25),
      K('ArrowLeft', '←', 1, 'Home', 'half lo'), ST(K('ArrowUp', '↑', 1, 'PgUp', 'half'), K('ArrowDown', '↓', 1, 'PgDn', 'half')), K('ArrowRight', '→', 1, 'End', 'half lo')]
  };
  var F_LAPTOP = [K('Escape', 'Esc')].concat(fkeys(1, 12), [K('PrintScreen', 'PrtSc'), K('Delete', 'Del')]);
  var F_LAPTOP_US = [K('Escape', 'Esc')].concat(fkeys(1, 12), [K('Delete', 'Del')]).map(function (k) { k.w = 15 / 14; return k; });
  var FN_MAP = { Home: 'ArrowLeft', End: 'ArrowRight', PageUp: 'ArrowUp', PageDown: 'ArrowDown', Insert: 'PrintScreen' }, FN_MAP_US = { Home: 'ArrowLeft', End: 'ArrowRight', PageUp: 'ArrowUp', PageDown: 'ArrowDown' };
  var MODEL_NAME = { full: '外付けキーボード（テンキー付き）', laptop: 'ノートPC（Fn＋矢印で Home・End）' };
  var MODEL_SHORT = { full: '外付け', laptop: 'ノートPC' };

  // model: full（外付け。Home の島とテンキーがある）/ laptop（Home・End・PageUp・PageDown を Fn＋矢印で出す）
  function model(layout, kind) {
    var us = layout === 'us';
    if (kind === 'laptop') return { kind: 'laptop', main: [us ? F_LAPTOP_US : F_LAPTOP].concat(us ? US_MAIN : JIS_MAIN, [BOTTOM[us ? 'usLaptop' : 'jisLaptop']]), nav: null, num: null, fn: us ? FN_MAP_US : FN_MAP };
    return { kind: 'full', main: [F_FULL].concat(us ? US_MAIN : JIS_FULL, [BOTTOM[us ? 'us' : 'jis']]), nav: NAV, num: NUM, fn: null };
  }
  // その型のキーボードでの押し方のコツ（設定と F9 メニューに出す）
  function tips(layout, kind) {
    if (kind === 'laptop') return [
      'Ctrl・Shift・Alt は左側のキーを左手で押す。右手は文字キーと、右下の矢印を担当する。',
      'Home は Fn＋←、End は Fn＋→、PageUp は Fn＋↑、PageDown は Fn＋↓（矢印キーに小さく印字してある）。',
      'Fn は左下、Ctrl のすぐ右。Ctrl＋Home は「左手の小指で Ctrl、薬指で Fn」を押さえたまま、右手で ←。',
      'Delete は右上の角のキー（BackSpace の真上）。',
      'F2 や F4 を押して音量や明るさが変わるときは、Fn を押しながら押す。'
    ].concat(layout === 'us' ? [] : ['右側に Alt はない。Alt は左の 1 個だけを使う。']);
    return [
      'Ctrl・Shift・Alt は左側のキーを左手で押す。右手は文字キー・矢印・Home の島を担当する（右の Ctrl・Alt は使わなくてよい）。',
      'Home・End・PageUp・PageDown・Delete は、Enter の右にある 6 個のキー。右手を動かして押す。',
      'Ctrl＋1 のような数字は、文字キーの上の段で押す（テンキーの数字ではショートカットにならない）。',
      '行や列の挿入は、テンキーの ＋ を使えば Shift なしの Ctrl＋＋ でも同じ。'
    ].concat(layout === 'us' ? [] : ['右下の Fn は、ショートカットでは使わない。']);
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
  F('R', '', 'Insert Home PageUp Delete End PageDown PrintScreen F6 F7 F8 F9 F10 F11 F12');
  F('L', '', 'F1 F2 F3 F4 F5');
  var ORDER = ['小指', '薬指', '中指', '人差し指'];

  // 文字 → [押す場所, Shift が要るか]
  var CHARS = {
    jis: { '!': ['Digit1', 1], '"': ['Digit2', 1], '#': ['Digit3', 1], '$': ['Digit4', 1], '%': ['Digit5', 1], '&': ['Digit6', 1], "'": ['Digit7', 1], '(': ['Digit8', 1], ')': ['Digit9', 1], '=': ['Minus', 1], '-': ['Minus', 0], '^': ['Equal', 0], '~': ['Equal', 1], '@': ['BracketLeft', 0], '[': ['BracketRight', 0], ';': ['Semicolon', 0], '+': ['Semicolon', 1], ':': ['Quote', 0], '*': ['Quote', 1], ']': ['Backslash', 0], ',': ['Comma', 0], '<': ['Comma', 1], '.': ['Period', 0], '>': ['Period', 1], '/': ['Slash', 0], '?': ['Slash', 1], '_': ['IntlRo', 1], ' ': ['Space', 0] },
    us: { '!': ['Digit1', 1], '@': ['Digit2', 1], '#': ['Digit3', 1], '$': ['Digit4', 1], '%': ['Digit5', 1], '^': ['Digit6', 1], '&': ['Digit7', 1], '*': ['Digit8', 1], '(': ['Digit9', 1], ')': ['Digit0', 1], '-': ['Minus', 0], '_': ['Minus', 1], '=': ['Equal', 0], '+': ['Equal', 1], '[': ['BracketLeft', 0], ']': ['BracketRight', 0], ';': ['Semicolon', 0], ':': ['Semicolon', 1], "'": ['Quote', 0], '"': ['Quote', 1], ',': ['Comma', 0], '<': ['Comma', 1], '.': ['Period', 0], '>': ['Period', 1], '/': ['Slash', 0], '?': ['Slash', 1], ' ': ['Space', 0] }
  };
  var NAMES = { ControlLeft: 'Ctrl', ShiftLeft: 'Shift', ShiftRight: '右の Shift', AltLeft: 'Alt', Space: 'Space', Enter: 'Enter', Escape: 'Esc', Backspace: 'BackSpace', Delete: 'Delete', Tab: 'Tab', ArrowLeft: '←', ArrowRight: '→', ArrowUp: '↑', ArrowDown: '↓', PageUp: 'PageUp', PageDown: 'PageDown', Home: 'Home', End: 'End', Insert: 'Insert', PrintScreen: 'PrtSc', Fn: 'Fn', Backquote: '半角/全角' };
  function nameOf(code, layout, shifted) {
    if (NAMES[code]) return NAMES[code];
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
    var fn = !!(md.fn && md.fn[code]);
    // Ctrl・Shift・Alt は左側のキーを左手で押す（右手は文字キー・矢印・Home の島へ）。文字を打つだけの Shift は、反対の手で押す
    var rightShift = shift && !ev.ctrl && !ev.alt && !fn && kf.hand === 'L' && (typed || /^(Key|Digit)/.test(code));
    // 左手の指は、下の段を左から順に（Ctrl → Fn）、その次の指で 1 段上の Shift を押さえる
    var used = {}, n = 0;
    function next() { var f = ORDER[Math.min(n++, 2)]; used[f] = 1; return f; }
    if (ev.ctrl) P('ControlLeft', 'L', next(), 'mod');
    if (fn) P('Fn', 'L', next(), 'mod');
    if (shift) { if (rightShift) P('ShiftRight', 'R', '小指', 'mod'); else P('ShiftLeft', 'L', next(), 'mod'); }
    if (ev.alt) { P('AltLeft', 'L', '親指', 'mod'); used['親指'] = 1; }
    if (fn) {
      note = '（Fn＋' + nameOf(md.fn[code], layout) + ' が ' + nameOf(code, layout) + '）';
      code = md.fn[code]; kf = FINGER[code] || { hand: 'R', finger: '' };
    }
    else if (md.nav && /^(Home|End|PageUp|PageDown|Delete|Insert)$/.test(code)) note = '（Enter の右の 6 個のキーのひとつ）';
    else if (md.kind === 'laptop' && code === 'Delete') note = '（右上の角のキー）';
    if (md.num && ev.ctrl && !ev.alt && ev.key === '+') note = '（テンキーの ＋ なら Shift は不要）';
    var leftBusy = out.some(function (p) { return p.hand === 'L'; });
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
      var first = mods[0], ms = mods.map(function (p, k) { return k === 0 ? one(p) : (p.hand === first.hand ? p.finger + 'で ' + nm(p) : one(p)); }).join('、');
      var sameHand = mods.every(function (p) { return p.hand === key.hand; });
      text = ms + ' を押さえたまま、' + (sameHand ? '同じ手の' + (key.finger || '指') + 'で ' + nm(key) : one(key));
    }
    return { presses: out, text: text + note };
  }

  // ---------- 描画 ----------
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function keyHTML(k, flex) {
    return '<span class="kk' + (k.label.length > 2 ? ' sm' : '') + (k.cls ? ' ' + k.cls : '') + '" data-code="' + k.code + '"' + (flex ? ' style="flex:' + k.w + ' 1 0"' : '') + '>' + (k.sub ? '<i>' + esc(k.sub) + '</i>' : '') + '<b>' + esc(k.label) + '</b></span>';
  }
  function rowHTML(row) {
    return '<div class="kb-row">' + row.map(function (k) {
      if (k.gap) return '<span class="kg" style="flex:' + k.gap + ' 1 0"></span>';
      if (k.stack) return '<span class="kstack" style="flex:' + k.w + ' 1 0">' + k.stack.map(function (x) { return keyHTML(x, false); }).join('') + '</span>';
      return keyHTML(k, true);
    }).join('') + '</div>';
  }
  function Board(el) { this.el = el; this.sig = ''; this.fn = null; }
  Board.prototype.draw = function (layout, kind) {
    var sig = layout + '/' + kind; if (sig === this.sig) return; this.sig = sig;
    var md = model(layout, kind); this.fn = md.fn;
    function block(cls, rows) { return rows ? '<div class="' + cls + '">' + rows.map(rowHTML).join('') + '</div>' : ''; }
    this.el.innerHTML = '<div class="kb ' + md.kind + '">' + block('kb-main', md.main) + block('kb-nav', md.nav) + block('kb-num', md.num) + '</div>';
  };
  // presses: plan().presses。押す場所を左手・右手の色で示す
  Board.prototype.mark = function (presses) {
    var el = this.el;
    Array.prototype.forEach.call(el.querySelectorAll('.kk.L, .kk.R'), function (n) { n.classList.remove('L', 'R', 'mod'); });
    (presses || []).forEach(function (p) {
      Array.prototype.forEach.call(el.querySelectorAll('.kk[data-code="' + p.code + '"]'), function (n) { n.classList.add(p.hand); if (p.role === 'mod') n.classList.add('mod'); });
    });
  };
  // 実際に押しているキーを光らせる。Fn＋矢印で出したキー（Home など）は、Fn と矢印の両方を光らせる
  Board.prototype.press = function (code, down) {
    var side = { Control: 'ControlLeft', Shift: 'ShiftLeft', Alt: 'AltLeft' }, el = this.el;
    var codes = this.fn && this.fn[code] ? ['Fn', this.fn[code]] : [side[code] || code];
    codes.forEach(function (c) { Array.prototype.forEach.call(el.querySelectorAll('.kk[data-code="' + c + '"]'), function (n) { n.classList.toggle('down', !!down); }); });
  };
  Board.prototype.release = function () { Array.prototype.forEach.call(this.el.querySelectorAll('.kk.down'), function (n) { n.classList.remove('down'); }); };

  root.KBD = { Board: Board, plan: plan, model: model, tips: tips, nameOf: nameOf, CHARS: CHARS, MODEL_NAME: MODEL_NAME, MODEL_SHORT: MODEL_SHORT };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.KBD;
})(typeof window !== 'undefined' ? window : globalThis);
