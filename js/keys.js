/* keys.js — キー表記（ヒント用）と、キーボード配列ごとの違いを扱う */
(function (root) {
  'use strict';
  // 記号キーは配列で場所が違う。cap=キーに印字された文字, key/code=ブラウザが返す値。lbr/rbr = [ ]、gt/lt = ＞ ＜（PowerPoint の重なり順・文字サイズ）
  var LAYOUTS = {
    jis: {
      plus: { mods: ['Shift'], cap: ';', note: '＋', key: '+', code: 'Semicolon' },
      amp: { mods: ['Shift'], cap: '6', note: '＆', key: '&', code: 'Digit6' },
      under: { mods: ['Shift'], cap: 'ろ', note: '＿', key: '_', code: 'IntlRo' },
      eq: { mods: ['Shift'], cap: '-', note: '＝', key: '=', code: 'Minus' },
      lbr: { mods: [], cap: '[', note: '', key: '[', code: 'BracketRight' }, rbr: { mods: [], cap: ']', note: '', key: ']', code: 'Backslash' },
      gt: { mods: ['Shift'], cap: '.', note: '＞', key: '>', code: 'Period' }, lt: { mods: ['Shift'], cap: ',', note: '＜', key: '<', code: 'Comma' },
      shifted: { 1: '!', 2: '"', 3: '#', 4: '$', 5: '%', 6: '&', 7: "'", 8: '(', 9: ')', 0: '0' }
    },
    us: {
      plus: { mods: ['Shift'], cap: '=', note: '＋', key: '+', code: 'Equal' },
      amp: { mods: ['Shift'], cap: '7', note: '＆', key: '&', code: 'Digit7' },
      under: { mods: ['Shift'], cap: '-', note: '＿', key: '_', code: 'Minus' },
      eq: { mods: [], cap: '=', note: '', key: '=', code: 'Equal' },
      lbr: { mods: [], cap: '[', note: '', key: '[', code: 'BracketLeft' }, rbr: { mods: [], cap: ']', note: '', key: ']', code: 'BracketRight' },
      gt: { mods: ['Shift'], cap: '.', note: '＞', key: '>', code: 'Period' }, lt: { mods: ['Shift'], cap: ',', note: '＜', key: '<', code: 'Comma' },
      shifted: { 1: '!', 2: '@', 3: '#', 4: '$', 5: '%', 6: '^', 7: '&', 8: '*', 9: '(', 0: ')' }
    }
  };
  var ARROW = { Down: '↓', Up: '↑', Left: '←', Right: '→' };
  var EVKEY = { Down: 'ArrowDown', Up: 'ArrowUp', Left: 'ArrowLeft', Right: 'ArrowRight', Esc: 'Escape', Space: ' ' };

  // 'Ctrl+Shift+Down*2' → {mods:['Ctrl','Shift'], key:'Down', cap:'↓', count:2} / 'type:120' → {type:'120'}
  function parseStep(step, layout) {
    if (step.indexOf('type:') === 0) return { type: step.slice(5) };
    if (step === '…') return { etc: true };
    var count = 1, m = /\*(\d+)$/.exec(step);
    if (m) { count = +m[1]; step = step.slice(0, m.index); }
    var parts = step.split('+'), key = parts.pop(), mods = parts.slice(), ch = { mods: mods, key: key, count: count, cap: ARROW[key] || key };
    var t = /^\{(\w+)\}$/.exec(key);
    if (t) {
      if (t[1] === 'arrow') ch.cap = '矢印';
      else {
        var L = LAYOUTS[layout || 'jis'][t[1]];
        L.mods.forEach(function (x) { if (ch.mods.indexOf(x) < 0) ch.mods.push(x); });
        ch.cap = L.cap; ch.note = L.note; ch.ev = { key: L.key, code: L.code };
      }
    }
    return ch;
  }
  function chords(steps, layout) { return steps.map(function (s) { return parseStep(s, layout); }); }

  function charEvent(c, layout) {
    var L = LAYOUTS[layout || 'jis'];
    if (c === '+') return { key: '+', code: L.plus.code, shift: true };
    if (/[a-z]/.test(c)) return { key: c, code: 'Key' + c.toUpperCase() };
    if (/[A-Z]/.test(c)) return { key: c, code: 'Key' + c, shift: true };
    if (/\d/.test(c)) return { key: c, code: 'Digit' + c };
    if (c === ' ') return { key: ' ', code: 'Space' };
    if (c === '-') return { key: '-', code: 'Minus' };
    if (c === '=') return { key: '=', code: L.eq.code, shift: L.eq.mods.length > 0 };
    return { key: c, code: '' };
  }
  // ヒントの手順を、エンジンに渡せるキーイベントの列にする（テスト・デモ用）。{altTap:true} は Alt を単独で押して離す
  function toEvents(steps, layout) {
    var out = [], L = LAYOUTS[layout || 'jis'];
    chords(steps, layout).forEach(function (ch) {
      if (ch.etc) return;
      if (ch.type !== undefined) { ch.type.split('').forEach(function (c) { out.push(charEvent(c, layout)); }); return; }
      for (var i = 0; i < ch.count; i++) {
        if (ch.key === 'Alt' && !ch.mods.length) { out.push({ altTap: true }); continue; }
        var e = { ctrl: ch.mods.indexOf('Ctrl') >= 0, shift: ch.mods.indexOf('Shift') >= 0, alt: ch.mods.indexOf('Alt') >= 0 };
        if (ch.ev) { e.key = ch.ev.key; e.code = ch.ev.code; }
        else if (/^[A-Z]$/.test(ch.key)) { e.key = e.shift ? ch.key : ch.key.toLowerCase(); e.code = 'Key' + ch.key; }
        else if (/^\d$/.test(ch.key)) { e.key = e.shift ? L.shifted[ch.key] : ch.key; e.code = 'Digit' + ch.key; }
        else if (ch.key === '-') { e.key = '-'; e.code = 'Minus'; }
        else { e.key = EVKEY[ch.key] || ch.key; e.code = ch.key === 'Space' ? 'Space' : (EVKEY[ch.key] || ch.key); }
        out.push(e);
      }
    });
    return out;
  }
  function strokes(steps, layout) { return toEvents(steps, layout).length; }

  // 実際のキーイベント → エンジン用 / 表示用
  function norm(e) { return { key: e.key, code: e.code, ctrl: e.ctrlKey, shift: e.shiftKey, alt: e.altKey, meta: e.metaKey, repeat: e.repeat }; }
  var LABEL = { ArrowDown: '↓', ArrowUp: '↑', ArrowLeft: '←', ArrowRight: '→', ' ': 'Space', Escape: 'Esc', Backspace: 'BS', Delete: 'Del', PageDown: 'PgDn', PageUp: 'PgUp' };
  function label(e) {
    var p = [];
    if (e.ctrl) p.push('Ctrl'); if (e.alt) p.push('Alt'); if (e.shift) p.push('Shift');
    var k = e.key;
    if (/^Key[A-Z]$/.test(e.code || '')) k = e.code.slice(3);
    else if (/^Digit\d$/.test(e.code || '') && (e.ctrl || e.alt)) k = e.code.slice(5);
    else k = LABEL[k] || k;
    if (p.length === 1 && p[0] === 'Shift' && String(e.key).length === 1 && !/^Key|^Digit/.test(e.code || '') ) p = [];
    if (p.length === 1 && p[0] === 'Shift' && /^Key[A-Z]$/.test(e.code || '')) p = [];
    p.push(k);
    return p;
  }

  root.KEYS = { LAYOUTS: LAYOUTS, chords: chords, toEvents: toEvents, strokes: strokes, norm: norm, label: label };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.KEYS;
})(typeof window !== 'undefined' ? window : globalThis);
