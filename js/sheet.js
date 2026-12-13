/* sheet.js — 表計算エンジン（DOM非依存）。キー入力を受けて状態を変えるだけ。描画は excel-ui.js */
(function (root) {
  'use strict';

  var MAXR = 1048576, MAXC = 16384;
  var DEFAULT_W = 72, ROW_H = 22, HEAD_W = 40;
  var FONT = '14px "Yu Gothic UI","Meiryo","Hiragino Sans","Noto Sans CJK JP","IPAPGothic",sans-serif';

  // ---------- 参照ユーティリティ ----------
  function colName(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
  function colNum(s) { var n = 0; s = s.toUpperCase(); for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64); return n; }
  function parseA1(a) { var m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(a).trim()); return m ? { r: +m[2], c: colNum(m[1]) } : null; }
  function parseRange(a) {
    if (typeof a !== 'string') return a;
    var p = a.split(':'), s = parseA1(p[0]), e = p[1] ? parseA1(p[1]) : s;
    return { r1: Math.min(s.r, e.r), c1: Math.min(s.c, e.c), r2: Math.max(s.r, e.r), c2: Math.max(s.c, e.c) };
  }
  function a1(r, c) { return colName(c) + r; }
  function rangeA1(g) { return (g.r1 === g.r2 && g.c1 === g.c2) ? a1(g.r1, g.c1) : a1(g.r1, g.c1) + ':' + a1(g.r2, g.c2); }
  function K(r, c) { return r + ',' + c; }
  function clone(o) { return JSON.parse(JSON.stringify(o)); }

  // ---------- 文字幅 ----------
  var _ctx = null;
  function measure(text, bold) {
    text = String(text);
    if (typeof document !== 'undefined') {
      if (!_ctx) _ctx = document.createElement('canvas').getContext('2d');
      _ctx.font = (bold ? 'bold ' : '') + FONT;
      return _ctx.measureText(text).width;
    }
    var w = 0;
    for (var i = 0; i < text.length; i++) w += text.charCodeAt(i) > 0xff ? 14 : 7.8;
    return bold ? w * 1.06 : w;
  }

  // ---------- 数式 ----------
  var REF_RE = /(\$?)([A-Z]{1,3})(\$?)(\d+)/g;
  function FErr(code) { this.code = code; }

  function tokenize(s) {
    var out = [], i = 0, m;
    while (i < s.length) {
      var rest = s.slice(i);
      if ((m = /^\s+/.exec(rest))) { i += m[0].length; continue; }
      if ((m = /^\d+(\.\d+)?/.exec(rest))) { out.push({ t: 'num', v: parseFloat(m[0]) }); i += m[0].length; continue; }
      if ((m = /^\$?[A-Za-z]{1,3}\$?\d+(?![A-Za-z0-9(])/.exec(rest))) { var p = parseA1(m[0]); out.push({ t: 'ref', r: p.r, c: p.c }); i += m[0].length; continue; }
      if ((m = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9(])/.exec(rest))) { out.push({ t: 'cols', c1: colNum(m[1]), c2: colNum(m[2]) }); i += m[0].length; continue; }   // 列まるごと（A:A）
      if ((m = /^[A-Za-z][A-Za-z0-9.]*/.exec(rest))) { out.push({ t: 'id', v: m[0].toUpperCase() }); i += m[0].length; continue; }
      if ((m = /^"((?:[^"]|"")*)"/.exec(rest))) { out.push({ t: 'str', v: m[1].replace(/""/g, '"') }); i += m[0].length; continue; }
      if ((m = /^(<>|<=|>=)/.exec(rest))) { out.push({ t: 'op', v: m[0] }); i += 2; continue; }
      if ('+-*/^(),:%&=<>'.indexOf(rest[0]) >= 0) { out.push({ t: 'op', v: rest[0] }); i++; continue; }
      if (rest.slice(0, 5) === '#REF!') throw new FErr('#REF!');
      throw new FErr('#NAME?');
    }
    return out;
  }
  // 小数の四捨五入・切り上げ・切り捨て（Excel と同じく 0 から遠ざかる／近づく向き）
  function roundTo(x, digits, mode) {
    var sg = x < 0 ? -1 : 1, a = parseFloat(Math.abs(x).toPrecision(12)), d = Math.trunc(digits), sh = Number(a + 'e' + d), n;
    if (isNaN(sh)) sh = a * Math.pow(10, d);
    n = mode === 'up' ? Math.ceil(sh) : mode === 'down' ? Math.floor(sh) : Math.round(sh);
    var r = Number(n + 'e' + (-d)); if (isNaN(r)) r = n / Math.pow(10, d);
    return sg * r;
  }

  // getVal(r, c) でセルの値を引く。getVal.maxR は「列まるごと」参照で読む最後の行
  function evalFormula(src, getVal) {
    var tk = tokenize(src.replace(/^=/, '')), pos = 0;
    var CMP = { '=': 1, '<>': 1, '<': 1, '>': 1, '<=': 1, '>=': 1 };
    function peek(v) { var t = tk[pos]; return t && t.t === 'op' && t.v === v; }
    function num(x) {
      if (x === '' || x === null || x === undefined) return 0;
      if (typeof x === 'number') return x;
      if (typeof x === 'boolean') return x ? 1 : 0;
      if (Array.isArray(x)) throw new FErr('#VALUE!');
      var n = Number(x); if (isNaN(n)) throw new FErr('#VALUE!'); return n;
    }
    function str(x) {
      if (Array.isArray(x)) throw new FErr('#VALUE!');
      if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE';
      if (typeof x === 'number') return fmtGeneral(x);
      return x === null || x === undefined ? '' : String(x);
    }
    function truthy(x) {
      if (typeof x === 'boolean') return x;
      if (typeof x === 'number') return x !== 0;
      if (x === '' || x === null || x === undefined) return false;
      if (typeof x === 'string') { var u = x.toUpperCase(); if (u === 'TRUE') return true; if (u === 'FALSE') return false; }
      throw new FErr('#VALUE!');
    }
    var RANK = { number: 0, string: 1, boolean: 2 };
    function blank(a, b) { return (a === '' || a === null || a === undefined) ? (typeof b === 'number' ? 0 : typeof b === 'boolean' ? false : '') : a; }
    function eq(a, b) { a = blank(a, b); b = blank(b, a); if (typeof a === 'string' && typeof b === 'string') return a.toLowerCase() === b.toLowerCase(); return a === b; }
    function lt(a, b) { a = blank(a, b); b = blank(b, a); if (typeof a !== typeof b) return RANK[typeof a] < RANK[typeof b]; return typeof a === 'string' ? a.toLowerCase() < b.toLowerCase() : a < b; }
    function one(x) { if (Array.isArray(x)) throw new FErr('#VALUE!'); return x; }

    function cmp() {
      var v = concat();
      while (tk[pos] && tk[pos].t === 'op' && CMP[tk[pos].v]) {
        var o = tk[pos++].v, w = one(concat()); v = one(v);
        v = o === '=' ? eq(v, w) : o === '<>' ? !eq(v, w) : o === '<' ? lt(v, w) : o === '>' ? lt(w, v) : o === '<=' ? !lt(w, v) : !lt(v, w);
      }
      return v;
    }
    function concat() { var v = expr(); while (peek('&')) { pos++; v = str(v) + str(expr()); } return v; }
    function expr() { var v = term(); while (peek('+') || peek('-')) { var o = tk[pos++].v, w = term(); v = o === '+' ? num(v) + num(w) : num(v) - num(w); } return v; }
    function term() {
      var v = power();
      while (peek('*') || peek('/')) {
        var o = tk[pos++].v, w = power();
        if (o === '*') v = num(v) * num(w); else { if (num(w) === 0) throw new FErr('#DIV/0!'); v = num(v) / num(w); }
      }
      return v;
    }
    function power() { var v = unary(); if (peek('^')) { pos++; v = Math.pow(num(v), num(unary())); } return v; }
    function unary() { if (peek('-')) { pos++; return -num(unary()); } if (peek('+')) { pos++; return num(unary()); } return postfix(); }
    function postfix() { var v = primary(); while (peek('%')) { pos++; v = num(v) / 100; } return v; }
    function range(r1, c1, r2, c2) {
      var arr = [], t;
      if (r1 > r2) { t = r1; r1 = r2; r2 = t; } if (c1 > c2) { t = c1; c1 = c2; c2 = t; }
      if ((r2 - r1 + 1) * (c2 - c1 + 1) > 20000) throw new FErr('#VALUE!');
      for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) arr.push(getVal(r, c));
      arr.rows = r2 - r1 + 1; arr.cols = c2 - c1 + 1;
      return arr;
    }
    // 引数を「トークンの区間」として切り出す（IF や IFERROR は、使わない側を計算しないため）
    function argSpans() {
      var depth = 0, start = pos, out = [], i = pos;
      for (; i < tk.length; i++) {
        var t = tk[i]; if (t.t !== 'op') continue;
        if (t.v === '(') depth++;
        else if (t.v === ')') { if (depth === 0) break; depth--; }
        else if (t.v === ',' && depth === 0) { out.push([start, i]); start = i + 1; }
      }
      if (i >= tk.length) throw new FErr('#VALUE!');
      if (i > start || out.length) out.push([start, i]);
      pos = i + 1;
      return out;
    }
    function evalSpan(sp) {
      if (!sp) return undefined;
      if (sp[0] === sp[1]) return '';                 // 省略された引数
      var save = pos, v; pos = sp[0];
      try { v = cmp(); if (pos !== sp[1]) throw new FErr('#VALUE!'); } finally { pos = save; }
      return v;
    }
    function primary() {
      var t = tk[pos++];
      if (!t) throw new FErr('#VALUE!');
      if (t.t === 'num' || t.t === 'str') return t.v;
      if (t.t === 'cols') return range(1, t.c1, Math.max(1, getVal.maxR || 200), t.c2);
      if (t.t === 'ref') {
        if (peek(':')) {
          pos++; var e = tk[pos++]; if (!e || e.t !== 'ref') throw new FErr('#VALUE!');
          return range(t.r, t.c, e.r, e.c);
        }
        return getVal(t.r, t.c);
      }
      if (t.t === 'id') {
        if (!peek('(')) { if (t.v === 'TRUE') return true; if (t.v === 'FALSE') return false; throw new FErr('#NAME?'); }
        pos++;
        return callFn(t.v, argSpans());
      }
      if (t.t === 'op' && t.v === '(') { var v = cmp(); if (!peek(')')) throw new FErr('#VALUE!'); pos++; return v; }
      throw new FErr('#VALUE!');
    }
    function arr(x) { if (Array.isArray(x)) return x; var a = [x]; a.rows = 1; a.cols = 1; return a; }
    function flat(args) { var o = []; args.forEach(function (a) { if (Array.isArray(a)) a.forEach(function (x) { o.push(x); }); else o.push(a); }); return o; }
    function nums(args) { return flat(args).filter(function (x) { return typeof x === 'number'; }); }
    function sum(a) { return a.reduce(function (p, q) { return p + q; }, 0); }
    // SUMIF などの条件（">=100" "<>0" "東京" "A*" やセルの値）
    function criterion(c) {
      c = one(c);
      var op = '=', operand = c, wild = null;
      if (typeof c === 'string') {
        var m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(c); if (m[1]) op = m[1]; operand = m[2];
        if (operand !== '' && !isNaN(Number(operand))) operand = Number(operand);
        else if (/[*?]/.test(operand)) wild = new RegExp('^' + operand.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.') + '$', 'i');
      }
      return function (x) {
        if (typeof operand === 'number') {
          if (typeof x !== 'number') return op === '<>';
          return op === '=' ? x === operand : op === '<>' ? x !== operand : op === '<' ? x < operand : op === '>' ? x > operand : op === '<=' ? x <= operand : x >= operand;
        }
        if (typeof operand === 'boolean') return (x === operand) === (op !== '<>');
        var empty = x === '' || x === null || x === undefined, sx = empty ? '' : str(x), hit;
        if (op === '=' || op === '<>') { hit = wild ? wild.test(sx) : sx.toLowerCase() === operand.toLowerCase(); return op === '=' ? hit : !hit; }
        if (typeof x !== 'string') return false;
        var a = sx.toLowerCase(), b = operand.toLowerCase();
        return op === '<' ? a < b : op === '>' ? a > b : op === '<=' ? a <= b : a >= b;
      };
    }
    // 条件の組（範囲, 条件, 範囲, 条件…）に全部あてはまる位置の一覧
    function hits(pairs, n) {
      if (!pairs.length || pairs.length % 2) throw new FErr('#VALUE!');
      var keep = [], k, i;
      for (i = 0; i < n; i++) keep.push(true);
      for (k = 0; k < pairs.length; k += 2) {
        var rg = arr(pairs[k]), test = criterion(pairs[k + 1]);
        if (rg.length !== n) throw new FErr('#VALUE!');
        for (i = 0; i < n; i++) if (keep[i] && !test(rg[i])) keep[i] = false;
      }
      var out = []; for (i = 0; i < n; i++) if (keep[i]) out.push(i);
      return out;
    }
    function lookupIndex(v, list, mode) {      // mode 0: 完全一致 / 1: 以下で最大（昇順） / -1: 以上で最小（降順）
      var i, best = -1;
      if (mode === 0) { for (i = 0; i < list.length; i++) if (list[i] !== '' && typeof list[i] === typeof v && eq(list[i], v)) return i; return -1; }
      for (i = 0; i < list.length; i++) {
        if (list[i] === '' || typeof list[i] !== typeof v) continue;
        if (mode === 1 ? !lt(v, list[i]) : !lt(list[i], v)) best = i; else break;
      }
      return best;
    }
    function callFn(name, sp) {
      var a, i;
      // --- 使わない側を計算しないもの ---
      if (name === 'IF') { if (sp.length < 2 || sp.length > 3) throw new FErr('#VALUE!'); return truthy(one(evalSpan(sp[0]))) ? evalSpan(sp[1]) : (sp[2] ? evalSpan(sp[2]) : false); }
      if (name === 'IFS') { for (i = 0; i + 1 < sp.length; i += 2) if (truthy(one(evalSpan(sp[i])))) return evalSpan(sp[i + 1]); throw new FErr('#N/A'); }
      if (name === 'IFERROR' || name === 'IFNA') {
        if (sp.length !== 2) throw new FErr('#VALUE!');
        try { return one(evalSpan(sp[0])); } catch (e) { if (e instanceof FErr && (name === 'IFERROR' || e.code === '#N/A')) return evalSpan(sp[1]); throw e; }
      }
      if (name === 'ISERROR') { try { evalSpan(sp[0]); return false; } catch (e2) { if (e2 instanceof FErr) return true; throw e2; } }
      a = sp.map(evalSpan);
      var n = nums(a), x, k, list, d;
      switch (name) {
        case 'SUM': return sum(n);
        case 'AVERAGE': if (!n.length) throw new FErr('#DIV/0!'); return sum(n) / n.length;
        case 'MAX': return n.length ? Math.max.apply(null, n) : 0;
        case 'MIN': return n.length ? Math.min.apply(null, n) : 0;
        case 'COUNT': return n.length;
        case 'COUNTA': return flat(a).filter(function (q) { return q !== '' && q !== null && q !== undefined; }).length;
        case 'COUNTBLANK': return flat(a).filter(function (q) { return q === '' || q === null || q === undefined; }).length;
        case 'MEDIAN': if (!n.length) throw new FErr('#NUM!'); n.sort(function (p, q) { return p - q; }); return n.length % 2 ? n[(n.length - 1) / 2] : (n[n.length / 2 - 1] + n[n.length / 2]) / 2;
        case 'LARGE': case 'SMALL': list = nums([a[0]]).sort(function (p, q) { return name === 'LARGE' ? q - p : p - q; }); k = num(a[1]); if (k < 1 || k > list.length) throw new FErr('#NUM!'); return list[Math.floor(k) - 1];
        case 'RANK': case 'RANK.EQ': x = num(a[0]); list = nums([a[1]]); if (list.indexOf(x) < 0) throw new FErr('#N/A'); return 1 + list.filter(function (q) { return a[2] !== undefined && truthy(a[2]) ? q < x : q > x; }).length;
        case 'ROUND': return roundTo(num(a[0]), num(a[1]), 'round');
        case 'ROUNDUP': return roundTo(num(a[0]), num(a[1]), 'up');
        case 'ROUNDDOWN': return roundTo(num(a[0]), num(a[1]), 'down');
        case 'INT': return Math.floor(num(a[0]));
        case 'ABS': return Math.abs(num(a[0]));
        case 'MOD': if (num(a[1]) === 0) throw new FErr('#DIV/0!'); return num(a[0]) - num(a[1]) * Math.floor(num(a[0]) / num(a[1]));
        case 'SQRT': if (num(a[0]) < 0) throw new FErr('#NUM!'); return Math.sqrt(num(a[0]));
        case 'POWER': return Math.pow(num(a[0]), num(a[1]));
        case 'AND': case 'OR': list = flat(a).filter(function (q) { return q !== '' && typeof q !== 'string'; }); if (!list.length) throw new FErr('#VALUE!'); return name === 'AND' ? list.every(truthy) : list.some(truthy);
        case 'NOT': return !truthy(one(a[0]));
        case 'ISBLANK': return a[0] === '' || a[0] === null || a[0] === undefined;
        case 'ISNUMBER': return typeof a[0] === 'number';
        case 'ISTEXT': return typeof a[0] === 'string' && a[0] !== '';
        case 'SUMIF': case 'AVERAGEIF':
          list = arr(a[0]); x = a[2] === undefined || a[2] === '' ? list : arr(a[2]);
          k = hits([list, a[1]], list.length).map(function (q) { return x[q]; }).filter(function (q) { return typeof q === 'number'; });
          if (name === 'SUMIF') return sum(k); if (!k.length) throw new FErr('#DIV/0!'); return sum(k) / k.length;
        case 'SUMIFS': case 'AVERAGEIFS':
          x = arr(a[0]); k = hits(a.slice(1), x.length).map(function (q) { return x[q]; }).filter(function (q) { return typeof q === 'number'; });
          if (name === 'SUMIFS') return sum(k); if (!k.length) throw new FErr('#DIV/0!'); return sum(k) / k.length;
        case 'COUNTIF': list = arr(a[0]); return hits([list, a[1]], list.length).length;
        case 'COUNTIFS': return hits(a, arr(a[0]).length).length;
        case 'SUMPRODUCT':
          list = a.map(arr); for (i = 1; i < list.length; i++) if (list[i].length !== list[0].length) throw new FErr('#VALUE!');
          for (x = 0, i = 0; i < list[0].length; i++) { for (d = 1, k = 0; k < list.length; k++) d *= typeof list[k][i] === 'number' ? list[k][i] : 0; x += d; }
          return x;
        case 'VLOOKUP': case 'HLOOKUP':
          if (a.length < 3) throw new FErr('#VALUE!');
          list = arr(a[1]); k = Math.floor(num(a[2])); var V = name === 'VLOOKUP', span = V ? list.cols : list.rows, len = V ? list.rows : list.cols, keys = [];
          if (k < 1) throw new FErr('#VALUE!'); if (k > span) throw new FErr('#REF!');
          for (i = 0; i < len; i++) keys.push(V ? list[i * list.cols] : list[i]);
          i = lookupIndex(one(a[0]), keys, a[3] === undefined || truthy(one(a[3])) ? 1 : 0);
          if (i < 0) throw new FErr('#N/A');
          return V ? list[i * list.cols + k - 1] : list[(k - 1) * list.cols + i];
        case 'XLOOKUP':
          if (a.length < 3) throw new FErr('#VALUE!');
          list = arr(a[1]); x = arr(a[2]); if (list.length !== x.length) throw new FErr('#VALUE!');
          i = lookupIndex(one(a[0]), list, a[4] === undefined || a[4] === '' ? 0 : num(a[4]) === -1 ? 1 : num(a[4]) === 1 ? -1 : 0);
          if (i < 0) { if (a[3] !== undefined && sp[3][0] !== sp[3][1]) return a[3]; throw new FErr('#N/A'); }
          return x[i];
        case 'MATCH':
          list = arr(a[1]); if (list.rows > 1 && list.cols > 1) throw new FErr('#N/A');
          i = lookupIndex(one(a[0]), list, a[2] === undefined || a[2] === '' ? 1 : num(a[2]) > 0 ? 1 : num(a[2]) < 0 ? -1 : 0);
          if (i < 0) throw new FErr('#N/A'); return i + 1;
        case 'INDEX':
          list = arr(a[0]); var ir = Math.floor(num(a[1])), ic = a[2] === undefined || a[2] === '' ? 0 : Math.floor(num(a[2]));
          if (list.rows === 1 && !ic) { ic = ir; ir = 1; }
          if (!ic) ic = 1; if (!ir) ir = 1;
          if (ir < 1 || ic < 1 || ir > list.rows || ic > list.cols) throw new FErr('#REF!');
          return list[(ir - 1) * list.cols + ic - 1];
        case 'LEFT': x = str(a[0]); k = a[1] === undefined ? 1 : num(a[1]); if (k < 0) throw new FErr('#VALUE!'); return x.slice(0, k);
        case 'RIGHT': x = str(a[0]); k = a[1] === undefined ? 1 : num(a[1]); if (k < 0) throw new FErr('#VALUE!'); return k ? x.slice(-k) : '';
        case 'MID': x = str(a[0]); k = num(a[1]); if (k < 1 || num(a[2]) < 0) throw new FErr('#VALUE!'); return x.substr(k - 1, num(a[2]));
        case 'LEN': return str(a[0]).length;
        case 'TRIM': return str(a[0]).replace(/ +/g, ' ').replace(/^ | $/g, '');
        case 'UPPER': return str(a[0]).toUpperCase();
        case 'LOWER': return str(a[0]).toLowerCase();
        case 'VALUE': return num(typeof a[0] === 'string' ? a[0].replace(/,/g, '') : a[0]);
        case 'CONCAT': case 'CONCATENATE': return flat(a).map(str).join('');
        default: throw new FErr('#NAME?');
      }
    }
    var v = cmp();
    if (pos < tk.length) throw new FErr('#VALUE!');
    if (Array.isArray(v)) throw new FErr('#VALUE!');
    return v;
  }

  // 数式を確定するときの整形：文字列の外を大文字にし、閉じ忘れたカッコを補う（本物の Excel と同じ）
  function tidyFormula(f) {
    var out = '', inStr = false, depth = 0;
    for (var i = 0; i < f.length; i++) {
      var ch = f[i];
      if (ch === '"') inStr = !inStr;
      if (!inStr) { if (ch === '(') depth++; else if (ch === ')') depth--; ch = ch.toUpperCase(); }
      out += ch;
    }
    if (inStr) return out;
    while (depth-- > 0) out += ')';
    return out;
  }
  // 相対参照をずらす（コピー・フィル用）
  function shiftFormula(f, dr, dc) {
    return f.replace(REF_RE, function (m, d1, col, d2, row, off, str) {
      var nx = str[off + m.length];
      if (nx === '(' ) return m;
      var c = colNum(col), r = +row;
      if (!d1) c += dc;
      if (!d2) r += dr;
      if (c < 1 || r < 1 || c > MAXC || r > MAXR) return '#REF!';
      return d1 + colName(c) + d2 + r;
    });
  }
  // 行・列の挿入/削除に合わせて参照を直す。count>0 挿入 / count<0 削除
  function adjustFormula(f, axis, at, count) {
    var re = /(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?/g;
    function adj(v, isEnd, isRange) {
      if (count > 0) return v >= at ? v + count : v;
      var n = -count, last = at + n - 1;
      if (v < at) return v;
      if (v > last) return v - n;
      if (!isRange) return null;
      return isEnd ? at - 1 : at;
    }
    return f.replace(re, function (m, d1, col, d2, row, e1, ecol, e2, erow, off, str) {
      if (str[off + m.length] === '(') return m;
      var c = colNum(col), r = +row, isRange = !!ecol, ec = isRange ? colNum(ecol) : c, er = isRange ? +erow : r;
      if (axis === 'row') { r = adj(r, false, isRange); if (isRange) er = adj(er, true, true); }
      else { c = adj(c, false, isRange); if (isRange) ec = adj(ec, true, true); }
      if (r === null || c === null || (isRange && (er < r || ec < c)) || r < 1 || c < 1) return '#REF!';
      var s = d1 + colName(c) + d2 + r;
      if (isRange) s += ':' + e1 + colName(ec) + e2 + er;
      return s;
    });
  }

  // ---------- 表示形式 ----------
  function fmtGeneral(n) {
    if (Number.isInteger(n)) return String(n);
    return String(parseFloat(n.toPrecision(10)));
  }
  function withComma(n, dec) {
    var s = Math.abs(n).toFixed(dec || 0), p = s.split('.');
    p[0] = p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
    return (n < 0 ? '-' : '') + p.join('.');
  }
  function formatValue(v, fmt) {
    if (v === '' || v === null || v === undefined) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v !== 'number') return String(v);
    var nf = (fmt && fmt.nf) || 'general', dec = fmt && fmt.dec;
    if (nf === 'comma') return withComma(v, dec || 0);
    if (nf === 'percent') return (v * 100).toFixed(dec || 0) + '%';
    if (nf === 'currency') return '¥' + withComma(v, dec || 0);
    if (dec !== undefined) return v.toFixed(dec);
    return fmtGeneral(v);
  }

  // ---------- リボン定義（Windows版 Excel のキーヒント） ----------
  var PALETTE = [
    { name: '黄', v: '#ffff00' }, { name: '薄い緑', v: '#c6e0b4' }, { name: '薄い青', v: '#bdd7ee' }, { name: 'オレンジ', v: '#ffc000' },
    { name: '赤', v: '#ff0000' }, { name: '濃い青', v: '#1f4e79' }, { name: '灰色', v: '#d9d9d9' }, { name: '塗りつぶしなし', v: '' }
  ];
  var RIBBON = [
    { id: 'file', label: 'ファイル', tip: 'F', groups: [] },
    { id: 'home', label: 'ホーム', tip: 'H', groups: [
      { label: 'クリップボード', items: [
        { label: '貼り付け', tip: 'V', icon: '📋', big: true, menu: [
          { label: '貼り付け', tip: 'P', cmd: 'paste' }, { label: '値', tip: 'V', cmd: 'pasteValues' },
          { label: '数式', tip: 'F', cmd: 'pasteFormulas' }, { label: '書式設定', tip: 'R', cmd: 'pasteFormats' },
          { label: '形式を選択して貼り付け', tip: 'S', cmd: 'pasteSpecial' }] },
        { label: '切り取り', tip: 'X', icon: '✂', cmd: 'cut' },
        { label: '書式のコピー', tip: 'FP', icon: '🖌', cmd: null }] },
      { label: 'フォント', items: [
        { label: '太字', tip: '1', icon: 'B', cls: 'b', cmd: 'bold' },
        { label: '斜体', tip: '2', icon: 'I', cls: 'i', cmd: 'italic' },
        { label: '罫線', tip: 'B', icon: '田', menu: [
          { label: '下罫線', tip: 'O', cmd: 'borderBottom' }, { label: '上罫線', tip: 'P', cmd: 'borderTop' },
          { label: '左罫線', tip: 'L', cmd: 'borderLeft' }, { label: '右罫線', tip: 'R', cmd: 'borderRight' },
          { label: '枠なし', tip: 'N', cmd: 'borderNone' }, { label: '格子', tip: 'A', cmd: 'borderAll' },
          { label: '外枠', tip: 'S', cmd: 'borderOutline' }] },
        { label: '塗りつぶしの色', tip: 'H', icon: '🪣', cmd: 'fillPalette' },
        { label: 'フォントの色', tip: 'FC', icon: 'A', cls: 'fc', cmd: null },
        { label: 'フォント サイズ', tip: 'FS', icon: '11', cmd: null }] },
      { label: '配置', items: [
        { label: '左揃え', tip: 'AL', icon: '⇤', cmd: 'alignLeft' },
        { label: '中央揃え', tip: 'AC', icon: '↔', cmd: 'alignCenter' },
        { label: '右揃え', tip: 'AR', icon: '⇥', cmd: 'alignRight' },
        { label: '折り返して全体を表示', tip: 'W', icon: '↵', cmd: null },
        { label: 'セルを結合して中央揃え', tip: 'M', icon: '⊞', cmd: null }] },
      { label: '数値', items: [
        { label: 'パーセント', tip: 'P', icon: '%', cmd: 'percent' },
        { label: '桁区切り', tip: 'K', icon: ',', cmd: 'comma' },
        { label: '小数点以下を増やす', tip: '0', icon: '.0→', cmd: 'decInc' },
        { label: '小数点以下を減らす', tip: '9', icon: '←.0', cmd: 'decDec' }] },
      { label: 'スタイル', items: [
        { label: '条件付き書式', tip: 'L', icon: '▥', cmd: null },
        { label: 'テーブルとして書式設定', tip: 'T', icon: '▦', cmd: null },
        { label: 'セルのスタイル', tip: 'J', icon: '▣', cmd: null }] },
      { label: 'セル', items: [
        { label: '挿入', tip: 'I', icon: '⊕', menu: [
          { label: 'セルの挿入', tip: 'I', cmd: 'insertDialog' }, { label: 'シートの行を挿入', tip: 'R', cmd: 'insertRow' },
          { label: 'シートの列を挿入', tip: 'C', cmd: 'insertCol' }, { label: 'シートの挿入', tip: 'S', cmd: 'newSheet' }] },
        { label: '削除', tip: 'D', icon: '⊖', menu: [
          { label: 'セルの削除', tip: 'D', cmd: 'deleteDialog' }, { label: 'シートの行を削除', tip: 'R', cmd: 'deleteRow' },
          { label: 'シートの列を削除', tip: 'C', cmd: 'deleteCol' }] },
        { label: '書式', tip: 'O', icon: '⚙', menu: [
          { label: '行の高さ', tip: 'H', cmd: null }, { label: '行の高さの自動調整', tip: 'A', cmd: null },
          { label: '列の幅', tip: 'W', cmd: null }, { label: '列の幅の自動調整', tip: 'I', cmd: 'autofit' },
          { label: 'シート名の変更', tip: 'R', cmd: 'renameSheet' }, { label: 'セルの書式設定', tip: 'E', cmd: 'formatDialog' }] }] },
      { label: '編集', items: [
        { label: 'オート SUM', tip: 'U', icon: 'Σ', menu: [{ label: '合計', tip: 'S', cmd: 'autosum' }] },
        { label: 'クリア', tip: 'E', icon: '◇', menu: [
          { label: 'すべてクリア', tip: 'A', cmd: 'clearAll' }, { label: '書式のクリア', tip: 'F', cmd: 'clearFormats' },
          { label: '数式と値のクリア', tip: 'C', cmd: 'clear' }] },
        { label: '並べ替えとフィルター', tip: 'S', icon: '⇅', menu: [
          { label: '昇順', tip: 'S', cmd: 'sortAsc' }, { label: '降順', tip: 'O', cmd: 'sortDesc' }, { label: 'フィルター', tip: 'F', cmd: 'filter' }] },
        { label: '検索と選択', tip: 'FD', icon: '🔍', cmd: null }] }
    ] },
    { id: 'insert', label: '挿入', tip: 'N', groups: [
      { label: 'テーブル', items: [{ label: 'ピボットテーブル', tip: 'V', icon: '▦', big: true, cmd: null }, { label: 'テーブル', tip: 'T', icon: '▤', big: true, cmd: null }] }] },
    { id: 'layout', label: 'ページ レイアウト', tip: 'P', groups: [] },
    { id: 'formulas', label: '数式', tip: 'M', groups: [] },
    { id: 'data', label: 'データ', tip: 'A', groups: [
      { label: '並べ替えとフィルター', items: [
        { label: '昇順', tip: 'SA', icon: 'A↓', cmd: 'sortAsc' },
        { label: '降順', tip: 'SD', icon: 'Z↓', cmd: 'sortDesc' },
        { label: '並べ替え', tip: 'SS', icon: '⇅', cmd: null },
        { label: 'フィルター', tip: 'T', icon: '▽', big: true, cmd: 'filter' }] },
      { label: 'データ ツール', items: [
        { label: '区切り位置', tip: 'E', icon: '⫼', cmd: null }, { label: '重複の削除', tip: 'M', icon: '⊟', cmd: null }] },
      { label: 'アウトライン', items: [{ label: 'グループ化', tip: 'G', icon: '⊞', cmd: null }, { label: 'グループ解除', tip: 'U', icon: '⊟', cmd: null }] }] },
    { id: 'review', label: '校閲', tip: 'R', groups: [] },
    { id: 'view', label: '表示', tip: 'W', groups: [
      { label: '表示', items: [
        { label: '目盛線', tip: 'VG', icon: '☑', cmd: 'gridlines' },
        { label: '見出し', tip: 'VH', icon: '☑', cmd: null },
        { label: '数式バー', tip: 'VF', icon: '☑', cmd: null }] },
      { label: 'ズーム', items: [{ label: 'ズーム', tip: 'Q', icon: '🔍', cmd: null }, { label: '100%', tip: 'J', icon: '100', cmd: null }] },
      { label: 'ウィンドウ', items: [
        { label: 'ウィンドウ枠の固定', tip: 'F', icon: '❄', big: true, menu: [
          { label: 'ウィンドウ枠の固定', tip: 'F', cmd: 'freeze' }, { label: '先頭行の固定', tip: 'R', cmd: 'freezeTop' }, { label: '先頭列の固定', tip: 'C', cmd: 'freezeFirstCol' }] }] }] }
  ];

  // ---------- シート ----------
  function Sheet(name) {
    this.name = name;
    this.cells = new Map();
    this.colW = {};
    this.hiddenRows = {};
    this.hiddenCols = {};
    this.freeze = null;
    this.filter = null;
    this.gridlines = true;
    this.sel = { r1: 1, c1: 1, r2: 1, c2: 1, r: 1, c: 1, ar: 1, ac: 1, er: 1, ec: 1, fullRow: false, fullCol: false };
    this.scrollR = 1; this.scrollC = 1;
    this.originCol = null;
  }
  Sheet.prototype.get = function (r, c) { return this.cells.get(K(r, c)); };
  Sheet.prototype.ensure = function (r, c) { var k = K(r, c), x = this.cells.get(k); if (!x) { x = { v: '' }; this.cells.set(k, x); } return x; };
  Sheet.prototype.has = function (r, c) { var x = this.cells.get(K(r, c)); return !!x && (x.f !== undefined || (x.v !== '' && x.v !== undefined && x.v !== null)); };
  Sheet.prototype.width = function (c) { return this.hiddenCols[c] ? 0 : (this.colW[c] || DEFAULT_W); };
  Sheet.prototype.used = function () {
    var mr = 0, mc = 0;
    this.cells.forEach(function (x, k) {
      if (x.f === undefined && (x.v === '' || x.v === undefined) && !x.fmt) return;
      var p = k.split(','); if (+p[0] > mr) mr = +p[0]; if (+p[1] > mc) mc = +p[1];
    });
    return { r: Math.max(mr, 1), c: Math.max(mc, 1) };
  };
  Sheet.prototype.usedData = function () {
    var mr = 0, mc = 0, self = this;
    this.cells.forEach(function (x, k) { var p = k.split(','); if (!self.has(+p[0], +p[1])) return; if (+p[0] > mr) mr = +p[0]; if (+p[1] > mc) mc = +p[1]; });
    return { r: Math.max(mr, 1), c: Math.max(mc, 1) };
  };
  Sheet.prototype.serialize = function () {
    return { name: this.name, cells: Array.from(this.cells.entries()), colW: this.colW, hiddenRows: this.hiddenRows, hiddenCols: this.hiddenCols,
      freeze: this.freeze, filter: this.filter, gridlines: this.gridlines, sel: this.sel, scrollR: this.scrollR, scrollC: this.scrollC };
  };
  Sheet.restore = function (o) {
    var s = new Sheet(o.name);
    s.cells = new Map(o.cells); s.colW = o.colW; s.hiddenRows = o.hiddenRows; s.hiddenCols = o.hiddenCols;
    s.freeze = o.freeze; s.filter = o.filter; s.gridlines = o.gridlines; s.sel = o.sel; s.scrollR = o.scrollR; s.scrollC = o.scrollC;
    return s;
  };

  // ---------- ブック ----------
  function Book() {
    this.sheets = [new Sheet('Sheet1')];
    this.active = 0;
    this.mode = 'ready';       // ready | enter | edit
    this.edit = null;          // {text, caret}
    this.clip = null;          // {sheet, r1,c1,r2,c2, cut}
    this.undoStack = []; this.redoStack = [];
    this.dialog = null;
    this.keytip = null;        // {tab, prefix, menu}
    this.ribbonTab = 'home';
    this.lastRepeat = null;
    this.saved = true; this.saveCount = 0;
    this.fileName = 'Book1.xlsx';
    this.view = { rows: 18, width: 980 };
    this.alt = { down: false, used: false };
    this.toast = null;
    this._cache = null;
  }
  Object.defineProperty(Book.prototype, 'sh', { get: function () { return this.sheets[this.active]; } });

  Book.prototype.touch = function () { this._cache = null; };
  Book.prototype.say = function (t) { this.toast = { text: t, at: Date.now() }; };

  // ----- 値 -----
  Book.prototype.value = function (r, c, sheet) {
    var sh = sheet || this.sh, x = sh.get(r, c);
    if (!x) return '';
    if (x.f === undefined) return x.v;
    if (!this._cache) this._cache = new Map();
    var ck = sh.name + '!' + K(r, c);
    if (this._cache.has(ck)) { var cv = this._cache.get(ck); if (cv === this._BUSY) return '#CIRC!'; return cv; }
    this._cache.set(ck, this._BUSY);
    var self = this, v;
    var get = function (rr, cc) { var q = self.value(rr, cc, sh); if (typeof q === 'string' && /^#(N\/A|[A-Z0-9\/]+[!?])$/.test(q)) throw new FErr(q); return q; };
    get.maxR = sh.used().r;
    try { v = evalFormula(x.f, get); }
    catch (e) { v = e instanceof FErr ? e.code : '#VALUE!'; }
    if (typeof v === 'number' && !isFinite(v)) v = '#NUM!';
    this._cache.set(ck, v);
    return v;
  };
  Book.prototype._BUSY = {};
  Book.prototype.display = function (r, c, sheet) {
    var sh = sheet || this.sh, x = sh.get(r, c);
    if (!x) return '';
    return formatValue(this.value(r, c, sh), x.fmt);
  };
  Book.prototype.raw = function (r, c) {
    var x = this.sh.get(r, c);
    if (!x) return '';
    if (x.f !== undefined) return x.f;
    if (typeof x.v === 'number' && x.fmt && x.fmt.nf === 'percent') return fmtGeneral(x.v * 100) + '%';
    return typeof x.v === 'number' ? fmtGeneral(x.v) : String(x.v === undefined ? '' : x.v);
  };
  Book.prototype.setRaw = function (r, c, text, sheet) {
    var sh = sheet || this.sh;
    text = String(text);
    if (text === '') { var ex = sh.get(r, c); if (ex) { ex.v = ''; delete ex.f; if (!ex.fmt) sh.cells.delete(K(r, c)); } this.touch(); return; }
    var x = sh.ensure(r, c);
    delete x.f;
    var t = text.replace(/,/g, '');
    if (text[0] === '=' && text.length > 1) { x.f = tidyFormula(text); x.v = ''; }
    else if (/^-?\d+(\.\d+)?$/.test(t)) x.v = parseFloat(t);
    else if (/^-?\d+(\.\d+)?%$/.test(t)) { x.v = parseFloat(t) / 100; x.fmt = x.fmt || {}; if (!x.fmt.nf || x.fmt.nf === 'general') x.fmt.nf = 'percent'; }
    else x.v = text;
    this.touch();
  };

  // ----- 初期データ投入（ミッション用） -----
  // rows: 2次元配列。文字列が '=' で始まれば数式。opts: {at:'B2', bold:[行index...]}
  Book.prototype.load = function (rows, at, sheet) {
    var sh = sheet || this.sh, o = parseA1(at || 'A1');
    for (var i = 0; i < rows.length; i++) for (var j = 0; j < rows[i].length; j++) {
      var v = rows[i][j];
      if (v === '' || v === null || v === undefined) continue;
      if (typeof v === 'number') sh.ensure(o.r + i, o.c + j).v = v;
      else this.setRaw(o.r + i, o.c + j, v, sh);
    }
    this.touch();
    return { r1: o.r, c1: o.c, r2: o.r + rows.length - 1, c2: o.c + (rows[0] ? rows[0].length : 1) - 1 };
  };
  Book.prototype.fmtRange = function (range, fmt, sheet) {
    var sh = sheet || this.sh, g = parseRange(range);
    for (var r = g.r1; r <= g.r2; r++) for (var c = g.c1; c <= g.c2; c++) { var x = sh.ensure(r, c); x.fmt = Object.assign({}, x.fmt, fmt); }
  };
  Book.prototype.select = function (range, active) {
    var sh = this.sh, g = parseRange(range), a = active ? parseA1(active) : { r: g.r1, c: g.c1 };
    var er = a.r === g.r1 ? g.r2 : g.r1, ec = a.c === g.c1 ? g.c2 : g.c1;
    sh.sel = { r1: g.r1, c1: g.c1, r2: g.r2, c2: g.c2, r: a.r, c: a.c, ar: a.r, ac: a.c, er: er, ec: ec, fullRow: false, fullCol: false };
    this.scrollTo(a.r, a.c);
  };
  Book.prototype.selectRows = function (a, b, activeCol) {
    var sh = this.sh, c = activeCol || 1;
    sh.sel = { r1: a, c1: 1, r2: b, c2: MAXC, r: a, c: c, ar: a, ac: c, er: b, ec: c, fullRow: true, fullCol: false };
    this.scrollTo(a, c);
  };
  Book.prototype.selectCols = function (a, b, activeRow) {
    var sh = this.sh, r = activeRow || 1;
    sh.sel = { r1: 1, c1: a, r2: MAXR, c2: b, r: r, c: a, ar: r, ac: a, er: r, ec: b, fullRow: false, fullCol: true };
    this.scrollTo(r, a);
  };
  Book.prototype.cell = function (addr, sheet) { var p = parseA1(addr); return (sheet || this.sh).get(p.r, p.c) || { v: '' }; };
  Book.prototype.val = function (addr, sheet) { var p = parseA1(addr); return this.value(p.r, p.c, sheet); };
  Book.prototype.selA1 = function () { var s = this.sh.sel; return rangeA1(s); };
  Book.prototype.activeA1 = function () { var s = this.sh.sel; return a1(s.r, s.c); };

  // ----- 元に戻す -----
  Book.prototype.snap = function () { return JSON.stringify({ sheets: this.sheets.map(function (s) { return s.serialize(); }), active: this.active }); };
  Book.prototype.restore = function (str) {
    var o = JSON.parse(str);
    this.sheets = o.sheets.map(Sheet.restore); this.active = o.active; this.touch();
  };
  Book.prototype.pushUndo = function () { this.undoStack.push(this.snap()); if (this.undoStack.length > 60) this.undoStack.shift(); this.redoStack = []; this.saved = false; };
  Book.prototype.undo = function () {
    if (!this.undoStack.length) return false;
    this.redoStack.push(this.snap()); this.restore(this.undoStack.pop()); this.clip = null; this.saved = false; return true;
  };
  Book.prototype.redo = function () {
    if (!this.redoStack.length) return false;
    this.undoStack.push(this.snap()); this.restore(this.redoStack.pop()); this.saved = false; return true;
  };

  // ----- 選択・移動 -----
  Book.prototype.setSel = function (r, c) {
    var sh = this.sh;
    sh.sel = { r1: r, c1: c, r2: r, c2: c, r: r, c: c, ar: r, ac: c, er: r, ec: c, fullRow: false, fullCol: false };
    this.scrollTo(r, c);
  };
  Book.prototype.isMulti = function () { var s = this.sh.sel; return s.r1 !== s.r2 || s.c1 !== s.c2; };

  Book.prototype.edge = function (r, c, dr, dc) {
    var sh = this.sh;
    function inb(rr, cc) { return rr >= 1 && cc >= 1 && rr <= MAXR && cc <= MAXC; }
    var nr = r + dr, nc = c + dc;
    if (!inb(nr, nc)) return { r: r, c: c };
    if (sh.has(r, c) && sh.has(nr, nc)) {
      while (inb(nr + dr, nc + dc) && sh.has(nr + dr, nc + dc)) { nr += dr; nc += dc; }
      return { r: nr, c: nc };
    }
    var best = null;
    sh.cells.forEach(function (x, k) {
      var p = k.split(','), rr = +p[0], cc = +p[1];
      if (!sh.has(rr, cc)) return;
      if (dr !== 0) { if (cc !== c) return; var d = (rr - r) * dr; if (d > 0 && (best === null || d < best)) best = d; }
      else { if (rr !== r) return; var d2 = (cc - c) * dc; if (d2 > 0 && (best === null || d2 < best)) best = d2; }
    });
    if (best !== null) return { r: r + dr * best, c: c + dc * best };
    return { r: dr > 0 ? MAXR : dr < 0 ? 1 : r, c: dc > 0 ? MAXC : dc < 0 ? 1 : c };
  };
  Book.prototype.step = function (r, c, dr, dc) {
    var sh = this.sh, nr = r + dr, nc = c + dc;
    while (nr >= 1 && nr <= MAXR && dr !== 0 && sh.hiddenRows[nr]) nr += dr;
    while (nc >= 1 && nc <= MAXC && dc !== 0 && sh.hiddenCols[nc]) nc += dc;
    if (nr < 1 || nc < 1 || nr > MAXR || nc > MAXC) return { r: r, c: c };
    return { r: nr, c: nc };
  };
  Book.prototype.applyExtent = function () {
    var s = this.sh.sel;
    if (s.fullRow && s.fullCol) return;
    if (s.fullRow) { s.r1 = Math.min(s.ar, s.er); s.r2 = Math.max(s.ar, s.er); s.c1 = 1; s.c2 = MAXC; }
    else if (s.fullCol) { s.c1 = Math.min(s.ac, s.ec); s.c2 = Math.max(s.ac, s.ec); s.r1 = 1; s.r2 = MAXR; }
    else { s.r1 = Math.min(s.ar, s.er); s.r2 = Math.max(s.ar, s.er); s.c1 = Math.min(s.ac, s.ec); s.c2 = Math.max(s.ac, s.ec); }
  };
  Book.prototype.move = function (dr, dc, o) {
    o = o || {};
    var sh = this.sh, s = sh.sel, p;
    sh.originCol = null;
    if (!o.shift) {
      p = o.ctrl ? this.edge(s.r, s.c, dr, dc) : this.step(s.r, s.c, dr, dc);
      this.setSel(p.r, p.c);
      return;
    }
    if (!s.fullRow && !s.fullCol && (s.r !== s.ar || s.c !== s.ac)) { s.ar = s.r; s.ac = s.c; s.er = s.r; s.ec = s.c; }
    if (s.fullRow && dc !== 0) return;
    if (s.fullCol && dr !== 0) return;
    p = o.ctrl ? this.edge(s.er, s.ec, dr, dc) : this.step(s.er, s.ec, dr, dc);
    s.er = p.r; s.ec = p.c;
    this.applyExtent();
    this.scrollTo(s.fullCol ? sh.scrollR : p.r, s.fullRow ? sh.scrollC : p.c);
  };
  Book.prototype.region = function (r, c) {
    var sh = this.sh, r1 = r, r2 = r, c1 = c, c2 = c, ch = true;
    function any(ra, ca, rb, cb) {
      for (var rr = Math.max(1, ra); rr <= rb; rr++) for (var cc = Math.max(1, ca); cc <= cb; cc++) if (sh.has(rr, cc)) return true;
      return false;
    }
    var guard = 0;
    while (ch && guard++ < 5000) {
      ch = false;
      if (r1 > 1 && any(r1 - 1, c1 - 1, r1 - 1, c2 + 1)) { r1--; ch = true; }
      if (any(r2 + 1, c1 - 1, r2 + 1, c2 + 1)) { r2++; ch = true; }
      if (c1 > 1 && any(r1 - 1, c1 - 1, r2 + 1, c1 - 1)) { c1--; ch = true; }
      if (any(r1 - 1, c2 + 1, r2 + 1, c2 + 1)) { c2++; ch = true; }
    }
    return { r1: r1, c1: c1, r2: r2, c2: c2 };
  };
  Book.prototype.selectAll = function () {
    var sh = this.sh, s = sh.sel, g = this.region(s.r, s.c);
    var single = g.r1 === g.r2 && g.c1 === g.c2;
    var already = s.r1 === g.r1 && s.r2 === g.r2 && s.c1 === g.c1 && s.c2 === g.c2;
    if (single || already) { s.r1 = 1; s.c1 = 1; s.r2 = MAXR; s.c2 = MAXC; s.fullRow = true; s.fullCol = true; }
    else { s.r1 = g.r1; s.c1 = g.c1; s.r2 = g.r2; s.c2 = g.c2; s.fullRow = false; s.fullCol = false; s.ar = s.r; s.ac = s.c; s.er = s.r === g.r1 ? g.r2 : g.r1; s.ec = s.c === g.c1 ? g.c2 : g.c1; }
  };
  Book.prototype.selectRow = function () {
    var s = this.sh.sel;
    if (s.fullCol) { s.fullRow = true; s.r1 = 1; s.r2 = MAXR; s.c1 = 1; s.c2 = MAXC; return; }
    s.fullRow = true; s.c1 = 1; s.c2 = MAXC;
    s.ar = s.r === s.r2 && s.r1 !== s.r2 ? s.r2 : s.r1; s.er = s.ar === s.r1 ? s.r2 : s.r1;
    s.ac = s.c; s.ec = s.c;
  };
  Book.prototype.selectCol = function () {
    var s = this.sh.sel;
    if (s.fullRow) { s.fullCol = true; s.r1 = 1; s.r2 = MAXR; s.c1 = 1; s.c2 = MAXC; return; }
    s.fullCol = true; s.r1 = 1; s.r2 = MAXR;
    s.ac = s.c === s.c2 && s.c1 !== s.c2 ? s.c2 : s.c1; s.ec = s.ac === s.c1 ? s.c2 : s.c1;
    s.ar = s.r; s.er = s.r;
  };
  // 選択範囲の中でアクティブセルだけ動かす（Enter / Tab）
  Book.prototype.cycle = function (dr, dc) {
    var s = this.sh.sel, r = s.r, c = s.c;
    var R2 = Math.min(s.r2, 5000), C2 = Math.min(s.c2, 500);
    if (dr) { r += dr; if (r > R2) { r = s.r1; c++; if (c > C2) c = s.c1; } else if (r < s.r1) { r = R2; c--; if (c < s.c1) c = C2; } }
    else { c += dc; if (c > C2) { c = s.c1; r++; if (r > R2) r = s.r1; } else if (c < s.c1) { c = C2; r--; if (r < s.r1) r = R2; } }
    s.r = r; s.c = c;
    this.scrollTo(r, c);
  };
  Book.prototype.afterEntry = function (how) {
    var sh = this.sh, s = sh.sel;
    if (how === 'stay') return;
    if (this.isMulti()) {
      if (how === 'down') this.cycle(1, 0); else if (how === 'up') this.cycle(-1, 0); else if (how === 'right') this.cycle(0, 1); else if (how === 'left') this.cycle(0, -1);
      return;
    }
    var oc = sh.originCol, p;
    if (how === 'right' || how === 'left') {
      if (oc === null) oc = s.c;
      p = this.step(s.r, s.c, 0, how === 'right' ? 1 : -1);
      this.setSel(p.r, p.c); sh.originCol = oc;
    } else if (how === 'down') {
      p = this.step(s.r, oc !== null ? oc : s.c, 1, 0);
      this.setSel(p.r, p.c); sh.originCol = null;
    } else if (how === 'up') {
      p = this.step(s.r, s.c, -1, 0);
      this.setSel(p.r, p.c); sh.originCol = null;
    }
  };

  // ----- スクロール -----
  Book.prototype.visibleCols = function (from) {
    var sh = this.sh, fc = sh.freeze ? sh.freeze.c : 0, w = this.view.width - HEAD_W, out = [], c;
    for (c = 1; c <= fc; c++) { if (sh.hiddenCols[c]) continue; out.push(c); w -= sh.width(c); }
    for (c = Math.max(from, fc + 1); c <= MAXC && w > 0; c++) { if (sh.hiddenCols[c]) continue; out.push(c); w -= sh.width(c); }
    return { cols: out, overflow: w < 0 };
  };
  Book.prototype.visibleRows = function () {
    var sh = this.sh, fr = sh.freeze ? sh.freeze.r : 0, n = this.view.rows, out = [], r;
    for (r = 1; r <= fr && out.length < n; r++) if (!sh.hiddenRows[r]) out.push(r);
    for (r = Math.max(sh.scrollR, fr + 1); r <= MAXR && out.length < n; r++) if (!sh.hiddenRows[r]) out.push(r);
    return out;
  };
  Book.prototype.scrollTo = function (r, c) {
    var sh = this.sh, fr = sh.freeze ? sh.freeze.r : 0, fc = sh.freeze ? sh.freeze.c : 0;
    if (sh.scrollR <= fr) sh.scrollR = fr + 1;
    if (sh.scrollC <= fc) sh.scrollC = fc + 1;
    if (r > fr) {
      if (r < sh.scrollR) sh.scrollR = r;
      else {
        var guard = 0;
        while (guard++ < 200) { var rows = this.visibleRows(); if (rows.indexOf(r) >= 0) break; if (r - sh.scrollR > this.view.rows * 2) { sh.scrollR = Math.max(fr + 1, r - (this.view.rows - fr) + 1); continue; } sh.scrollR++; }
      }
    }
    if (c > fc) {
      if (c < sh.scrollC) sh.scrollC = c;
      else {
        var g2 = 0;
        while (g2++ < 400) {
          var vc = this.visibleCols(sh.scrollC), idx = vc.cols.indexOf(c);
          if (idx >= 0 && !(idx === vc.cols.length - 1 && vc.overflow && vc.cols.length > fc + 1)) break;
          if (c - sh.scrollC > 60) { sh.scrollC = c - 8; continue; }
          sh.scrollC++;
        }
      }
    }
  };

  // ----- 編集 -----
  Book.prototype.startEnter = function (ch) { this.mode = 'enter'; this.edit = { text: ch, caret: ch.length }; };
  Book.prototype.startEdit = function () { var s = this.sh.sel, t = this.raw(s.r, s.c); this.mode = 'edit'; this.edit = { text: t, caret: t.length }; };
  Book.prototype.cancelEdit = function () { this.mode = 'ready'; this.edit = null; };
  Book.prototype.commit = function (how, all) {
    var sh = this.sh, s = sh.sel, text = this.edit.text;
    this.pushUndo();
    if (all) {
      var R2 = Math.min(s.r2, Math.max(sh.used().r, s.r1) + 200), C2 = Math.min(s.c2, Math.max(sh.used().c, s.c1) + 30);
      for (var r = s.r1; r <= R2; r++) for (var c = s.c1; c <= C2; c++) {
        this.setRaw(r, c, text[0] === '=' ? shiftFormula(tidyFormula(text), r - s.r, c - s.c) : text);
      }
    } else this.setRaw(s.r, s.c, text);
    this.mode = 'ready'; this.edit = null; this.clip = null;
    this.afterEntry(all ? 'stay' : how);
  };
  var POINT_AFTER = '=+-*/^(,:&<>';
  function refText(r, c, abs) { return (abs === 1 || abs === 3 ? '$' : '') + colName(c) + (abs === 1 || abs === 2 ? '$' : '') + r; }
  // 入力中の数式で、いま矢印キーを押すと「セルを指す」動きになるか
  Book.prototype.canPoint = function () {
    var ed = this.edit;
    return this.mode === 'enter' && !!ed && ed.text[0] === '=' && ed.caret === ed.text.length && (!!ed.point || POINT_AFTER.indexOf(ed.text[ed.text.length - 1]) >= 0);
  };
  Book.prototype.pointText = function () {
    var p = this.edit.point, a = refText(Math.min(p.ar, p.r), Math.min(p.ac, p.c), p.abs), b = refText(Math.max(p.ar, p.r), Math.max(p.ac, p.c), p.abs);
    return a === b ? a : a + ':' + b;
  };
  Book.prototype.pointMove = function (dr, dc, ctrl, shift) {
    var ed = this.edit, s = this.sh.sel, p = ed.point, to;
    if (!p) p = ed.point = { start: ed.text.length, ar: s.r, ac: s.c, r: s.r, c: s.c, abs: 0 };
    if (ctrl) to = this.edge(p.r, p.c, dr, dc);
    else to = { r: Math.min(MAXR, Math.max(1, p.r + dr)), c: Math.min(MAXC, Math.max(1, p.c + dc)) };
    p.r = to.r; p.c = to.c;
    if (!shift) { p.ar = p.r; p.ac = p.c; }
    ed.text = ed.text.slice(0, p.start) + this.pointText(); ed.caret = ed.text.length;
    this.scrollTo(p.r, p.c);
  };
  // 指している範囲（画面に点線で出す）。指していなければ null
  Book.prototype.pointRange = function () {
    var p = this.edit && this.edit.point;
    return p ? { r1: Math.min(p.ar, p.r), c1: Math.min(p.ac, p.c), r2: Math.max(p.ar, p.r), c2: Math.max(p.ac, p.c) } : null;
  };
  Book.prototype.toggleAbs = function () {
    var e = this.edit, re = /\$?[A-Za-z]{1,3}\$?\d+/g, m;
    if (e.point) { e.point.abs = (e.point.abs + 1) % 4; e.text = e.text.slice(0, e.point.start) + this.pointText(); e.caret = e.text.length; return true; }
    while ((m = re.exec(e.text))) {
      var st = m.index, en = st + m[0].length;
      if (e.caret >= st && e.caret <= en) {
        var p = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(m[0]), nx;
        var col = p[2].toUpperCase();
        if (!p[1] && !p[3]) nx = '$' + col + '$' + p[4];
        else if (p[1] && p[3]) nx = col + '$' + p[4];
        else if (!p[1] && p[3]) nx = '$' + col + p[4];
        else nx = col + p[4];
        e.text = e.text.slice(0, st) + nx + e.text.slice(en);
        e.caret = st + nx.length;
        return true;
      }
    }
    return false;
  };

  // ----- セル範囲ヘルパー -----
  Book.prototype.selBox = function () {
    var sh = this.sh, s = sh.sel, u = sh.used();
    return { r1: s.r1, c1: s.c1, r2: Math.min(s.r2, Math.max(u.r, s.r1)), c2: Math.min(s.c2, Math.max(u.c, s.c1)) };
  };
  Book.prototype.eachSel = function (fn, create) {
    var sh = this.sh, b = this.selBox();
    for (var r = b.r1; r <= b.r2; r++) for (var c = b.c1; c <= b.c2; c++) {
      var x = create ? sh.ensure(r, c) : sh.get(r, c);
      if (x) fn(x, r, c, b);
    }
  };
  function cleanCell(sh, r, c) { var x = sh.get(r, c); if (x && x.f === undefined && (x.v === '' || x.v === undefined) && (!x.fmt || !Object.keys(x.fmt).length)) sh.cells.delete(K(r, c)); }

  // ----- コマンド -----
  var REPEATABLE = { bold: 1, italic: 1, underline: 1, comma: 1, percent: 1, currency: 1, general: 1, borderOutline: 1, borderAll: 1, borderNone: 1, borderBottom: 1, borderTop: 1, borderLeft: 1, borderRight: 1,
    fill: 1, alignLeft: 1, alignCenter: 1, alignRight: 1, insertRow: 1, insertCol: 1, deleteRow: 1, deleteCol: 1, insert: 1, del: 1, hideRows: 1, hideCols: 1, clear: 1, clearFormats: 1, clearAll: 1, autofit: 1, decInc: 1, decDec: 1, setFmt: 1 };

  Book.prototype.cmd = function (name, arg, isRepeat) {
    var fn = this['c_' + name];
    if (!fn) { this.say('この機能は練習対象外です'); return false; }
    var ok = fn.call(this, arg);
    if (ok !== false && REPEATABLE[name] && !isRepeat) {
      var a = arg;
      if (name === 'bold' || name === 'italic' || name === 'underline') a = { force: !!(this.sh.get(this.sh.sel.r, this.sh.sel.c) || {}).fmt && !!this.sh.get(this.sh.sel.r, this.sh.sel.c).fmt[name[0]] };
      this.lastRepeat = { name: name, arg: a };
    }
    if (ok !== false && REPEATABLE[name] && isRepeat) { /* keep lastRepeat */ }
    return ok !== false;
  };
  var C = Book.prototype;

  function toggler(key) {
    return function (arg) {
      var sh = this.sh, s = sh.sel, cur = sh.get(s.r, s.c), on = arg && arg.force !== undefined ? arg.force : !(cur && cur.fmt && cur.fmt[key]);
      this.pushUndo();
      this.eachSel(function (x) { x.fmt = x.fmt || {}; if (on) x.fmt[key] = true; else delete x.fmt[key]; }, true);
    };
  }
  C.c_bold = toggler('b'); C.c_italic = toggler('i'); C.c_underline = toggler('u');
  function setFmt(patch) { return function () { this.pushUndo(); this.eachSel(function (x) { x.fmt = Object.assign(x.fmt || {}, patch); }, true); }; }
  C.c_comma = setFmt({ nf: 'comma', dec: 0 });
  C.c_percent = setFmt({ nf: 'percent', dec: 0 });
  C.c_currency = setFmt({ nf: 'currency', dec: 0 });
  C.c_general = function () { this.pushUndo(); this.eachSel(function (x) { if (x.fmt) { delete x.fmt.nf; delete x.fmt.dec; } }, false); };
  C.c_setFmt = function (patch) { this.pushUndo(); this.eachSel(function (x) { x.fmt = Object.assign(x.fmt || {}, patch); if (patch.nf === 'general') { delete x.fmt.nf; delete x.fmt.dec; } }, true); };
  C.c_decInc = function () { this.pushUndo(); this.eachSel(function (x) { x.fmt = x.fmt || {}; x.fmt.dec = Math.min(10, (x.fmt.dec || 0) + 1); if (!x.fmt.nf) x.fmt.nf = 'general'; }, true); };
  C.c_decDec = function () { this.pushUndo(); this.eachSel(function (x) { x.fmt = x.fmt || {}; x.fmt.dec = Math.max(0, (x.fmt.dec || 0) - 1); }, true); };
  C.c_alignLeft = setFmt({ al: 'l' }); C.c_alignCenter = setFmt({ al: 'c' }); C.c_alignRight = setFmt({ al: 'r' });
  C.c_fill = function (color) { this.pushUndo(); this.eachSel(function (x) { x.fmt = x.fmt || {}; if (color) x.fmt.fill = color; else delete x.fmt.fill; }, true); };
  C.c_fillPalette = function () { this.dialog = { type: 'palette', idx: 0 }; };

  function border(kind) {
    return function () {
      this.pushUndo();
      this.eachSel(function (x, r, c, b) {
        x.fmt = x.fmt || {};
        var bd = Object.assign({}, x.fmt.bd);
        if (kind === 'none') bd = {};
        else if (kind === 'all') bd = { t: 1, b: 1, l: 1, r: 1 };
        else {
          if ((kind === 'outline' || kind === 'top') && r === b.r1) bd.t = 1;
          if ((kind === 'outline' || kind === 'bottom') && r === b.r2) bd.b = 1;
          if ((kind === 'outline' || kind === 'left') && c === b.c1) bd.l = 1;
          if ((kind === 'outline' || kind === 'right') && c === b.c2) bd.r = 1;
        }
        if (Object.keys(bd).length) x.fmt.bd = bd; else delete x.fmt.bd;
      }, true);
    };
  }
  C.c_borderOutline = border('outline'); C.c_borderAll = border('all'); C.c_borderNone = border('none');
  C.c_borderBottom = border('bottom'); C.c_borderTop = border('top'); C.c_borderLeft = border('left'); C.c_borderRight = border('right');

  C.c_clear = function () { var sh = this.sh; this.pushUndo(); this.eachSel(function (x, r, c) { x.v = ''; delete x.f; cleanCell(sh, r, c); }, false); this.touch(); };
  C.c_clearFormats = function () { var sh = this.sh; this.pushUndo(); this.eachSel(function (x, r, c) { delete x.fmt; cleanCell(sh, r, c); }, false); };
  C.c_clearAll = function () { var sh = this.sh; this.pushUndo(); this.eachSel(function (x, r, c) { sh.cells.delete(K(r, c)); }, false); this.touch(); };

  C.c_copy = function () { var b = this.selBox(); this.clip = { sheet: this.active, r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c2, cut: false }; };
  C.c_cut = function () { var b = this.selBox(); this.clip = { sheet: this.active, r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c2, cut: true }; };
  C.c_paste = function (mode) {
    var cl = this.clip; if (!cl) { this.say('クリップボードが空です'); return false; }
    mode = mode || 'all';
    var src = this.sheets[cl.sheet], sh = this.sh, s = sh.sel, h = cl.r2 - cl.r1 + 1, w = cl.c2 - cl.c1 + 1;
    var b = this.selBox(), sh2 = b.r2 - b.r1 + 1, sw = b.c2 - b.c1 + 1;
    var th = (sh2 % h === 0 && !s.fullCol) ? sh2 : h, tw = (sw % w === 0 && !s.fullRow) ? sw : w;
    if (s.fullCol) th = h; if (s.fullRow) tw = w;
    this.pushUndo();
    var buf = [], self = this, i, j;
    for (i = 0; i < h; i++) { buf.push([]); for (j = 0; j < w; j++) { var x = src.get(cl.r1 + i, cl.c1 + j); buf[i].push(x ? { v: x.v, f: x.f, fmt: x.fmt ? clone(x.fmt) : undefined, val: self.value(cl.r1 + i, cl.c1 + j, src) } : null); } }
    if (cl.cut) for (i = 0; i < h; i++) for (j = 0; j < w; j++) src.cells.delete(K(cl.r1 + i, cl.c1 + j));
    for (i = 0; i < th; i++) for (j = 0; j < tw; j++) {
      var q = buf[i % h][j % w], r = s.r1 + i, c = s.c1 + j, dr = r - (cl.r1 + i % h), dc = c - (cl.c1 + j % w);
      var d = sh.ensure(r, c);
      if (mode === 'all' || mode === 'formulas') {
        d.v = q ? q.v : ''; delete d.f;
        if (q && q.f !== undefined) d.f = cl.cut ? q.f : shiftFormula(q.f, dr, dc);
      }
      if (mode === 'values') { d.v = q ? q.val : ''; delete d.f; }
      if (mode === 'all' || mode === 'formats') { if (q && q.fmt) d.fmt = clone(q.fmt); else delete d.fmt; }
      cleanCell(sh, r, c);
    }
    s.r2 = s.r1 + th - 1; s.c2 = s.c1 + tw - 1; s.fullRow = false; s.fullCol = false; s.r = s.r1; s.c = s.c1; s.ar = s.r1; s.ac = s.c1; s.er = s.r2; s.ec = s.c2;
    if (cl.cut) this.clip = null;
    this.touch();
  };
  C.c_pasteValues = function () { return this.c_paste('values'); };
  C.c_pasteFormats = function () { return this.c_paste('formats'); };
  C.c_pasteFormulas = function () { return this.c_paste('formulas'); };
  C.c_pasteSpecial = function () { if (!this.clip) { this.say('先にコピーしてください'); return false; } this.dialog = { type: 'pasteSpecial', idx: 0 }; };

  C.c_fillDown = function () {
    var sh = this.sh, b = this.selBox(), src, r, c, x;
    var from = b.r1 === b.r2 ? b.r1 - 1 : b.r1, start = b.r1 === b.r2 ? b.r1 : b.r1 + 1;
    if (from < 1) return false;
    this.pushUndo();
    for (c = b.c1; c <= b.c2; c++) { src = sh.get(from, c); for (r = start; r <= b.r2; r++) {
      if (!src) { sh.cells.delete(K(r, c)); continue; }
      x = sh.ensure(r, c); x.v = src.v; delete x.f; if (src.f !== undefined) x.f = shiftFormula(src.f, r - from, 0);
      if (src.fmt) x.fmt = clone(src.fmt); else delete x.fmt;
    } }
    this.touch();
  };
  C.c_fillRight = function () {
    var sh = this.sh, b = this.selBox(), src, r, c, x;
    var from = b.c1 === b.c2 ? b.c1 - 1 : b.c1, start = b.c1 === b.c2 ? b.c1 : b.c1 + 1;
    if (from < 1) return false;
    this.pushUndo();
    for (r = b.r1; r <= b.r2; r++) { src = sh.get(r, from); for (c = start; c <= b.c2; c++) {
      if (!src) { sh.cells.delete(K(r, c)); continue; }
      x = sh.ensure(r, c); x.v = src.v; delete x.f; if (src.f !== undefined) x.f = shiftFormula(src.f, 0, c - from);
      if (src.fmt) x.fmt = clone(src.fmt); else delete x.fmt;
    } }
    this.touch();
  };

  // 行・列の挿入削除
  Book.prototype.shiftCells = function (axis, at, count) {
    var sh = this.sh, next = new Map(), n = -count;
    sh.cells.forEach(function (x, k) {
      var p = k.split(','), r = +p[0], c = +p[1], v = axis === 'row' ? r : c;
      if (count < 0 && v >= at && v < at + n) return;
      if (v >= at) v += count;
      if (x.f !== undefined) x.f = adjustFormula(x.f, axis, at, count);
      next.set(axis === 'row' ? K(v, c) : K(r, v), x);
    });
    sh.cells = next;
    function shiftMap(m) { var o = {}; Object.keys(m).forEach(function (k) { var v = +k; if (count < 0 && v >= at && v < at + n) return; o[v >= at ? v + count : v] = m[k]; }); return o; }
    if (axis === 'row') sh.hiddenRows = shiftMap(sh.hiddenRows); else { sh.hiddenCols = shiftMap(sh.hiddenCols); sh.colW = shiftMap(sh.colW); }
    this.touch();
  };
  C.c_insertRow = function () { var s = this.sh.sel; this.pushUndo(); this.shiftCells('row', s.r1, Math.min(s.r2 - s.r1 + 1, 1000)); };
  C.c_insertCol = function () { var s = this.sh.sel; this.pushUndo(); this.shiftCells('col', s.c1, Math.min(s.c2 - s.c1 + 1, 200)); };
  C.c_deleteRow = function () { var s = this.sh.sel; this.pushUndo(); this.shiftCells('row', s.r1, -Math.min(s.r2 - s.r1 + 1, 1000)); };
  C.c_deleteCol = function () { var s = this.sh.sel; this.pushUndo(); this.shiftCells('col', s.c1, -Math.min(s.c2 - s.c1 + 1, 200)); };
  C.c_insert = function () {
    var s = this.sh.sel;
    if (s.fullRow && s.fullCol) return false;
    if (s.fullRow) return this.c_insertRow();
    if (s.fullCol) return this.c_insertCol();
    this.dialog = { type: 'insert', idx: 1 }; return false;
  };
  C.c_del = function () {
    var s = this.sh.sel;
    if (s.fullRow && s.fullCol) return false;
    if (s.fullRow) return this.c_deleteRow();
    if (s.fullCol) return this.c_deleteCol();
    this.dialog = { type: 'delete', idx: 1 }; return false;
  };
  C.c_insertDialog = function () { this.dialog = { type: 'insert', idx: 1 }; };
  C.c_deleteDialog = function () { this.dialog = { type: 'delete', idx: 1 }; };
  // セル単位のシフト（ダイアログ用の簡易実装）
  Book.prototype.shiftBlock = function (dir) {
    var sh = this.sh, b = this.selBox(), h = b.r2 - b.r1 + 1, w = b.c2 - b.c1 + 1, moves = [], r, c;
    this.pushUndo();
    sh.cells.forEach(function (x, k) {
      var p = k.split(','); r = +p[0]; c = +p[1];
      if (dir === 'down' && c >= b.c1 && c <= b.c2 && r >= b.r1) moves.push([r, c, r + h, c, x]);
      if (dir === 'right' && r >= b.r1 && r <= b.r2 && c >= b.c1) moves.push([r, c, r, c + w, x]);
      if (dir === 'up' && c >= b.c1 && c <= b.c2 && r >= b.r1) moves.push([r, c, r > b.r2 ? r - h : null, c, x]);
      if (dir === 'left' && r >= b.r1 && r <= b.r2 && c >= b.c1) moves.push([r, c, r, c > b.c2 ? c - w : null, x]);
    });
    moves.forEach(function (m) { sh.cells.delete(K(m[0], m[1])); });
    moves.forEach(function (m) { if (m[2] !== null && m[3] !== null) sh.cells.set(K(m[2], m[3]), m[4]); });
    this.touch();
  };
  C.c_hideRows = function () { var sh = this.sh, s = sh.sel; if (s.fullCol) return false; this.pushUndo(); for (var r = s.r1; r <= s.r2; r++) sh.hiddenRows[r] = true; };
  C.c_hideCols = function () { var sh = this.sh, s = sh.sel; if (s.fullRow) return false; this.pushUndo(); for (var c = s.c1; c <= s.c2; c++) sh.hiddenCols[c] = true; };
  C.c_unhideRows = function () { var sh = this.sh, s = sh.sel; this.pushUndo(); Object.keys(sh.hiddenRows).forEach(function (k) { if (+k >= s.r1 && +k <= s.r2) delete sh.hiddenRows[k]; }); };
  C.c_unhideCols = function () { var sh = this.sh, s = sh.sel; this.pushUndo(); Object.keys(sh.hiddenCols).forEach(function (k) { if (+k >= s.c1 && +k <= s.c2) delete sh.hiddenCols[k]; }); };

  C.c_autofit = function () {
    var sh = this.sh, b = this.selBox(), self = this, best = {};
    this.pushUndo();
    sh.cells.forEach(function (x, k) {
      var p = k.split(','), r = +p[0], c = +p[1];
      if (c < b.c1 || c > b.c2 || r < b.r1 || r > b.r2 || !sh.has(r, c)) return;
      var w = measure(self.display(r, c), x.fmt && x.fmt.b) + 14;
      if (sh.filter && sh.filter.r === r && c >= sh.filter.c1 && c <= sh.filter.c2) w += 16;
      if (!best[c] || w > best[c]) best[c] = w;
    });
    Object.keys(best).forEach(function (c) { sh.colW[c] = Math.max(28, Math.ceil(best[c])); });
  };
  C.c_freeze = function () {
    var sh = this.sh, s = sh.sel; this.pushUndo();
    if (sh.freeze) { sh.freeze = null; return; }
    if (s.r === 1 && s.c === 1) { this.say('A1 では固定する行・列がありません'); return; }
    sh.freeze = { r: s.r - 1, c: s.c - 1 }; sh.scrollR = s.r; sh.scrollC = s.c;
  };
  C.c_freezeTop = function () { this.pushUndo(); this.sh.freeze = { r: 1, c: 0 }; if (this.sh.scrollR < 2) this.sh.scrollR = 2; };
  C.c_freezeFirstCol = function () { this.pushUndo(); this.sh.freeze = { r: 0, c: 1 }; if (this.sh.scrollC < 2) this.sh.scrollC = 2; };
  C.c_gridlines = function () { this.pushUndo(); this.sh.gridlines = !this.sh.gridlines; };
  C.c_filter = function () {
    var sh = this.sh, s = sh.sel; this.pushUndo();
    if (sh.filter) { sh.filter = null; return; }
    var g = this.isMulti() && !s.fullRow && !s.fullCol ? this.selBox() : this.region(s.r, s.c);
    if (g.r1 === g.r2 && !sh.has(g.r1, g.c1)) { this.say('表の中のセルを選んでから実行します'); return false; }
    sh.filter = { r: g.r1, c1: g.c1, c2: g.c2, r2: g.r2 };
  };
  Book.prototype.sortRegion = function (desc) {
    var sh = this.sh, s = sh.sel, g = this.region(s.r, s.c), self = this;
    if (g.r2 - g.r1 < 2) { this.say('並べ替える表がありません'); return false; }
    this.pushUndo();
    var rows = [];
    for (var r = g.r1 + 1; r <= g.r2; r++) rows.push({ r: r, key: this.value(r, s.c) });
    function rank(v) { return v === '' ? 2 : typeof v === 'number' ? 0 : 1; }
    rows.sort(function (a, b) {
      var ra = rank(a.key), rb = rank(b.key);
      if (ra === 2 || rb === 2) return ra - rb || a.r - b.r;
      if (ra !== rb) return (ra - rb) * (desc ? -1 : 1);
      var d = ra === 0 ? a.key - b.key : String(a.key).localeCompare(String(b.key), 'ja');
      return (desc ? -d : d) || a.r - b.r;
    });
    var buf = rows.map(function (row) { var o = []; for (var c = g.c1; c <= g.c2; c++) o.push(sh.get(row.r, c)); return o; });
    rows.forEach(function (row, i) {
      var nr = g.r1 + 1 + i;
      for (var c = g.c1; c <= g.c2; c++) {
        var x = buf[i][c - g.c1];
        if (x) { if (x.f !== undefined && nr !== row.r) x = Object.assign({}, x, { f: shiftFormula(x.f, nr - row.r, 0) }); sh.cells.set(K(nr, c), x); }
        else sh.cells.delete(K(nr, c));
      }
    });
    self.touch();
  };
  C.c_sortAsc = function () { return this.sortRegion(false); };
  C.c_sortDesc = function () { return this.sortRegion(true); };

  C.c_autosum = function () {
    var sh = this.sh, s = sh.sel, self = this;
    function isNum(r, c) { return r >= 1 && c >= 1 && typeof self.value(r, c) === 'number'; }
    function upRange(r, c) { if (!isNum(r - 1, c)) return null; var t = r - 1; while (t > 1 && isNum(t - 1, c)) t--; return a1(t, c) + ':' + a1(r - 1, c); }
    function leftRange(r, c) { if (!isNum(r, c - 1)) return null; var t = c - 1; while (t > 1 && isNum(r, t - 1)) t--; return a1(r, t) + ':' + a1(r, c - 1); }
    if (this.isMulti() && !s.fullRow && !s.fullCol) {
      var b = this.selBox(), done = 0;
      this.pushUndo();
      for (var r = b.r1; r <= b.r2; r++) for (var c = b.c1; c <= b.c2; c++) {
        if (sh.has(r, c)) continue;
        var g = b.r1 === b.r2 ? (upRange(r, c) || leftRange(r, c)) : (leftRange(r, c) || upRange(r, c));
        if (g) { this.setRaw(r, c, '=SUM(' + g + ')'); done++; }
      }
      if (!done) { this.undoStack.pop(); return false; }
      return;
    }
    var rg = upRange(s.r, s.c) || leftRange(s.r, s.c);
    var t = '=SUM(' + (rg || '') + ')';
    this.mode = 'enter'; this.edit = { text: t, caret: rg ? t.length : t.length - 1 };
    return false;
  };

  C.c_save = function () { this.saved = true; this.saveCount++; this.say('保存しました'); };
  C.c_newSheet = function () {
    this.pushUndo();
    var n = this.sheets.length + 1, names = this.sheets.map(function (s) { return s.name; });
    while (names.indexOf('Sheet' + n) >= 0) n++;
    this.sheets.splice(this.active, 0, new Sheet('Sheet' + n));
  };
  C.c_nextSheet = function () { if (this.active < this.sheets.length - 1) { this.active++; } };
  C.c_prevSheet = function () { if (this.active > 0) { this.active--; } };
  C.c_renameSheet = function () { this.dialog = { type: 'rename', text: this.sh.name, fresh: true }; };
  C.c_formatDialog = function () {
    var x = this.sh.get(this.sh.sel.r, this.sh.sel.c), nf = (x && x.fmt && x.fmt.nf) || 'general';
    var i = FORMAT_LIST.findIndex(function (f) { return f.nf === nf; });
    this.dialog = { type: 'format', idx: Math.max(0, i) };
  };
  var FORMAT_LIST = [
    { label: '標準', nf: 'general', sample: '1234.5' }, { label: '数値（桁区切り）', nf: 'comma', sample: '1,235' },
    { label: '通貨', nf: 'currency', sample: '¥1,235' }, { label: 'パーセンテージ', nf: 'percent', sample: '15%' }
  ];
  var PASTE_LIST = [
    { label: 'すべて', tip: 'A', mode: 'all' }, { label: '数式', tip: 'F', mode: 'formulas' },
    { label: '値', tip: 'V', mode: 'values' }, { label: '書式', tip: 'T', mode: 'formats' }
  ];
  var INSERT_LIST = [
    { label: '右方向にシフト', tip: 'I', act: 'right' }, { label: '下方向にシフト', tip: 'D', act: 'down' },
    { label: '行全体', tip: 'R', act: 'row' }, { label: '列全体', tip: 'C', act: 'col' }
  ];
  var DELETE_LIST = [
    { label: '左方向にシフト', tip: 'L', act: 'left' }, { label: '上方向にシフト', tip: 'U', act: 'up' },
    { label: '行全体', tip: 'R', act: 'row' }, { label: '列全体', tip: 'C', act: 'col' }
  ];

  // ---------- キー処理 ----------
  var MODS = { Control: 1, Shift: 1, Alt: 1, Meta: 1, CapsLock: 1, OS: 1, AltGraph: 1 };
  function letterOf(e) {
    if (/^Key[A-Z]$/.test(e.code || '')) return e.code.slice(3);
    if (/^Digit\d$/.test(e.code || '')) return e.code.slice(5);
    if (/^Numpad\d$/.test(e.code || '')) return e.code.slice(6);
    return e.key && e.key.length === 1 ? e.key.toUpperCase() : '';
  }
  var ARROWS = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };

  // e: {key, code, ctrl, shift, alt}。戻り値 true=何かした
  Book.prototype.handleKey = function (e) {
    if (e.key === 'Alt') { if (!this.alt.down) { this.alt.down = true; this.alt.used = false; } return false; }
    if (MODS[e.key]) return false;
    if (this.alt.down && !e.alt) this.alt.down = false;
    if (this.alt.down) this.alt.used = true;
    this.toast = null;
    if (this.dialog) return this.dialogKey(e);
    if (this.keytip) return this.keytipKey(e);
    if (this.mode !== 'ready') return this.editKey(e);
    return this.readyKey(e);
  };
  // Alt を単独で離したらキーヒント表示。戻り値 true=1打として数える
  Book.prototype.handleKeyUp = function (e) {
    if (e.key !== 'Alt') return false;
    var tap = this.alt.down && !this.alt.used;
    this.alt.down = false; this.alt.used = false;
    if (!tap || this.dialog || this.mode !== 'ready') return false;
    this.keytip = this.keytip ? null : { tab: null, prefix: '', menu: null };
    return true;
  };

  Book.prototype.readyKey = function (e) {
    var key = e.key, code = e.code || '', ctrl = !!e.ctrl, shift = !!e.shift, alt = !!e.alt, sh = this.sh, s = sh.sel;
    var L = /^Key[A-Z]$/.test(code) ? code.slice(3) : '', D = /^Digit\d$/.test(code) ? code.slice(5) : '';

    if (ARROWS[key]) {
      if (alt) { if (key === 'ArrowDown') this.say('ここにはプルダウンがありません'); else this.say('この操作は練習対象外です'); return true; }
      this.move(ARROWS[key][0], ARROWS[key][1], { shift: shift, ctrl: ctrl }); return true;
    }
    if (alt && !ctrl) {
      if (key === '=' || (code === 'Equal' && !shift)) { this.cmd('autosum'); return true; }
      if (L || D) { this.keytip = { tab: null, prefix: '', menu: null }; return this.keytipKey(e); }
      return false;
    }
    if (key === 'F10' && !shift) { this.keytip = { tab: null, prefix: '', menu: null }; return true; }
    if (key === 'Home') {
      var fr = sh.freeze ? sh.freeze.r : 0, fc = sh.freeze ? sh.freeze.c : 0;
      var tr = ctrl ? fr + 1 : s.r, tc = fc + 1;
      if (shift) { s.er = ctrl ? tr : s.er; s.ec = tc; if (s.r !== s.ar || s.c !== s.ac) { s.ar = s.r; s.ac = s.c; } s.fullRow = s.fullCol = false; this.applyExtent(); this.scrollTo(s.er, s.ec); }
      else { this.setSel(tr, tc); if (ctrl) { sh.scrollR = fr + 1; sh.scrollC = fc + 1; } }
      sh.originCol = null; return true;
    }
    if (key === 'End' && ctrl) {
      var u = sh.usedData();
      if (shift) { if (s.r !== s.ar || s.c !== s.ac) { s.ar = s.r; s.ac = s.c; } s.er = u.r; s.ec = u.c; s.fullRow = s.fullCol = false; this.applyExtent(); this.scrollTo(u.r, u.c); }
      else this.setSel(u.r, u.c);
      return true;
    }
    if (key === 'PageDown' || key === 'PageUp') {
      var dir = key === 'PageDown' ? 1 : -1;
      if (ctrl) { this.cmd(dir > 0 ? 'nextSheet' : 'prevSheet'); return true; }
      var n = Math.max(1, this.view.rows - (sh.freeze ? sh.freeze.r : 0) - 1), nr = Math.min(MAXR, Math.max(1, s.r + dir * n));
      sh.scrollR = Math.max(1, sh.scrollR + dir * n); this.setSel(nr, s.c); return true;
    }
    if (key === 'Tab') { this.afterEntry(shift ? 'left' : 'right'); return true; }
    if (key === 'Enter') {
      if (this.clip && !this.clip.cut && !ctrl) { this.cmd('paste'); this.clip = null; return true; }
      if (this.clip && this.clip.cut) { this.cmd('paste'); return true; }
      this.afterEntry(shift ? 'up' : 'down'); return true;
    }
    if (key === 'Escape') { this.clip = null; return true; }
    if (key === 'F2') { this.startEdit(); return true; }
    if (key === 'F4') { if (this.lastRepeat) this.cmd(this.lastRepeat.name, this.lastRepeat.arg, true); else this.say('繰り返す操作がありません'); return true; }
    if (key === 'F11' && shift) { this.cmd('newSheet'); return true; }
    if (key === 'Delete') { this.cmd('clear'); return true; }
    if (key === 'Backspace') { this.startEnter(''); return true; }

    if (ctrl) {
      if (alt && L === 'V') { this.cmd('pasteSpecial'); return true; }
      if (key === ' ' || code === 'Space') { if (shift) { this.selectAll(); this.selectAll(); } else this.selectCol(); return true; }
      if (key === '+' || code === 'NumpadAdd') { this.cmd('insert'); return true; }
      if (key === '-' || code === 'NumpadSubtract') { this.cmd('del'); return true; }
      if (shift) {
        if (key === '!' || D === '1') { this.cmd('comma'); return true; }
        if (key === '%' || D === '5') { this.cmd('percent'); return true; }
        if (key === '$' || D === '4') { this.cmd('currency'); return true; }
        if (key === '~') { this.cmd('general'); return true; }
        if (key === '&') { this.cmd('borderOutline'); return true; }
        if (key === '_') { this.cmd('borderNone'); return true; }
        if (L === 'L') { this.cmd('filter'); return true; }
        if (D === '9' || key === '(') { this.cmd('unhideRows'); return true; }
        if (D === '0' || key === ')') { this.cmd('unhideCols'); return true; }
        if (L === 'Z') { this.redo(); return true; }
        return false;
      }
      switch (L) {
        case 'A': this.selectAll(); return true;
        case 'B': this.cmd('bold'); return true;
        case 'I': this.cmd('italic'); return true;
        case 'U': this.cmd('underline'); return true;
        case 'C': this.cmd('copy'); return true;
        case 'X': this.cmd('cut'); return true;
        case 'V': this.cmd('paste'); return true;
        case 'Z': if (!this.undo()) this.say('これ以上戻せません'); return true;
        case 'Y': if (!this.redo()) this.say('やり直す操作がありません'); return true;
        case 'D': this.cmd('fillDown'); return true;
        case 'R': this.cmd('fillRight'); return true;
        case 'S': this.cmd('save'); return true;
      }
      if (D === '1') { this.cmd('formatDialog'); return true; }
      if (D === '9') { this.cmd('hideRows'); return true; }
      if (D === '0') { this.cmd('hideCols'); return true; }
      if (D === '2') { this.cmd('bold'); return true; }
      if (D === '3') { this.cmd('italic'); return true; }
      if (D === '4') { this.cmd('underline'); return true; }
      return false;
    }
    if (shift && (key === ' ' || code === 'Space')) { this.selectRow(); return true; }
    if (key && key.length === 1) { this.startEnter(key); return true; }
    return false;
  };

  Book.prototype.editKey = function (e) {
    var key = e.key, ctrl = !!e.ctrl, shift = !!e.shift, alt = !!e.alt, ed = this.edit;
    if (key === 'Escape') { this.cancelEdit(); return true; }
    if (key === 'Enter') {
      if (alt) { ed.text = ed.text.slice(0, ed.caret) + '\n' + ed.text.slice(ed.caret); ed.caret++; return true; }
      this.commit(shift ? 'up' : 'down', ctrl); return true;
    }
    if (key === 'Tab') { this.commit(shift ? 'left' : 'right'); return true; }
    if (key === 'F2') { this.mode = this.mode === 'edit' ? 'enter' : 'edit'; ed.point = null; return true; }
    if (key === 'F4') { this.toggleAbs(); return true; }
    if (ARROWS[key]) {
      if (this.canPoint()) { this.pointMove(ARROWS[key][0], ARROWS[key][1], ctrl, shift); return true; }
      if (this.mode === 'enter') { this.commit('stay'); this.move(ARROWS[key][0], ARROWS[key][1], {}); return true; }
      if (key === 'ArrowLeft') ed.caret = Math.max(0, ed.caret - 1);
      if (key === 'ArrowRight') ed.caret = Math.min(ed.text.length, ed.caret + 1);
      return true;
    }
    ed.point = null;                                   // 矢印以外を押したら、指す動きは終わり（入れた参照は残る）
    if (key === 'Home') { ed.caret = 0; return true; }
    if (key === 'End') { ed.caret = ed.text.length; return true; }
    if (key === 'Backspace') { if (ed.caret > 0) { ed.text = ed.text.slice(0, ed.caret - 1) + ed.text.slice(ed.caret); ed.caret--; } return true; }
    if (key === 'Delete') { ed.text = ed.text.slice(0, ed.caret) + ed.text.slice(ed.caret + 1); return true; }
    if (ctrl || alt) return false;
    if (key && key.length === 1) { ed.text = ed.text.slice(0, ed.caret) + key + ed.text.slice(ed.caret); ed.caret++; return true; }
    return false;
  };

  Book.prototype.tabDef = function (id) { return RIBBON.find(function (t) { return t.id === id; }); };
  Book.prototype.keytipKey = function (e) {
    var kt = this.keytip, ch = letterOf(e);
    if (e.key === 'Escape') {
      if (kt.menu) kt.menu = null; else if (kt.prefix) kt.prefix = ''; else if (kt.tab) kt.tab = null; else this.keytip = null;
      return true;
    }
    if (!ch || !/^[A-Z0-9]$/.test(ch)) { this.keytip = null; return true; }
    if (!kt.tab) {
      var t = RIBBON.find(function (x) { return x.tip === ch; });
      if (!t) { this.say('そのキーのタブはありません'); return true; }
      if (!t.groups.length) { this.keytip = null; this.say('「' + t.label + '」タブは練習対象外です'); return true; }
      kt.tab = t.id; this.ribbonTab = t.id; return true;
    }
    if (kt.menu) {
      var it = kt.menu.menu.find(function (x) { return x.tip === ch; });
      if (!it) { this.say('そのキーの項目はありません'); return true; }
      this.keytip = null; this.cmd(it.cmd); return true;
    }
    var pre = kt.prefix + ch, items = [];
    this.tabDef(kt.tab).groups.forEach(function (g) { g.items.forEach(function (x) { items.push(x); }); });
    var exact = items.find(function (x) { return x.tip === pre; });
    if (exact) {
      if (exact.menu) { kt.menu = exact; kt.prefix = ''; return true; }
      this.keytip = null; this.cmd(exact.cmd); return true;
    }
    if (items.some(function (x) { return x.tip.indexOf(pre) === 0; })) { kt.prefix = pre; return true; }
    this.say('そのキーのボタンはありません'); kt.prefix = '';
    return true;
  };

  Book.prototype.dialogKey = function (e) {
    var d = this.dialog, key = e.key, ch = letterOf(e), list, i;
    if (key === 'Escape') { this.dialog = null; return true; }
    if (d.type === 'rename') {
      if (key === 'Enter') { var nm = d.text.trim(); if (nm) { this.pushUndo(); this.sh.name = nm.slice(0, 31); } this.dialog = null; return true; }
      if (key === 'Backspace') { d.text = d.fresh ? '' : d.text.slice(0, -1); d.fresh = false; return true; }
      if (key && key.length === 1 && !e.ctrl && !e.alt) { d.text = (d.fresh ? '' : d.text) + key; d.fresh = false; return true; }
      return true;
    }
    if (d.type === 'palette') {
      if (key === 'ArrowRight') d.idx = Math.min(PALETTE.length - 1, d.idx + 1);
      else if (key === 'ArrowLeft') d.idx = Math.max(0, d.idx - 1);
      else if (key === 'Enter' || key === ' ') { this.dialog = null; this.cmd('fill', PALETTE[d.idx].v); }
      else if (ch === 'N') { this.dialog = null; this.cmd('fill', ''); }
      return true;
    }
    list = d.type === 'format' ? FORMAT_LIST : d.type === 'pasteSpecial' ? PASTE_LIST : d.type === 'insert' ? INSERT_LIST : DELETE_LIST;
    if (key === 'ArrowDown') { d.idx = Math.min(list.length - 1, d.idx + 1); return true; }
    if (key === 'ArrowUp') { d.idx = Math.max(0, d.idx - 1); return true; }
    if (key === 'Enter') {
      var it = list[d.idx]; this.dialog = null;
      if (d.type === 'format') this.cmd('setFmt', { nf: it.nf, dec: 0 });
      else if (d.type === 'pasteSpecial') this.cmd('paste', it.mode);
      else if (d.type === 'insert') { if (it.act === 'row') this.cmd('insertRow'); else if (it.act === 'col') this.cmd('insertCol'); else this.shiftBlock(it.act); }
      else { if (it.act === 'row') this.cmd('deleteRow'); else if (it.act === 'col') this.cmd('deleteCol'); else this.shiftBlock(it.act); }
      return true;
    }
    if (ch && d.type !== 'format') { i = list.findIndex(function (x) { return x.tip === ch; }); if (i >= 0) d.idx = i; return true; }
    return true;
  };

  // 指定範囲の文字が列幅に収まっているか
  Book.prototype.fits = function (range) {
    var sh = this.sh, g = parseRange(range);
    for (var r = g.r1; r <= g.r2; r++) for (var c = g.c1; c <= g.c2; c++) {
      if (!sh.has(r, c)) continue;
      var x = sh.get(r, c);
      if (measure(this.display(r, c), x.fmt && x.fmt.b) + 6 > sh.width(c)) return false;
    }
    return true;
  };
  // ステータスバーの集計
  Book.prototype.stats = function () {
    var b = this.selBox(), n = 0, cnt = 0, sum = 0;
    if ((b.r2 - b.r1 + 1) * (b.c2 - b.c1 + 1) > 20000 || !this.isMulti()) return null;
    for (var r = b.r1; r <= b.r2; r++) for (var c = b.c1; c <= b.c2; c++) {
      if (!this.sh.has(r, c)) continue;
      var v = this.value(r, c); cnt++;
      if (typeof v === 'number') { n++; sum += v; }
    }
    if (cnt < 2) return null;
    return { count: cnt, sum: n ? sum : null, avg: n ? sum / n : null };
  };

  root.XL = {
    Book: Book, Sheet: Sheet, MAXR: MAXR, MAXC: MAXC, DEFAULT_W: DEFAULT_W, ROW_H: ROW_H, HEAD_W: HEAD_W, FONT: FONT,
    RIBBON: RIBBON, PALETTE: PALETTE, FORMAT_LIST: FORMAT_LIST, PASTE_LIST: PASTE_LIST, INSERT_LIST: INSERT_LIST, DELETE_LIST: DELETE_LIST,
    colName: colName, colNum: colNum, parseA1: parseA1, parseRange: parseRange, a1: a1, rangeA1: rangeA1,
    measure: measure, formatValue: formatValue, shiftFormula: shiftFormula, adjustFormula: adjustFormula, evalFormula: evalFormula, MODS: MODS
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.XL;
})(typeof window !== 'undefined' ? window : globalThis);
