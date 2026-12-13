/* missions-excel.js — Excel のショートカット図鑑と、場面つきの課題（ミッション）定義
   1つのショートカット = 1項目(item)。項目ごとに複数の場面(variants)を持ち、毎回ちがう表・位置で出題する。
   キー表記: 'Ctrl+Shift+Down' 同時押し / 配列の要素を順番に押す / '...*3' は3回 / 'type:120' は文字入力
   {plus} {amp} {under} {eq} はキーボード配列（JIS/US）で実際のキーが変わる記号 */
(function (root) {
  'use strict';
  var XL = root.XL, KEYS = root.KEYS, A = XL.a1, MAXR = XL.MAXR;

  // ---------- 乱数 ----------
  function RNG(seed) {
    var a = seed >>> 0;
    function next() { a |= 0; a = a + 0x6D2B79F5 | 0; var t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }
    return {
      next: next,
      int: function (lo, hi) { return lo + Math.floor(next() * (hi - lo + 1)); },
      pick: function (arr) { return arr[Math.floor(next() * arr.length)]; },
      shuffle: function (arr) { var o = arr.slice(); for (var i = o.length - 1; i > 0; i--) { var j = Math.floor(next() * (i + 1)); var t = o[i]; o[i] = o[j]; o[j] = t; } return o; }
    };
  }

  // ---------- 表データ ----------
  var STORES = ['渋谷店', '新宿店', '池袋店', '横浜店', '大宮店', '千葉店', '梅田店', '難波店', '京都店', '神戸店', '名古屋店', '博多店', '札幌店', '仙台店', '広島店', '金沢店', '静岡店', '熊本店', '新潟店', '岡山店', '高松店', '那覇店', '川崎店', '立川店', '柏店', '町田店', '天王寺店', '三宮店', '栄店', '天神店', '品川店', '上野店', '吉祥寺店', '船橋店', '浦和店', '藤沢店', '奈良店', '姫路店', '岐阜店', '長崎店', '松山店', '大分店'];
  var DIVS = ['食品事業', '飲料事業', '化粧品事業', '医薬事業', '物流事業', '不動産事業', 'IT事業', '海外事業'];
  var COSTS = ['人件費', '原材料費', '物流費', '広告宣伝費', '減価償却費', '賃借料', '外注費', '水道光熱費', '研究開発費'];
  var MONTHS = ['4月', '5月', '6月', '7月', '8月', '9月', '10月', '11月', '12月', '1月', '2月', '3月'];
  var FILES = ['売上分析_v3.xlsx', '店舗別PL_作業中.xlsx', '市場規模_試算.xlsx', 'コスト内訳_0412.xlsx', 'KPI一覧_共有用.xlsx', '事業計画_ドラフト.xlsx'];
  var WHO = ['マネージャー', '先輩', 'クライアント担当', '自分メモ'];

  function sales(rng, n, m, scale) {
    var pool = rng.shuffle(STORES), names = [], rows = [['店舗'].concat(MONTHS.slice(0, m))];
    for (var q = 0; q < n; q++) names.push(q < pool.length ? pool[q] : pool[q % pool.length].replace('店', '第' + (Math.floor(q / pool.length) + 1) + '店'));
    names.forEach(function (nm) { var row = [nm]; for (var j = 0; j < m; j++) row.push(rng.int(12, 95) * (scale || 10)); rows.push(row); });
    return rows;
  }
  function pnl(rng, n) {
    var names = rng.shuffle(DIVS).slice(0, n), rows = [['事業部', '売上', '営業利益']];
    names.forEach(function (nm) { var s = rng.int(20, 180) * 100; rows.push([nm, s, Math.round(s * rng.int(4, 22) / 100)]); });
    return rows;
  }
  function costs(rng, n) {
    var names = rng.shuffle(COSTS).slice(0, n), rows = [['費目', '金額']];
    names.forEach(function (nm) { rows.push([nm, rng.int(15, 420) * 10]); });
    return rows;
  }
  // 表を置いて位置情報を返す。g.R0=見出し行, g.R1=最初のデータ行, g.RL=最後の行, g.C0=左端列, g.CL=右端列
  function put(b, rows, at, style) {
    var g = b.load(rows, at);
    var o = { R0: g.r1, R1: g.r1 + 1, RL: g.r2, C0: g.c1, CL: g.c2, n: rows.length - 1, m: rows[0].length - 1 };
    o.all = A(o.R0, o.C0) + ':' + A(o.RL, o.CL);
    o.head = A(o.R0, o.C0) + ':' + A(o.R0, o.CL);
    o.nums = A(o.R1, o.C0 + 1) + ':' + A(o.RL, o.CL);
    if (style !== false) b.fmtRange(o.head, { b: true, fill: '#ddebf7' });
    return o;
  }
  function origin(rng) { return rng.pick(['A1', 'B2', 'B2', 'B3']); }

  // ---------- ゴール判定の部品 ----------
  function ready(b) { return b.mode === 'ready' && !b.dialog && !b.keytip; }
  function selIs(b, range) { var s = b.sh.sel; return ready(b) && !s.fullRow && !s.fullCol && b.selA1() === range; }
  function atCell(b, addr) { return ready(b) && !b.isMulti() && b.activeA1() === addr; }
  function every(range, fn) { var g = XL.parseRange(range); for (var r = g.r1; r <= g.r2; r++) for (var c = g.c1; c <= g.c2; c++) if (!fn(r, c)) return false; return true; }
  function fmtAll(b, range, pred) { return every(range, function (r, c) { var x = b.sh.get(r, c); return pred((x && x.fmt) || {}, x); }); }
  function valsOf(b, range) { var o = []; every(range, function (r, c) { o.push(b.value(r, c)); return true; }); return o; }
  function same(a, b2) { return JSON.stringify(a) === JSON.stringify(b2); }

  // ---------- 項目定義 ----------
  var LEVELS = [
    { id: 1, name: '移動と選択', sub: 'マウスに手を伸ばす回数を一番減らせるところ' },
    { id: 2, name: '入力と編集', sub: '打つ・直す・戻す・コピーする' },
    { id: 3, name: '書式', sub: '太字・桁区切り・罫線を一瞬で' },
    { id: 4, name: '行・列・シート', sub: '表の形を変える' },
    { id: 5, name: 'Alt リボン操作', sub: 'Alt から順番に押して、リボンのボタンを全部キーで' },
    { id: 6, name: '数式と貼り付け', sub: '合計・値貼り付け・絶対参照' },
    { id: 7, name: '実戦コンボ', sub: '覚えた技をつなげて、資料を仕上げる' },
    { id: 8, name: '関数', sub: 'IF・SUMIF・VLOOKUP。数式は矢印キーでセルを指して組み立てる' }
  ];

  var ITEMS = [];
  function item(o) { ITEMS.push(o); }
  function M(o) { o.file = o.file || null; return o; }

  // ===== Lv1 移動と選択 =====
  item({
    id: 'nav.jump', level: 1, title: 'データの端までジャンプ', keys: ['Ctrl+{arrow}'], mouse: 5,
    what: 'データが続いている端のセルまで一気に移動する。',
    when: '長い表の一番下や右端を確認したいとき。スクロールの代わりに使う。',
    tip: '途中に空白セルがあるとそこで止まる。「止まった場所＝データの切れ目」のチェックにもなる。',
    variants: [
      function (rng) { var g; return M({ prompt: 'このリスト、<b>最後の店舗</b>はどこだっけ？ 一番下まで飛んで。', par: 1, keys: ['Ctrl+Down'],
        setup: function (b) { g = put(b, sales(rng, rng.int(22, 40), 3), origin(rng)); b.select(A(g.R0, g.C0)); this.ghost = A(g.RL, g.C0); },
        goal: function (b) { return atCell(b, A(g.RL, g.C0)); } }); },
      function (rng) { var g; return M({ prompt: '表の一番下にいる。<b>見出しの行</b>まで一気に戻って。', par: 1, keys: ['Ctrl+Up'],
        setup: function (b) { g = put(b, sales(rng, rng.int(22, 40), 3), origin(rng)); b.select(A(g.RL, g.C0 + 1)); this.ghost = A(g.R0, g.C0 + 1); },
        goal: function (b) { return atCell(b, A(g.R0, g.C0 + 1)); } }); },
      function (rng) { var g, k; return M({ prompt: 'この店舗の <b>3月（右端）</b>の数字を見たい。', par: 1, keys: ['Ctrl+Right'],
        setup: function (b) { g = put(b, sales(rng, 6, 12), origin(rng)); k = rng.int(1, 5); b.select(A(g.R0 + k, g.C0)); this.ghost = A(g.R0 + k, g.CL); },
        goal: function (b) { return atCell(b, A(g.R0 + k, g.CL)); } }); },
      function (rng) { var g, k; return M({ prompt: '右端まで来た。<b>店舗名の列</b>まで一気に戻って。', par: 1, keys: ['Ctrl+Left'],
        setup: function (b) { g = put(b, sales(rng, 6, 12), origin(rng)); k = rng.int(1, 5); b.select(A(g.R0 + k, g.CL)); this.ghost = A(g.R0 + k, g.C0); },
        goal: function (b) { return atCell(b, A(g.R0 + k, g.C0)); } }); },
      function (rng) { var g; return M({ prompt: '表の<b>右下の角</b>（最後の店舗の3月）まで行って。', par: 2, keys: ['Ctrl+Down', 'Ctrl+Right'],
        setup: function (b) { g = put(b, sales(rng, rng.int(20, 34), 12), origin(rng)); b.select(A(g.R0, g.C0)); this.ghost = A(g.RL, g.CL); },
        goal: function (b) { return atCell(b, A(g.RL, g.CL)); } }); }
    ]
  });
  item({
    id: 'nav.home', level: 1, title: 'A1 に戻る', keys: ['Ctrl+Home'], mouse: 4,
    what: 'シートの先頭（A1）へ一発で移動する。',
    when: '表の奥で迷子になったとき。ファイルを人に渡す前に、カーソルを A1 に戻しておく作法にも使う。',
    variants: [
      function (rng) { var g; return M({ prompt: 'シートの奥まで来てしまった。<b>A1</b> に一発で戻って。', par: 1, keys: ['Ctrl+Home'], ghost: 'A1',
        setup: function (b) { g = put(b, sales(rng, rng.int(40, 70), 12), 'A1'); b.select(A(g.RL - rng.int(2, 9), g.CL - rng.int(0, 3))); },
        goal: function (b) { return atCell(b, 'A1'); } }); },
      function (rng) { var g; return M({ prompt: '渡す前の作法。開いた人が迷わないよう、カーソルを <b>A1</b> に戻しておいて。', par: 1, keys: ['Ctrl+Home'], ghost: 'A1',
        setup: function (b) { g = put(b, pnl(rng, 6), 'B3'); b.load([['事業部別 損益サマリー']], 'B1'); b.fmtRange('B1', { b: true }); b.select(A(g.RL, g.CL)); },
        goal: function (b) { return atCell(b, 'A1'); } }); }
    ]
  });
  item({
    id: 'sel.extend', level: 1, title: '範囲を選択する', keys: ['Shift+{arrow}'], mouse: 4,
    what: '今のセルを起点に、矢印の方向へ選択範囲を1セルずつ広げる。',
    when: '数セルだけ選びたいとき。ドラッグより狙いが正確。',
    tip: '広げすぎたら反対向きの矢印で縮められる。',
    variants: [
      function (rng) { var g; return M({ prompt: '<b>一番上の店舗の3か月分</b>（3セル）を選択して。', par: 2, keys: ['Shift+Right*2'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); b.select(A(g.R1, g.C0 + 1)); this.ghost = A(g.R1, g.C0 + 1) + ':' + A(g.R1, g.CL); },
        goal: function (b) { return selIs(b, A(g.R1, g.C0 + 1) + ':' + A(g.R1, g.CL)); } }); },
      function (rng) { var g; return M({ prompt: '4月の<b>上から3店舗分</b>を選択して。', par: 2, keys: ['Shift+Down*2'],
        setup: function (b) { g = put(b, sales(rng, 6, 3), origin(rng)); b.select(A(g.R1, g.C0 + 1)); this.ghost = A(g.R1, g.C0 + 1) + ':' + A(g.R1 + 2, g.C0 + 1); },
        goal: function (b) { return selIs(b, A(g.R1, g.C0 + 1) + ':' + A(g.R1 + 2, g.C0 + 1)); } }); },
      function (rng) { var g; return M({ prompt: '<b>上2店舗 × 4〜5月</b>の4セルを選択して。', par: 2, keys: ['Shift+Right', 'Shift+Down'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); b.select(A(g.R1, g.C0 + 1)); this.ghost = A(g.R1, g.C0 + 1) + ':' + A(g.R1 + 1, g.C0 + 2); },
        goal: function (b) { return selIs(b, A(g.R1, g.C0 + 1) + ':' + A(g.R1 + 1, g.C0 + 2)); } }); },
      function (rng) { var g; return M({ prompt: '<b>上3店舗 × 3か月</b>の9セルを選択して。', par: 4, keys: ['Shift+Right*2', 'Shift+Down*2'],
        setup: function (b) { g = put(b, sales(rng, 6, 3), origin(rng)); b.select(A(g.R1, g.C0 + 1)); this.ghost = A(g.R1, g.C0 + 1) + ':' + A(g.R1 + 2, g.CL); },
        goal: function (b) { return selIs(b, A(g.R1, g.C0 + 1) + ':' + A(g.R1 + 2, g.CL)); } }); }
    ]
  });
  item({
    id: 'sel.jump', level: 1, title: '端まで一気に選択', keys: ['Ctrl+Shift+{arrow}'], mouse: 6,
    what: 'データの端まで、まとめて選択する。Ctrl+矢印（ジャンプ）に Shift（選択）を足した形。',
    when: '1列・1行・表の数字全部を選びたいとき。選ぶと右下に合計が出るので、検算にも使う。',
    variants: [
      function (rng) { var g; return M({ prompt: '<b>4月の数字を全部</b>選択して。（右下に合計が出る）', par: 1, keys: ['Ctrl+Shift+Down'],
        setup: function (b) { g = put(b, sales(rng, rng.int(12, 30), 3), origin(rng)); b.select(A(g.R1, g.C0 + 1)); this.ghost = A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1); },
        goal: function (b) { return selIs(b, A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1)); } }); },
      function (rng) { var g, k; return M({ prompt: 'この店舗の<b>12か月分を全部</b>選択して。', par: 1, keys: ['Ctrl+Shift+Right'],
        setup: function (b) { g = put(b, sales(rng, 6, 12), origin(rng)); k = rng.int(1, 5); b.select(A(g.R0 + k, g.C0 + 1)); this.ghost = A(g.R0 + k, g.C0 + 1) + ':' + A(g.R0 + k, g.CL); },
        goal: function (b) { return selIs(b, A(g.R0 + k, g.C0 + 1) + ':' + A(g.R0 + k, g.CL)); } }); },
      function (rng) { var g; return M({ prompt: '<b>数字の部分を全部</b>選択して。（見出しと店舗名は除く）', par: 2, keys: ['Ctrl+Shift+Right', 'Ctrl+Shift+Down'],
        setup: function (b) { g = put(b, sales(rng, rng.int(10, 24), 6), origin(rng)); b.select(A(g.R1, g.C0 + 1)); this.ghost = g.nums; },
        goal: function (b) { return selIs(b, g.nums); } }); }
    ]
  });
  item({
    id: 'sel.all', level: 1, title: '表全体を選択', keys: ['Ctrl+A'], mouse: 5,
    what: '今いるセルを含む表（ひとかたまりのデータ）を全部選択する。もう一度押すとシート全体。',
    when: '表に罫線・書式・列幅調整をまとめてかける前。',
    variants: [
      function (rng) { var g; return M({ prompt: '<b>表全体</b>を選択して。', par: 1, keys: ['Ctrl+A'],
        setup: function (b) { g = put(b, sales(rng, rng.int(6, 12), 4), origin(rng)); b.select(A(g.R1 + rng.int(0, 3), g.C0 + rng.int(0, 3))); this.ghost = g.all; },
        goal: function (b) { return selIs(b, g.all); } }); },
      function (rng) { var g, g2; return M({ prompt: '<b>右側の表だけ</b>を全体選択して。', par: 1, keys: ['Ctrl+A'],
        setup: function (b) { g = put(b, pnl(rng, 5), 'B2'); g2 = put(b, costs(rng, 6), 'G2'); b.select(A(g2.R1 + 2, g2.C0 + 1)); this.ghost = g2.all; },
        goal: function (b) { return selIs(b, g2.all); } }); }
    ]
  });
  item({
    id: 'sel.col', level: 1, title: '列をまるごと選択', keys: ['Ctrl+Space'], mouse: 3,
    what: '今いるセルの列全体を選択する。',
    when: '列の挿入・削除・非表示・列幅調整の前。',
    tip: '続けて Shift+← → で隣の列まで広げられる。',
    variants: [
      function (rng) { var g, c; return M({ prompt: '<b>5月の列をまるごと</b>（列全体を）選択して。', par: 1, keys: ['Ctrl+Space'],
        setup: function (b) { g = put(b, sales(rng, 7, 4), origin(rng)); c = g.C0 + 2; b.select(A(g.R1 + rng.int(0, 4), c)); this.ghost = A(1, c) + ':' + A(MAXR, c); },
        goal: function (b) { var s = b.sh.sel; return ready(b) && s.fullCol && !s.fullRow && s.c1 === c && s.c2 === c; } }); },
      function (rng) { var g, c; return M({ prompt: '<b>5月と6月の2列</b>をまるごと選択して。', par: 2, keys: ['Ctrl+Space', 'Shift+Right'],
        setup: function (b) { g = put(b, sales(rng, 7, 4), origin(rng)); c = g.C0 + 2; b.select(A(g.R1 + rng.int(0, 4), c)); this.ghost = A(1, c) + ':' + A(MAXR, c + 1); },
        goal: function (b) { var s = b.sh.sel; return ready(b) && s.fullCol && !s.fullRow && s.c1 === c && s.c2 === c + 1; } }); }
    ]
  });
  item({
    id: 'sel.row', level: 1, title: '行をまるごと選択', keys: ['Shift+Space'], mouse: 3,
    what: '今いるセルの行全体を選択する。',
    when: '行の挿入・削除・非表示の前。',
    tip: '実際の Excel では日本語入力がオンだと効かない（空白が入る）。半角/全角キーでオフにしてから。',
    variants: [
      function (rng) { var g, r; return M({ prompt: '<b>この店舗の行をまるごと</b>（行全体を）選択して。', par: 1, keys: ['Shift+Space'],
        setup: function (b) { g = put(b, sales(rng, 7, 4), origin(rng)); r = g.R1 + rng.int(1, 4); b.select(A(r, g.C0 + rng.int(0, 2))); this.ghost = A(r, 1) + ':' + A(r, XL.MAXC); },
        goal: function (b) { var s = b.sh.sel; return ready(b) && s.fullRow && !s.fullCol && s.r1 === r && s.r2 === r; } }); },
      function (rng) { var g, r; return M({ prompt: '<b>この行から下3行ぶん</b>をまるごと選択して。', par: 3, keys: ['Shift+Space', 'Shift+Down*2'],
        setup: function (b) { g = put(b, sales(rng, 8, 4), origin(rng)); r = g.R1 + rng.int(0, 3); b.select(A(r, g.C0)); this.ghost = A(r, 1) + ':' + A(r + 2, XL.MAXC); },
        goal: function (b) { var s = b.sh.sel; return ready(b) && s.fullRow && !s.fullCol && s.r1 === r && s.r2 === r + 2; } }); }
    ]
  });

  // ===== Lv2 入力と編集 =====
  item({
    id: 'edit.f2', level: 2, title: 'セルを編集する', keys: ['F2'], mouse: 4,
    what: 'セルの中身を消さずに、末尾から編集できる状態にする。',
    when: '数字や数式を「少しだけ直したい」とき。ダブルクリックの代わり。数式がどのセルを見ているかの確認にも使う。',
    variants: [
      function (rng) { var g, r, v; return M({ prompt: '桁が1つ足りない。打ち直さずに、末尾に 0 を足して <b>{V}</b> に直して。', par: 3, keys: ['F2', 'type:0', 'Enter'],
        setup: function (b) { g = put(b, costs(rng, 6), origin(rng)); r = g.R1 + rng.int(0, 5); v = rng.int(12, 98) * 10; b.setRaw(r, g.CL, String(v)); b.select(A(r, g.CL)); this.prompt = this.prompt.replace('{V}', v * 10); this.ghost = A(r, g.CL); },
        goal: function (b) { return ready(b) && b.value(r, g.CL) === v * 10; } }); },
      function (rng) { var g; return M({ prompt: '見出しの FY2025 は見込みの数字。<b>FY2025E</b> に直して。', par: 3, keys: ['F2', 'type:E', 'Enter'],
        setup: function (b) { g = put(b, [['事業部', 'FY2024', 'FY2025'], ['食品事業', 4200, 4650], ['飲料事業', 3100, 3380], ['物流事業', 1800, 1750]], origin(rng)); b.select(A(g.R0, g.CL)); this.ghost = A(g.R0, g.CL); },
        goal: function (b) { return ready(b) && b.value(g.R0, g.CL) === 'FY2025E'; } }); },
      function (rng) { var g, f; return M({ prompt: '合計の式に<b>最後の行が入っていない</b>。式の末尾に足して直して。', par: 5, keys: ['F2', 'type:+{REF}', 'Enter'],
        setup: function (b) { g = put(b, costs(rng, 3), 'B2'); b.load([['合計', '=C3+C4']], 'B6'); b.fmtRange('B6:C6', { b: true }); b.select('C6'); f = '=C3+C4+C5'; this.keys = ['F2', 'type:+C5', 'Enter']; this.ghost = 'C6'; },
        goal: function (b) { return ready(b) && b.cell('C6').f === f; } }); }
    ]
  });
  item({
    id: 'edit.tab', level: 2, title: '入力して横へ・次の行へ', keys: ['Tab', 'Enter'], mouse: 6,
    what: 'Tab で確定して右へ、Enter で確定して下へ進む。Tab で横に進んだあとの Enter は、入力を始めた列の次の行に戻る。',
    when: '表に数字を続けて打ち込むとき。セルをクリックし直さない。',
    variants: [
      function (rng) { var g, r, v; return M({ prompt: '新しい店舗の売上を入力して：<b>4月 {A}、5月 {B}、6月 {C}</b>', par: 9, keys: ['type:{A}', 'Tab', 'type:{B}', 'Tab', 'type:{C}', 'Enter'],
        setup: function (b) { g = put(b, sales(rng, 4, 3), origin(rng)); r = g.RL + 1; b.setRaw(r, g.C0, '新店舗'); v = [rng.int(11, 39), rng.int(41, 69), rng.int(71, 98)]; b.select(A(r, g.C0 + 1));
          var self = this; ['A', 'B', 'C'].forEach(function (k, i) { self.prompt = self.prompt.replace('{' + k + '}', v[i]); self.keys = self.keys.map(function (x) { return x.replace('{' + k + '}', v[i]); }); });
          this.ghost = A(r, g.C0 + 1) + ':' + A(r, g.CL); },
        goal: function (b) { return ready(b) && same(valsOf(b, A(r, g.C0 + 1) + ':' + A(r, g.CL)), v); } }); },
      function (rng) { var g, v; return M({ prompt: '金額を上から順に入力して：<b>{A}、{B}、{C}</b>', par: 9, keys: ['type:{A}', 'Enter', 'type:{B}', 'Enter', 'type:{C}', 'Enter'],
        setup: function (b) { g = put(b, [['費目', '金額'], ['人件費', ''], ['物流費', ''], ['外注費', '']], origin(rng)); v = [rng.int(11, 39), rng.int(41, 69), rng.int(71, 98)]; b.select(A(g.R1, g.CL));
          var self = this; ['A', 'B', 'C'].forEach(function (k, i) { self.prompt = self.prompt.replace('{' + k + '}', v[i]); self.keys = self.keys.map(function (x) { return x.replace('{' + k + '}', v[i]); }); });
          this.ghost = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); },
        goal: function (b) { return ready(b) && same(valsOf(b, A(g.R1, g.CL) + ':' + A(g.RL, g.CL)), v); } }); }
    ]
  });
  item({
    id: 'edit.esc', level: 2, title: '入力・コピーを取り消す', keys: ['Esc'], mouse: 3,
    what: '入力途中の内容を捨てて元の値に戻す。コピー中の点線も解除する。',
    when: '違うセルに打ち始めてしまったとき。数式を触って壊しそうなとき。',
    variants: [
      function (rng) { var g, r, v; return M({ prompt: '違うセルに打ち始めてしまった。<b>元の値を残したまま</b>入力をやめて。', par: 1, keys: ['Esc'],
        setup: function (b) { g = put(b, costs(rng, 6), origin(rng)); r = g.R1 + rng.int(0, 5); v = b.value(r, g.CL); b.select(A(r, g.CL)); b.startEnter('99'); },
        goal: function (b) { return ready(b) && b.value(r, g.CL) === v; } }); },
      function (rng) { var g; return M({ prompt: 'コピーの点線が残っている。<b>コピー状態を解除</b>して。', par: 1, keys: ['Esc'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); b.select(A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1)); b.cmd('copy'); },
        goal: function (b) { return ready(b) && !b.clip; } }); },
      function (rng) { var g, f; return M({ prompt: '数式を開いたら触って壊しかけた。<b>編集をキャンセル</b>して元の式のままに。', par: 1, keys: ['Esc'],
        setup: function (b) { g = put(b, costs(rng, 4), 'B2'); b.load([['合計', '=SUM(C3:C6)']], 'B7'); f = '=SUM(C3:C6)'; b.select('C7'); b.startEdit(); b.edit.text = '=SUM(C3:C'; b.edit.caret = b.edit.text.length; },
        goal: function (b) { return ready(b) && b.cell('C7').f === f; } }); }
    ]
  });
  item({
    id: 'edit.delete', level: 2, title: '中身を消す', keys: ['Delete'], mouse: 3,
    what: '選択しているセルの値・数式を消す（書式は残る）。',
    when: '仮で入れた数字やメモを片づけるとき。',
    variants: [
      function (rng) { var g, rg; return M({ prompt: '選択中の<b>仮の数字を全部消して</b>。', par: 1, keys: ['Delete'],
        setup: function (b) { g = put(b, sales(rng, 6, 3), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return !b.sh.has(r, c); }); } }); },
      function (rng) { var g, rg; return M({ prompt: '<b>この列の数字を全部</b>消して。（見出しは残す）', par: 2, keys: ['Ctrl+Shift+Down', 'Delete'],
        setup: function (b) { g = put(b, sales(rng, rng.int(8, 20), 3), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(A(g.R1, g.CL)); this.ghost = rg; },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return !b.sh.has(r, c); }) && b.sh.has(g.R0, g.CL); } }); }
    ]
  });
  item({
    id: 'edit.undo', level: 2, title: '元に戻す', keys: ['Ctrl+Z'], mouse: 3,
    what: '直前の操作を取り消す。押した回数だけさかのぼる。',
    when: '間違えた瞬間。手で直そうとせず、まず戻す。',
    variants: [
      function (rng) { var g, rg, before; return M({ prompt: '消してはいけない列を消してしまった！ <b>元に戻して</b>。', par: 1, keys: ['Ctrl+Z'],
        setup: function (b) { g = put(b, sales(rng, 6, 3), origin(rng)); rg = A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1); before = valsOf(b, rg); b.select(rg); b.cmd('clear'); },
        goal: function (b) { return ready(b) && same(valsOf(b, rg), before); } }); },
      function (rng) { var g, rg, before; return M({ prompt: '太字にして、さらに消してしまった。<b>2手前の状態</b>まで戻して。', par: 2, keys: ['Ctrl+Z*2'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng), false); rg = A(g.R1, g.C0) + ':' + A(g.R1, g.CL); before = valsOf(b, rg); b.select(rg); b.cmd('bold'); b.cmd('clear'); },
        goal: function (b) { return ready(b) && same(valsOf(b, rg), before) && fmtAll(b, rg, function (f) { return !f.b; }); } }); }
    ]
  });
  item({
    id: 'edit.redo', level: 2, title: 'やり直す', keys: ['Ctrl+Y'], mouse: 3,
    what: '「元に戻す」で取り消した操作を、もう一度実行する。',
    when: 'Ctrl+Z を押しすぎたとき。',
    variants: [
      function (rng) { var g; return M({ prompt: '戻しすぎた。<b>さっき取り消した太字を、もう一度</b>有効にして。', par: 1, keys: ['Ctrl+Y'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng), false); b.select(g.head); b.cmd('bold'); b.undo(); },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return !!f.b; }); } }); },
      function (rng) { var g, rg; return M({ prompt: '戻しすぎた。<b>消した状態が正しい</b>ので、やり直して。', par: 1, keys: ['Ctrl+Y'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); b.cmd('clear'); b.undo(); },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return !b.sh.has(r, c); }); } }); }
    ]
  });
  item({
    id: 'edit.copy', level: 2, title: 'コピーして貼り付け', keys: ['Ctrl+C', 'Ctrl+V'], mouse: 6,
    what: '選択範囲をコピーし、移動先で貼り付ける。',
    when: '同じ数字・式を別の場所でも使うとき。貼り付け先は「左上の1セル」に合わせればよい。',
    variants: [
      function (rng) { var g, src, dst, v; return M({ prompt: '選択中の<b>4月の数字を、空いている「6月」列に</b>コピーして。', par: 4, keys: ['Ctrl+C', 'Right*2', 'Ctrl+V'],
        setup: function (b) { g = put(b, sales(rng, 4, 3), origin(rng)); src = A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1); dst = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(dst); b.cmd('clear'); b.undoStack = []; b.select(src); v = valsOf(b, src); this.ghost = dst; },
        goal: function (b) { return ready(b) && same(valsOf(b, dst), v) && same(valsOf(b, src), v); } }); },
      function (rng) { var g, v; return M({ prompt: '<b>このセルの数字を、2つ下のセルにも</b>コピーして。', par: 4, keys: ['Ctrl+C', 'Down*2', 'Ctrl+V'],
        setup: function (b) { g = put(b, [['費目', '単価'], ['A案', rng.int(12, 98) * 10], ['B案', ''], ['C案', '']], origin(rng)); b.select(A(g.R1, g.CL)); v = b.value(g.R1, g.CL); this.ghost = A(g.R1 + 2, g.CL); },
        goal: function (b) { return ready(b) && b.value(g.R1 + 2, g.CL) === v && b.value(g.R1, g.CL) === v; } }); },
      function (rng) { var g, src, dst, v; return M({ prompt: '<b>4月の上から3店舗分を、6月列の同じ位置に</b>コピーして。（選択から）', par: 6, keys: ['Shift+Down*2', 'Ctrl+C', 'Right*2', 'Ctrl+V'],
        setup: function (b) { g = put(b, sales(rng, 3, 3), origin(rng)); src = A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1); dst = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(dst); b.cmd('clear'); b.undoStack = []; b.select(A(g.R1, g.C0 + 1)); v = valsOf(b, src); this.ghost = dst; },
        goal: function (b) { return ready(b) && same(valsOf(b, dst), v) && same(valsOf(b, src), v); } }); }
    ]
  });
  item({
    id: 'edit.cut', level: 2, title: '切り取って移動', keys: ['Ctrl+X', 'Ctrl+V'], mouse: 6,
    what: '選択範囲を切り取り、移動先に貼り付ける（元の場所は空になる）。',
    when: '数字を入れる列・行を間違えたとき。',
    variants: [
      function (rng) { var g, src, dst, v; return M({ prompt: '入れる列を間違えた。選択中の<b>3セルを、2つ右の列に移動</b>して。', par: 4, keys: ['Ctrl+X', 'Right*2', 'Ctrl+V'],
        setup: function (b) { g = put(b, [['店舗', '4月', '5月', '6月'], ['渋谷店', rng.int(20, 90) * 10, '', ''], ['新宿店', rng.int(20, 90) * 10, '', ''], ['池袋店', rng.int(20, 90) * 10, '', '']], origin(rng));
          src = A(g.R1, g.C0 + 1) + ':' + A(g.RL, g.C0 + 1); dst = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(src); v = valsOf(b, src); this.ghost = dst; },
        goal: function (b) { return ready(b) && same(valsOf(b, dst), v) && every(src, function (r, c) { return !b.sh.has(r, c); }); } }); },
      function (rng) { var g, v; return M({ prompt: '<b>このセルの数字を、1つ右・1つ下のセルに移動</b>して。', par: 4, keys: ['Ctrl+X', 'Right', 'Down', 'Ctrl+V'],
        setup: function (b) { g = put(b, [['項目', '計画', '実績'], ['売上', rng.int(20, 90) * 10, ''], ['原価', '', '']], origin(rng)); b.select(A(g.R1, g.C0 + 1)); v = b.value(g.R1, g.C0 + 1); this.ghost = A(g.RL, g.CL); },
        goal: function (b) { return ready(b) && b.value(g.RL, g.CL) === v && !b.sh.has(g.R1, g.C0 + 1); } }); }
    ]
  });
  function sumTable(rng, n) {
    var rows = sales(rng, n, 3); rows[0].push('合計');
    for (var i = 1; i < rows.length; i++) rows[i].push('');
    return rows;
  }
  item({
    id: 'edit.filldown', level: 2, title: '上のセルを下へコピー', keys: ['Ctrl+D'], mouse: 5,
    what: '選択範囲の一番上のセル（式・値・書式）を、下のセルすべてにコピーする。',
    when: '1行目に作った式を、表の最終行まで入れたいとき。ドラッグでのオートフィルの代わり。',
    variants: [
      function (rng) { var g, rg; return M({ prompt: '合計の式が1行目にしかない。<b>選択中の範囲の下まで</b>式をコピーして。', par: 1, keys: ['Ctrl+D'],
        setup: function (b) { g = put(b, sumTable(rng, 5), 'B2'); b.setRaw(g.R1, g.CL, '=C3+D3+E3'); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return b.cell(A(r, c)).f === '=C' + r + '+D' + r + '+E' + r; }); } }); },
      function (rng) { var g, rg; return M({ prompt: '合計の式が1行目にしかない。<b>最終行まで</b>コピーして。（選択から）', par: 4, keys: ['Shift+Down*3', 'Ctrl+D'],
        setup: function (b) { g = put(b, sumTable(rng, 4), 'B2'); b.setRaw(g.R1, g.CL, '=C3+D3+E3'); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(A(g.R1, g.CL)); this.ghost = rg; },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return b.cell(A(r, c)).f === '=C' + r + '+D' + r + '+E' + r; }); } }); }
    ]
  });
  item({
    id: 'edit.fillright', level: 2, title: '左のセルを右へコピー', keys: ['Ctrl+R'], mouse: 5,
    what: '選択範囲の一番左のセル（式・値・書式）を、右のセルすべてにコピーする。',
    when: '合計行の式を、月の列すべてに入れたいとき。',
    variants: [
      function (rng) { var g, rg; return M({ prompt: '合計が4月にしか入っていない。<b>選択中の範囲の右まで</b>式をコピーして。', par: 1, keys: ['Ctrl+R'],
        setup: function (b) { g = put(b, sales(rng, 4, 3), 'B2'); b.load([['合計', '=SUM(C3:C6)']], 'B7'); b.fmtRange('B7:E7', { b: true }); rg = 'C7:E7'; b.select(rg); },
        goal: function (b) { return ready(b) && b.cell('D7').f === '=SUM(D3:D6)' && b.cell('E7').f === '=SUM(E3:E6)'; } }); },
      function (rng) { var g; return M({ prompt: '合計が4月にしか入っていない。<b>6月まで</b>式をコピーして。（選択から）', par: 3, keys: ['Shift+Right*2', 'Ctrl+R'],
        setup: function (b) { g = put(b, sales(rng, 4, 3), 'B2'); b.load([['合計', '=SUM(C3:C6)']], 'B7'); b.fmtRange('B7:E7', { b: true }); b.select('C7'); this.ghost = 'C7:E7'; },
        goal: function (b) { return ready(b) && b.cell('D7').f === '=SUM(D3:D6)' && b.cell('E7').f === '=SUM(E3:E6)'; } }); }
    ]
  });
  item({
    id: 'edit.ctrlenter', level: 2, title: '選択範囲に一括入力', keys: ['Ctrl+Enter'], mouse: 7,
    what: '入力した内容を、選択しているセルすべてに同時に入れる。',
    when: '空欄をまとめて 0 で埋めるとき。同じ式を範囲に一気に入れるとき。',
    variants: [
      function (rng) { var g, rg; return M({ prompt: '選択中の<b>空欄すべてに 0</b> を入れて。', par: 2, keys: ['type:0', 'Ctrl+Enter'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); b.cmd('clear'); b.undoStack = []; },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return b.value(r, c) === 0; }); } }); },
      function (rng) { var g, rg; return M({ prompt: '<b>6月の空欄3つすべてに 1</b> を入れて。（選択から）', par: 4, keys: ['Shift+Down*2', 'type:1', 'Ctrl+Enter'],
        setup: function (b) { g = put(b, sales(rng, 3, 3), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); b.cmd('clear'); b.undoStack = []; b.select(A(g.R1, g.CL)); this.ghost = rg; },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return b.value(r, c) === 1; }); } }); }
    ]
  });
  item({
    id: 'edit.save', level: 2, title: '上書き保存', keys: ['Ctrl+S'], mouse: 3,
    what: 'ファイルを上書き保存する。',
    when: '一区切りつくたびに。考える前に指が動く状態にしておく。',
    variants: [
      function (rng) { return M({ prompt: '一区切りついた。<b>上書き保存</b>して。', par: 1, keys: ['Ctrl+S'],
        setup: function (b) { var g = put(b, pnl(rng, 6), origin(rng)); b.select(A(g.R1 + 1, g.C0 + 1)); b.saved = false; },
        goal: function (b) { return ready(b) && b.saveCount > 0; } }); },
      function (rng) { return M({ prompt: '渡す前の作法：<b>カーソルを A1 に戻してから保存</b>して。', par: 2, keys: ['Ctrl+Home', 'Ctrl+S'], ghost: 'A1',
        setup: function (b) { var g = put(b, sales(rng, 30, 6), 'A1'); b.select(A(g.RL - 2, g.CL)); b.saved = false; },
        goal: function (b) { return atCell(b, 'A1') && b.saveCount > 0; } }); }
    ]
  });

  // ===== Lv3 書式 =====
  item({
    id: 'fmt.bold', level: 3, title: '太字', keys: ['Ctrl+B'], mouse: 4,
    what: '選択範囲を太字にする（もう一度押すと解除）。',
    when: '見出し行・合計行を目立たせるとき。',
    variants: [
      function (rng) { var g; return M({ prompt: '選択中の<b>見出し行を太字</b>にして。', par: 1, keys: ['Ctrl+B'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng), false); b.select(g.head); },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return !!f.b; }); } }); },
      function (rng) { var g; return M({ prompt: '<b>見出し行を太字</b>にして。（選択から）', par: 2, keys: ['Ctrl+Shift+Right', 'Ctrl+B'],
        setup: function (b) { g = put(b, sales(rng, 5, 4), origin(rng), false); b.select(A(g.R0, g.C0)); this.ghost = g.head; },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return !!f.b; }); } }); },
      function (rng) { var g, rg; return M({ prompt: '<b>合計行を太字</b>にして。（選択から）', par: 2, keys: ['Ctrl+Shift+Right', 'Ctrl+B'],
        setup: function (b) { g = put(b, sales(rng, 4, 3), 'B2'); b.load([['合計', '=SUM(C3:C6)', '=SUM(D3:D6)', '=SUM(E3:E6)']], 'B7'); rg = 'B7:E7'; b.select('B7'); this.ghost = rg; },
        goal: function (b) { return ready(b) && fmtAll(b, rg, function (f) { return !!f.b; }); } }); }
    ]
  });
  item({
    id: 'fmt.comma', level: 3, title: '桁区切り（1,234）', keys: ['Ctrl+Shift+1'], mouse: 5,
    what: '数字に3桁ごとのカンマを付ける。',
    when: '金額・件数の表は必ず。カンマのない数字は読み手に桁を数えさせてしまう。',
    variants: [
      function (rng) { var g; return M({ prompt: '数字の桁が読みにくい。選択中の数字を<b>桁区切り（1,234）</b>にして。', par: 1, keys: ['Ctrl+Shift+1'],
        setup: function (b) { g = put(b, sales(rng, 5, 3, 1230), origin(rng)); b.sh.colW[g.C0 + 1] = b.sh.colW[g.C0 + 2] = b.sh.colW[g.C0 + 3] = 84; b.select(g.nums); },
        goal: function (b) { return ready(b) && fmtAll(b, g.nums, function (f) { return f.nf === 'comma'; }); } }); },
      function (rng) { var g; return M({ prompt: '<b>数字の部分を全部、桁区切り</b>にして。（選択から）', par: 3, keys: ['Ctrl+Shift+Right', 'Ctrl+Shift+Down', 'Ctrl+Shift+1'],
        setup: function (b) { g = put(b, sales(rng, rng.int(5, 9), 3, 1230), origin(rng)); b.sh.colW[g.C0 + 1] = b.sh.colW[g.C0 + 2] = b.sh.colW[g.C0 + 3] = 84; b.select(A(g.R1, g.C0 + 1)); this.ghost = g.nums; },
        goal: function (b) { return ready(b) && fmtAll(b, g.nums, function (f) { return f.nf === 'comma'; }); } }); }
    ]
  });
  function ratioTable(rng, n) {
    var rows = pnl(rng, n); rows[0].push('利益率');
    for (var i = 1; i < rows.length; i++) rows[i].push(Math.round(rows[i][2] / rows[i][1] * 1000) / 1000);
    return rows;
  }
  item({
    id: 'fmt.percent', level: 3, title: 'パーセント表示', keys: ['Ctrl+Shift+5'], mouse: 5,
    what: '0.153 のような比率を 15% の表示にする。',
    when: '利益率・成長率・構成比の列。',
    variants: [
      function (rng) { var g, rg; return M({ prompt: '選択中の<b>利益率を ％ 表示</b>にして。', par: 1, keys: ['Ctrl+Shift+5'],
        setup: function (b) { g = put(b, ratioTable(rng, 5), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); },
        goal: function (b) { return ready(b) && fmtAll(b, rg, function (f) { return f.nf === 'percent'; }); } }); },
      function (rng) { var g, rg; return M({ prompt: '<b>利益率の列を ％ 表示</b>にして。（選択から）', par: 2, keys: ['Ctrl+Shift+Down', 'Ctrl+Shift+5'],
        setup: function (b) { g = put(b, ratioTable(rng, rng.int(4, 7)), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(A(g.R1, g.CL)); this.ghost = rg; },
        goal: function (b) { return ready(b) && fmtAll(b, rg, function (f) { return f.nf === 'percent'; }); } }); }
    ]
  });
  item({
    id: 'fmt.dialog', level: 3, title: 'セルの書式設定を開く', keys: ['Ctrl+1'], mouse: 6,
    what: '表示形式・配置・フォント・罫線・塗りつぶしをまとめて設定する画面を開く。',
    when: '専用ショートカットのない書式を変えるとき。書式で迷ったらまずここ。',
    tip: 'この練習では簡易版の画面。実物はタブが多く、Ctrl+Tab でタブを切り替える。',
    variants: [
      function (rng) { var g; return M({ prompt: '<b>セルの書式設定</b>を開いて、選択中の数字を<b>通貨（¥）</b>にして。', par: 4, keys: ['Ctrl+1', 'Down*2', 'Enter'],
        setup: function (b) { g = put(b, costs(rng, 5), origin(rng)); b.select(g.nums); },
        goal: function (b) { return ready(b) && fmtAll(b, g.nums, function (f) { return f.nf === 'currency'; }); } }); },
      function (rng) { var g, rg; return M({ prompt: '<b>セルの書式設定</b>を開いて、選択中の利益率を<b>パーセンテージ</b>にして。', par: 5, keys: ['Ctrl+1', 'Down*3', 'Enter'],
        setup: function (b) { g = put(b, ratioTable(rng, 4), origin(rng)); rg = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); b.select(rg); },
        goal: function (b) { return ready(b) && fmtAll(b, rg, function (f) { return f.nf === 'percent'; }); } }); }
    ]
  });
  function outlined(b, range) {
    var g = XL.parseRange(range);
    return every(range, function (r, c) { var bd = (b.sh.get(r, c) && b.sh.get(r, c).fmt && b.sh.get(r, c).fmt.bd) || {};
      return (r !== g.r1 || bd.t) && (r !== g.r2 || bd.b) && (c !== g.c1 || bd.l) && (c !== g.c2 || bd.r); });
  }
  item({
    id: 'fmt.outline', level: 3, title: '外枠の罫線', keys: ['Ctrl+Shift+{amp}'], mouse: 6,
    what: '選択範囲の外周に罫線を引く。',
    when: '表をひとかたまりとして見せたいとき。',
    variants: [
      function (rng) { var g; return M({ prompt: '選択中の<b>表の外枠</b>に罫線を引いて。', par: 1, keys: ['Ctrl+Shift+{amp}'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); b.select(g.all); },
        goal: function (b) { return ready(b) && outlined(b, g.all); } }); },
      function (rng) { var g; return M({ prompt: '<b>表全体の外枠</b>に罫線を引いて。（選択から）', par: 2, keys: ['Ctrl+A', 'Ctrl+Shift+{amp}'],
        setup: function (b) { g = put(b, pnl(rng, 5), origin(rng)); b.select(A(g.R1 + 1, g.C0 + 1)); this.ghost = g.all; },
        goal: function (b) { return ready(b) && outlined(b, g.all); } }); }
    ]
  });
  item({
    id: 'fmt.noborder', level: 3, title: '罫線を消す', keys: ['Ctrl+Shift+{under}'], mouse: 6,
    what: '選択範囲の罫線をすべて消す。',
    when: '線だらけの表をもらったとき。まず全部消してから、必要な線だけ引き直す。',
    variants: [
      function (rng) { var g; return M({ prompt: '罫線がうるさい。選択中の表の<b>罫線を全部消して</b>。', par: 1, keys: ['Ctrl+Shift+{under}'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); b.fmtRange(g.all, { bd: { t: 1, b: 1, l: 1, r: 1 } }); b.select(g.all); },
        goal: function (b) { return ready(b) && fmtAll(b, g.all, function (f) { return !f.bd; }); } }); },
      function (rng) { var g; return M({ prompt: '<b>表全体の罫線を消して</b>。（選択から）', par: 2, keys: ['Ctrl+A', 'Ctrl+Shift+{under}'],
        setup: function (b) { g = put(b, pnl(rng, 5), origin(rng)); b.fmtRange(g.all, { bd: { t: 1, b: 1, l: 1, r: 1 } }); b.select(A(g.R1, g.C0 + 1)); },
        goal: function (b) { return ready(b) && fmtAll(b, g.all, function (f) { return !f.bd; }); } }); }
    ]
  });
  item({
    id: 'fmt.repeat', level: 3, title: '直前の操作を繰り返す', keys: ['F4'], mouse: 5,
    what: '直前にやった操作（塗りつぶし・行の挿入・罫線など）を、今の選択範囲にもう一度実行する。',
    when: '同じ書式を離れた場所に何か所も付けるとき。1回目だけ普通にやって、あとは移動して F4。',
    variants: [
      function (rng) { var g, rs; return M({ prompt: '「要確認」の店舗名を黄色に塗りたい。1つ目は塗った。<b>残り2つも同じ色に</b>。', par: 6, keys: ['Down*2', 'F4', 'Down*2', 'F4'],
        setup: function (b) { var rows = sales(rng, 6, 2); rows[0].push('メモ'); rows.forEach(function (r, i) { if (i) r.push(i % 2 ? '要確認' : ''); }); g = put(b, rows, origin(rng)); rs = [g.R1, g.R1 + 2, g.R1 + 4];
          b.select(A(rs[0], g.C0)); b.cmd('fill', '#ffff00'); b.undoStack = []; },
        goal: function (b) { return ready(b) && rs.every(function (r) { return (b.cell(A(r, g.C0)).fmt || {}).fill === '#ffff00'; }); } }); },
      function (rng) { var g, r; return M({ prompt: '行を1行追加したところ。<b>同じ場所にもう1行</b>追加して。', par: 1, keys: ['F4'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); r = g.R1 + 2; b.selectRows(r, r, g.C0); b.cmd('insert'); b.undoStack = []; },
        goal: function (b) { return ready(b) && !b.sh.has(r, g.C0) && !b.sh.has(r + 1, g.C0) && b.sh.has(r + 2, g.C0) && b.sh.has(r - 1, g.C0); } }); },
      function (rng) { var g; return M({ prompt: '1つ目の小計を太字にした。<b>2つ下の小計も同じく太字</b>に。', par: 3, keys: ['Down*2', 'F4'],
        setup: function (b) { g = put(b, [['項目', '金額'], ['国内 小計', 4200], ['　うち直営', 3100], ['海外 小計', 1800], ['　うち代理店', 900]], origin(rng)); b.select(A(g.R1, g.C0)); b.cmd('bold'); b.undoStack = []; this.ghost = A(g.R1 + 2, g.C0); },
        goal: function (b) { return ready(b) && !!(b.cell(A(g.R1 + 2, g.C0)).fmt || {}).b && !!(b.cell(A(g.R1, g.C0)).fmt || {}).b; } }); }
    ]
  });

  // ===== Lv4 行・列・シート =====
  item({
    id: 'row.insert', level: 4, title: '行を挿入', keys: ['Shift+Space', 'Ctrl+{plus}'], mouse: 5,
    what: '行をまるごと選んでから挿入する。選んだ行の上に空の行が入る。',
    when: '表の途中にデータを足したいとき。',
    tip: '行全体を選ばずに押すと「どちらにずらすか」の確認画面が出る。先に行を選ぶのが速い。',
    variants: [
      function (rng) { var g, r, nm; return M({ prompt: '新しい店舗を入れたい。<b>この行の上に1行</b>追加して。', par: 2, keys: ['Shift+Space', 'Ctrl+{plus}'],
        setup: function (b) { g = put(b, sales(rng, 6, 3), origin(rng)); r = g.R1 + rng.int(1, 4); nm = b.value(r, g.C0); b.select(A(r, g.C0 + 1)); },
        goal: function (b) { return ready(b) && !b.sh.has(r, g.C0) && b.value(r + 1, g.C0) === nm && b.sh.has(r - 1, g.C0) && !b.sh.has(g.RL + 2, g.C0); } }); },
      function (rng) { var g, r, nm; return M({ prompt: '2店舗ぶん入れたい。<b>この行の上に2行</b>追加して。', par: 3, keys: ['Shift+Space', 'Shift+Down', 'Ctrl+{plus}'],
        setup: function (b) { g = put(b, sales(rng, 6, 3), origin(rng)); r = g.R1 + rng.int(1, 3); nm = b.value(r, g.C0); b.select(A(r, g.C0)); },
        goal: function (b) { return ready(b) && !b.sh.has(r, g.C0) && !b.sh.has(r + 1, g.C0) && b.value(r + 2, g.C0) === nm; } }); }
    ]
  });
  item({
    id: 'row.delete', level: 4, title: '行を削除', keys: ['Shift+Space', 'Ctrl+-'], mouse: 5,
    what: '行をまるごと選んでから削除する。下の行が詰まる。',
    when: '重複した行や不要な行を消すとき。Delete（中身だけ消す）との違いに注意。',
    variants: [
      function (rng) { var g, r, next; return M({ prompt: 'この行は重複データ。<b>行ごと削除</b>して。', par: 2, keys: ['Shift+Space', 'Ctrl+-'],
        setup: function (b) { var rows = sales(rng, 6, 3), k = rng.int(2, 4); rows.splice(k + 1, 0, rows[k].slice()); g = put(b, rows, origin(rng)); r = g.R0 + k + 1; next = b.value(r + 1, g.C0);
          b.fmtRange(A(r, g.C0) + ':' + A(r, g.CL), { fill: '#fce4d6' }); b.select(A(r, g.C0 + 1)); },
        goal: function (b) { return ready(b) && b.value(r, g.C0) === next && !b.sh.has(g.RL, g.C0); } }); }
    ]
  });
  item({
    id: 'col.insert', level: 4, title: '列を挿入', keys: ['Ctrl+Space', 'Ctrl+{plus}'], mouse: 5,
    what: '列をまるごと選んでから挿入する。選んだ列の左に空の列が入る。',
    when: '表の途中に項目を足したいとき。',
    variants: [
      function (rng) { var g, c, hd; return M({ prompt: '補正値の列を入れたい。<b>この列の左に1列</b>追加して。', par: 2, keys: ['Ctrl+Space', 'Ctrl+{plus}'],
        setup: function (b) { g = put(b, sales(rng, 5, 4), origin(rng)); c = g.C0 + rng.int(2, 3); hd = b.value(g.R0, c); b.select(A(g.R1 + 1, c)); },
        goal: function (b) { return ready(b) && !b.sh.has(g.R0, c) && b.value(g.R0, c + 1) === hd && b.sh.has(g.R0, c - 1); } }); }
    ]
  });
  item({
    id: 'col.delete', level: 4, title: '列を削除', keys: ['Ctrl+Space', 'Ctrl+-'], mouse: 5,
    what: '列をまるごと選んでから削除する。右の列が詰まる。',
    when: '不要な項目の列を消すとき。',
    variants: [
      function (rng) { var g, c; return M({ prompt: 'この「メモ」列は不要。<b>列ごと削除</b>して。', par: 2, keys: ['Ctrl+Space', 'Ctrl+-'],
        setup: function (b) { var rows = sales(rng, 5, 3); rows.forEach(function (r, i) { r.splice(2, 0, i ? rng.pick(['要確認', '済', '']) : 'メモ'); }); g = put(b, rows, origin(rng)); c = g.C0 + 2; b.select(A(g.R1 + 1, c)); },
        goal: function (b) { return ready(b) && b.value(g.R0, c) === '5月' && !b.sh.has(g.R0, g.CL); } }); }
    ]
  });
  item({
    id: 'row.hide', level: 4, title: '行を非表示', keys: ['Ctrl+9'], mouse: 5,
    what: '選択しているセルの行を隠す（データは残る）。',
    when: '明細は残したまま、合計だけ見せたいとき。',
    variants: [
      function (rng) { var g, rs; return M({ prompt: '選択中の<b>明細3行を非表示</b>にして。（削除はしない）', par: 1, keys: ['Ctrl+9'],
        setup: function (b) { g = put(b, [['項目', '金額'], ['国内 小計', 4200], ['　直営', 2100], ['　FC', 1300], ['　EC', 800], ['海外 小計', 1800]], origin(rng)); rs = [g.R1 + 1, g.R1 + 2, g.R1 + 3]; b.select(A(rs[0], g.C0) + ':' + A(rs[2], g.C0)); },
        goal: function (b) { return ready(b) && rs.every(function (r) { return b.sh.hiddenRows[r]; }) && Object.keys(b.sh.hiddenRows).length === 3; } }); },
      function (rng) { var g, rs; return M({ prompt: '<b>「うち〜」の明細3行を非表示</b>にして。（選択から）', par: 3, keys: ['Shift+Down*2', 'Ctrl+9'],
        setup: function (b) { g = put(b, [['項目', '金額'], ['国内 小計', 4200], ['　うち直営', 2100], ['　うちFC', 1300], ['　うちEC', 800], ['海外 小計', 1800]], origin(rng)); rs = [g.R1 + 1, g.R1 + 2, g.R1 + 3]; b.select(A(rs[0], g.C0)); this.ghost = A(rs[0], g.C0) + ':' + A(rs[2], g.CL); },
        goal: function (b) { return ready(b) && rs.every(function (r) { return b.sh.hiddenRows[r]; }) && Object.keys(b.sh.hiddenRows).length === 3; } }); }
    ]
  });
  item({
    id: 'col.hide', level: 4, title: '列を非表示', keys: ['Ctrl+0'], mouse: 5,
    what: '選択しているセルの列を隠す（データは残る）。',
    when: '社内用のメモ列・計算用の列を、見せる資料から隠したいとき。',
    variants: [
      function (rng) { var g, c; return M({ prompt: 'この「社内メモ」列を<b>非表示</b>にして。（削除はしない）', par: 1, keys: ['Ctrl+0'],
        setup: function (b) { var rows = sales(rng, 5, 3); rows.forEach(function (r, i) { r.push(i ? rng.pick(['値引き交渉中', '要確認', '']) : '社内メモ'); }); g = put(b, rows, origin(rng)); c = g.CL; b.select(A(g.R1 + 1, c)); },
        goal: function (b) { return ready(b) && b.sh.hiddenCols[c] && Object.keys(b.sh.hiddenCols).length === 1; } }); }
    ]
  });
  item({
    id: 'row.unhide', level: 4, title: '行を再表示', keys: ['Ctrl+Shift+9'], mouse: 6,
    what: '選択範囲の中にある、隠れた行を表示する。',
    when: '行番号が飛んでいる（＝隠れた行がある）表をもらったとき。',
    tip: '隠れた行をまたぐように、上下の行を含めて選択してから押す。',
    variants: [
      function (rng) { var g; return M({ prompt: '行番号が飛んでいる＝隠れた行がある。選択中の範囲の<b>行を再表示</b>して。', par: 1, keys: ['Ctrl+Shift+9'],
        setup: function (b) { g = put(b, sales(rng, 7, 3), origin(rng)); b.sh.hiddenRows[g.R1 + 1] = true; b.sh.hiddenRows[g.R1 + 2] = true; b.select(A(g.R1, g.C0) + ':' + A(g.R1 + 3, g.C0)); },
        goal: function (b) { return ready(b) && Object.keys(b.sh.hiddenRows).length === 0; } }); },
      function (rng) { var g; return M({ prompt: 'すぐ下に隠れた行がある。<b>またぐように選択して、再表示</b>して。', par: 2, keys: ['Shift+Down', 'Ctrl+Shift+9'],
        setup: function (b) { g = put(b, sales(rng, 7, 3), origin(rng)); b.sh.hiddenRows[g.R1 + 1] = true; b.sh.hiddenRows[g.R1 + 2] = true; b.select(A(g.R1, g.C0)); },
        goal: function (b) { return ready(b) && Object.keys(b.sh.hiddenRows).length === 0; } }); }
    ]
  });
  function threeSheets(b, rng) {
    put(b, pnl(rng, 5), 'B2'); b.sh.name = 'サマリー';
    var s2 = new XL.Sheet('PL'), s3 = new XL.Sheet('前提条件');
    b.sheets.push(s2, s3);
    b.active = 1; put(b, sales(rng, 6, 4), 'B2'); b.active = 2; put(b, costs(rng, 6), 'B2'); b.active = 0;
  }
  item({
    id: 'sheet.switch', level: 4, title: 'シートを切り替える', keys: ['Ctrl+PageDown'], mouse: 3, needsLock: true,
    what: 'Ctrl+PageDown で右のシート、Ctrl+PageUp で左のシートへ移動する。',
    when: 'サマリーと明細を行き来するとき。シートの多いファイルほど効く。',
    tip: 'ノートPCでは PageDown が Fn+↓ のことが多い（Ctrl+Fn+↓）。',
    variants: [
      function (rng) { return M({ prompt: '<b>右隣のシート（PL）</b>を見て。', par: 1, keys: ['Ctrl+PageDown'],
        setup: function (b) { threeSheets(b, rng); }, goal: function (b) { return ready(b) && b.active === 1; } }); },
      function (rng) { return M({ prompt: '<b>一番右のシート（前提条件）</b>を見て。', par: 2, keys: ['Ctrl+PageDown*2'],
        setup: function (b) { threeSheets(b, rng); }, goal: function (b) { return ready(b) && b.active === 2; } }); },
      function (rng) { return M({ prompt: '<b>左隣のシート（PL）</b>に戻って。', par: 1, keys: ['Ctrl+PageUp'],
        setup: function (b) { threeSheets(b, rng); b.active = 2; }, goal: function (b) { return ready(b) && b.active === 1; } }); }
    ]
  });
  item({
    id: 'sheet.new', level: 4, title: '新しいシートを追加', keys: ['Shift+F11'], mouse: 4, needsLock: true,
    what: '今のシートの左に、新しいシートを1枚追加する。',
    when: '計算用・作業用のシートが欲しいとき。',
    variants: [
      function (rng) { var n; return M({ prompt: '計算用に、<b>新しいシートを1枚</b>追加して。', par: 1, keys: ['Shift+F11'],
        setup: function (b) { put(b, pnl(rng, 5), 'B2'); b.sh.name = 'サマリー'; n = b.sheets.length; },
        goal: function (b) { return ready(b) && b.sheets.length === n + 1; } }); }
    ]
  });

  // ===== Lv5 Alt リボン操作 =====
  function narrow(b, g, w) { for (var c = g.C0; c <= g.CL; c++) b.sh.colW[c] = w || 34; }
  item({
    id: 'alt.autofit', level: 5, title: '列幅を自動調整', keys: ['Alt', 'H', 'O', 'I'], mouse: 6,
    what: '選択しているセルの中身に合わせて、列の幅を自動で広げる（縮める）。ホーム(H) → 書式(O) → 列の幅の自動調整(I)。',
    when: '#### と表示されているとき。文字が切れているとき。',
    tip: 'Alt は押しっぱなしにせず、1つずつ順番に押す。',
    variants: [
      function (rng) { var g; return M({ prompt: '数字が <b>####</b> になっている。選択中の表の<b>列幅を自動調整</b>して。', par: 4, keys: ['Alt', 'H', 'O', 'I'],
        setup: function (b) { g = put(b, sales(rng, 6, 3, 12300), origin(rng)); narrow(b, g); b.select(g.all); },
        goal: function (b) { return ready(b) && b.fits(g.all); } }); },
      function (rng) { var g; return M({ prompt: '文字も数字も切れている。<b>表全体の列幅を自動調整</b>して。（選択から）', par: 5, keys: ['Ctrl+A', 'Alt', 'H', 'O', 'I'],
        setup: function (b) { g = put(b, pnl(rng, 6), origin(rng)); narrow(b, g, 30); b.select(A(g.R1, g.C0)); },
        goal: function (b) { return ready(b) && b.fits(g.all); } }); }
    ]
  });
  item({
    id: 'alt.borders', level: 5, title: '格子の罫線', keys: ['Alt', 'H', 'B', 'A'], mouse: 6,
    what: '選択範囲のすべてのセルに罫線を引く。ホーム(H) → 罫線(B) → 格子(A)。',
    when: 'とりあえず表らしく見せたいとき。',
    variants: [
      function (rng) { var g; return M({ prompt: '選択中の表に<b>格子の罫線</b>を引いて。', par: 4, keys: ['Alt', 'H', 'B', 'A'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng)); b.select(g.all); },
        goal: function (b) { return ready(b) && fmtAll(b, g.all, function (f) { return f.bd && f.bd.t && f.bd.b && f.bd.l && f.bd.r; }); } }); },
      function (rng) { var g; return M({ prompt: '<b>表全体に格子の罫線</b>を引いて。（選択から）', par: 5, keys: ['Ctrl+A', 'Alt', 'H', 'B', 'A'],
        setup: function (b) { g = put(b, pnl(rng, 5), origin(rng)); b.select(A(g.R1 + 1, g.C0 + 1)); },
        goal: function (b) { return ready(b) && fmtAll(b, g.all, function (f) { return f.bd && f.bd.t && f.bd.b && f.bd.l && f.bd.r; }); } }); }
    ]
  });
  item({
    id: 'alt.center', level: 5, title: '中央揃え', keys: ['Alt', 'H', 'A', 'C'], mouse: 5,
    what: 'セルの中身を左右の中央に寄せる。ホーム(H) → 中央揃え(A, C)。',
    when: '見出し行をそろえるとき。',
    variants: [
      function (rng) { var g; return M({ prompt: '選択中の<b>見出しを中央揃え</b>にして。', par: 4, keys: ['Alt', 'H', 'A', 'C'],
        setup: function (b) { g = put(b, sales(rng, 5, 4), origin(rng)); b.select(g.head); },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return f.al === 'c'; }); } }); },
      function (rng) { var g; return M({ prompt: '<b>見出し行を中央揃え</b>にして。（選択から）', par: 5, keys: ['Ctrl+Shift+Right', 'Alt', 'H', 'A', 'C'],
        setup: function (b) { g = put(b, pnl(rng, 5), origin(rng)); b.select(A(g.R0, g.C0)); this.ghost = g.head; },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return f.al === 'c'; }); } }); }
    ]
  });
  item({
    id: 'alt.fill', level: 5, title: '塗りつぶし', keys: ['Alt', 'H', 'H'], mouse: 6,
    what: '色の一覧を開く。矢印で色を選んで Enter。ホーム(H) → 塗りつぶしの色(H)。',
    when: '見出しや、注目させたいセルに色を付けるとき。',
    tip: 'この練習の色一覧は簡易版。実物は色数が多いが、矢印で選んで Enter の流れは同じ。',
    variants: [
      function (rng) { var g; return M({ prompt: '選択中の<b>見出し行を黄色</b>で塗って。', par: 4, keys: ['Alt', 'H', 'H', 'Enter'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), origin(rng), false); b.fmtRange(g.head, { b: true }); b.select(g.head); },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return f.fill === '#ffff00'; }); } }); },
      function (rng) { var g; return M({ prompt: '選択中の<b>見出し行を薄い青</b>で塗って。', par: 6, keys: ['Alt', 'H', 'H', 'Right*2', 'Enter'],
        setup: function (b) { g = put(b, pnl(rng, 5), origin(rng), false); b.fmtRange(g.head, { b: true }); b.select(g.head); },
        goal: function (b) { return ready(b) && fmtAll(b, g.head, function (f) { return f.fill === '#bdd7ee'; }); } }); }
    ]
  });
  item({
    id: 'alt.freeze', level: 5, title: 'ウィンドウ枠の固定', keys: ['Alt', 'W', 'F', 'F'], mouse: 7,
    what: '今のセルより上の行と左の列を、スクロールしても動かないよう固定する。表示(W) → ウィンドウ枠の固定(F, F)。',
    when: '長い表・横に広い表で、見出しを見えたままにしたいとき。',
    tip: '「見出しの1つ下・項目名の1つ右」のセルに置いてから実行する。',
    variants: [
      function (rng) { var g; return M({ prompt: '長い表。<b>見出し行と店舗名の列を固定</b>して。（今のセル位置でよい）', par: 4, keys: ['Alt', 'W', 'F', 'F'],
        setup: function (b) { g = put(b, sales(rng, 40, 12), 'A1'); b.select('B2'); },
        goal: function (b) { return ready(b) && !!b.sh.freeze && b.sh.freeze.r === 1 && b.sh.freeze.c === 1; } }); },
      function (rng) { var g; return M({ prompt: '<b>1行目と A 列がいつも見えるよう固定</b>して。（まず正しいセルへ移動）', par: 6, keys: ['Down', 'Right', 'Alt', 'W', 'F', 'F'], ghost: 'B2',
        setup: function (b) { g = put(b, sales(rng, 40, 12), 'A1'); b.select('A1'); },
        goal: function (b) { return ready(b) && !!b.sh.freeze && b.sh.freeze.r === 1 && b.sh.freeze.c === 1; } }); }
    ]
  });
  item({
    id: 'alt.gridlines', level: 5, title: '目盛線を消す', keys: ['Alt', 'W', 'V', 'G'], mouse: 6,
    what: 'シートの薄いグレーの線（目盛線）の表示を切り替える。表示(W) → 目盛線(V, G)。',
    when: '人に見せる・資料に貼る表の仕上げ。罫線だけが残って見やすくなる。',
    variants: [
      function (rng) { var g; return M({ prompt: '資料に貼る前の仕上げ。<b>薄いグレーの目盛線を消して</b>。', par: 4, keys: ['Alt', 'W', 'V', 'G'],
        setup: function (b) { g = put(b, pnl(rng, 6), 'B2'); b.fmtRange(g.all, { bd: { t: 1, b: 1, l: 1, r: 1 } }); b.select('B2'); },
        goal: function (b) { return ready(b) && b.sh.gridlines === false; } }); }
    ]
  });
  item({
    id: 'alt.filter', level: 5, title: 'フィルターをかける', keys: ['Ctrl+Shift+L'], mouse: 5,
    what: '表の見出しに絞り込み用の ▼ を付ける（もう一度押すと解除）。',
    when: '特定の条件の行だけ見たいとき。並べ替えの入口にもなる。',
    tip: 'リボンからなら Alt → A → T（データ → フィルター）。',
    variants: [
      function (rng) { var g; return M({ prompt: 'この表に<b>フィルターをかけて</b>。（見出しに ▼ を出す）', par: 1, keys: ['Ctrl+Shift+L'],
        setup: function (b) { g = put(b, sales(rng, 8, 4), origin(rng)); b.select(A(g.R1 + 2, g.C0 + 1)); },
        goal: function (b) { return ready(b) && !!b.sh.filter; } }); },
      function (rng) { var g; return M({ prompt: '見出しの ▼ が邪魔。<b>フィルターを解除</b>して。', par: 1, keys: ['Ctrl+Shift+L'],
        setup: function (b) { g = put(b, pnl(rng, 6), origin(rng)); b.select(A(g.R1, g.C0)); b.cmd('filter'); b.undoStack = []; },
        goal: function (b) { return ready(b) && !b.sh.filter; } }); }
    ]
  });
  function sorted(b, g, c, desc) {
    var v = valsOf(b, A(g.R1, c) + ':' + A(g.RL, c));
    for (var i = 1; i < v.length; i++) if (desc ? v[i - 1] < v[i] : v[i - 1] > v[i]) return false;
    return true;
  }
  item({
    id: 'alt.sort', level: 5, title: '並べ替え', keys: ['Alt', 'A', 'S', 'D'], mouse: 6,
    what: '今いる列の値で、表の行を並べ替える。データ(A) → 降順(S, D)／昇順(S, A)。',
    when: '売上の大きい順・小さい順に並べて、上位や外れ値を見たいとき。',
    tip: '並べ替えたい列の中のセルを1つ選んでから実行する。',
    variants: [
      function (rng) { var g; return M({ prompt: '<b>売上の大きい順</b>に並べ替えて。', par: 4, keys: ['Alt', 'A', 'S', 'D'],
        setup: function (b) { g = put(b, pnl(rng, 7), origin(rng)); b.select(A(g.R1 + 1, g.C0 + 1)); },
        goal: function (b) { return ready(b) && sorted(b, g, g.C0 + 1, true); } }); },
      function (rng) { var g; return M({ prompt: '<b>営業利益の小さい順</b>に並べ替えて。', par: 4, keys: ['Alt', 'A', 'S', 'A'],
        setup: function (b) { g = put(b, pnl(rng, 7), origin(rng)); b.select(A(g.R1 + 2, g.CL)); },
        goal: function (b) { return ready(b) && sorted(b, g, g.CL, false); } }); }
    ]
  });
  item({
    id: 'alt.rename', level: 5, title: 'シート名を変える', keys: ['Alt', 'H', 'O', 'R'], mouse: 6,
    what: 'シート見出しを編集できる状態にする。名前を打って Enter。ホーム(H) → 書式(O) → シート名の変更(R)。',
    when: 'Sheet1 のままのシートに名前を付けるとき。',
    variants: [
      function (rng) { var nm; return M({ prompt: 'シート名が Sheet1 のまま。<b>{N}</b> に変えて。', par: 7, keys: ['Alt', 'H', 'O', 'R', 'type:{N}', 'Enter'],
        setup: function (b) { put(b, pnl(rng, 5), 'B2'); nm = rng.pick(['PL', 'BS', 'CF']); this.prompt = this.prompt.replace('{N}', nm); this.keys = this.keys.map(function (k) { return k.replace('{N}', nm); }); },
        goal: function (b) { return ready(b) && b.sh.name === nm; } }); },
      function (rng) { var nm; return M({ prompt: 'シート名が Sheet1 のまま。<b>{N}</b> に変えて。', par: 8, keys: ['Alt', 'H', 'O', 'R', 'type:{N}', 'Enter'],
        setup: function (b) { put(b, costs(rng, 6), 'B2'); nm = rng.pick(['KPI', 'FCF', 'RAW']); this.prompt = this.prompt.replace('{N}', nm); this.keys = this.keys.map(function (k) { return k.replace('{N}', nm); }); },
        goal: function (b) { return ready(b) && b.sh.name === nm; } }); }
    ]
  });

  // ===== Lv6 数式と貼り付け =====
  item({
    id: 'fx.autosum', level: 6, title: '合計を一発で入れる', keys: ['Alt+{eq}'], mouse: 6,
    what: '上（または左）に並んだ数字の合計式 =SUM(…) を自動で入れる。',
    when: '合計行・合計列を作るとき。範囲を選んでから押せば、まとめて入る。',
    variants: [
      function (rng) { var g, sum; return M({ prompt: '<b>合計欄に合計</b>を入れて。', par: 2, keys: ['Alt+{eq}', 'Enter'],
        setup: function (b) { g = put(b, costs(rng, 5), 'B2'); b.load([['合計']], A(g.RL + 1, g.C0)); b.fmtRange(A(g.RL + 1, g.C0) + ':' + A(g.RL + 1, g.CL), { b: true });
          sum = valsOf(b, g.nums).reduce(function (a, x) { return a + x; }, 0); b.select(A(g.RL + 1, g.CL)); this.ghost = A(g.RL + 1, g.CL); },
        goal: function (b) { return ready(b) && b.value(g.RL + 1, g.CL) === sum && b.cell(A(g.RL + 1, g.CL)).f !== undefined; } }); },
      function (rng) { var g, rg; return M({ prompt: '選択中の<b>合計行3セルに、まとめて合計</b>を入れて。', par: 1, keys: ['Alt+{eq}'],
        setup: function (b) { g = put(b, sales(rng, 5, 3), 'B2'); b.load([['合計']], A(g.RL + 1, g.C0)); rg = A(g.RL + 1, g.C0 + 1) + ':' + A(g.RL + 1, g.CL); b.fmtRange(A(g.RL + 1, g.C0) + ':' + A(g.RL + 1, g.CL), { b: true }); b.select(rg); },
        goal: function (b) { return ready(b) && every(rg, function (r, c) { return b.cell(A(r, c)).f === '=SUM(' + A(g.R1, c) + ':' + A(g.RL, c) + ')'; }); } }); }
    ]
  });
  item({
    id: 'fx.pastevalues', level: 6, title: '値だけ貼り付け', keys: ['Ctrl+Alt+V', 'V', 'Enter'], mouse: 8,
    what: '「形式を選択して貼り付け」を開き、値(V) を選んで確定する。数式ではなく計算結果の数字だけが貼られる。',
    when: '数式の結果を別の場所・別のファイルに持っていくとき。参照がずれてエラーになるのを防ぐ。',
    variants: [
      function (rng) { var g, src, dst, v; return M({ prompt: '合計（数式）をコピー済み。今のセルから<b>値だけ</b>貼り付けて。', par: 3, keys: ['Ctrl+Alt+V', 'V', 'Enter'],
        setup: function (b) { g = put(b, sumTable(rng, 4), 'B2'); for (var r = g.R1; r <= g.RL; r++) b.setRaw(r, g.CL, '=C' + r + '+D' + r + '+E' + r);
          b.load([['確定値']], A(g.R0, g.CL + 2)); b.fmtRange(A(g.R0, g.CL + 2), { b: true, fill: '#ddebf7' });
          src = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); dst = A(g.R1, g.CL + 2) + ':' + A(g.RL, g.CL + 2); v = valsOf(b, src); b.select(src); b.cmd('copy'); b.select(A(g.R1, g.CL + 2)); this.ghost = dst; },
        goal: function (b) { return ready(b) && same(valsOf(b, dst), v) && every(dst, function (r, c) { return b.cell(A(r, c)).f === undefined; }); } }); },
      function (rng) { var g, src, dst, v; return M({ prompt: '選択中の合計（数式）を、<b>2つ右の「確定値」列に値だけ</b>貼り付けて。', par: 6, keys: ['Ctrl+C', 'Right*2', 'Ctrl+Alt+V', 'V', 'Enter'],
        setup: function (b) { g = put(b, sumTable(rng, 4), 'B2'); for (var r = g.R1; r <= g.RL; r++) b.setRaw(r, g.CL, '=C' + r + '+D' + r + '+E' + r);
          b.load([['確定値']], A(g.R0, g.CL + 2)); b.fmtRange(A(g.R0, g.CL + 2), { b: true, fill: '#ddebf7' });
          src = A(g.R1, g.CL) + ':' + A(g.RL, g.CL); dst = A(g.R1, g.CL + 2) + ':' + A(g.RL, g.CL + 2); v = valsOf(b, src); b.select(src); this.ghost = dst; },
        goal: function (b) { return ready(b) && same(valsOf(b, dst), v) && every(dst, function (r, c) { return b.cell(A(r, c)).f === undefined; }); } }); }
    ]
  });
  item({
    id: 'fx.pasteformats', level: 6, title: '書式だけ貼り付け', keys: ['Ctrl+Alt+V', 'T', 'Enter'], mouse: 8,
    what: '「形式を選択して貼り付け」を開き、書式(T) を選んで確定する。値はそのままで見た目だけコピーされる。',
    when: '別の表の見出しを、すでに整えた表と同じ見た目にしたいとき。',
    variants: [
      function (rng) { var g, g2, v; return M({ prompt: '上の表の見出しをコピー済み。下の表の見出しに<b>書式だけ</b>貼り付けて。', par: 3, keys: ['Ctrl+Alt+V', 'T', 'Enter'],
        setup: function (b) { g = put(b, pnl(rng, 3), 'B2'); g2 = put(b, [['事業部', '人員', '拠点数'], ['食品事業', 320, 12], ['飲料事業', 210, 8]], 'B8', false); v = valsOf(b, g2.head);
          b.select(g.head); b.cmd('copy'); b.select('B8'); this.ghost = g2.head; },
        goal: function (b) { return ready(b) && same(valsOf(b, g2.head), v) && fmtAll(b, g2.head, function (f) { return f.b && f.fill === '#ddebf7'; }); } }); }
    ]
  });
  item({
    id: 'fx.abs', level: 6, title: '絶対参照に切り替え', keys: ['F4'], mouse: 6,
    what: '数式の編集中に押すと、カーソル位置のセル参照に $ が付く（C8 → $C$8）。コピーしても参照先が動かなくなる。',
    when: '構成比のように、全部の行が「同じ合計セル」を参照する式を作るとき。',
    tip: '編集中でないときの F4 は「直前の操作の繰り返し」。同じキーで役割が変わる。',
    variants: [
      function (rng) { var g; return M({ prompt: 'この式を下にコピーすると合計の参照がずれる。<b>C8 を絶対参照（$C$8）</b>に直して。', par: 3, keys: ['F2', 'F4', 'Enter'],
        setup: function (b) { g = put(b, costs(rng, 5), 'B2'); b.load([['構成比']], 'D2'); b.fmtRange('D2', { b: true, fill: '#ddebf7' }); b.load([['合計', '=SUM(C3:C7)']], 'B8'); b.fmtRange('B8:C8', { b: true });
          b.setRaw(3, 4, '=C3/C8'); b.fmtRange('D3:D7', { nf: 'percent', dec: 0 }); b.select('D3'); this.ghost = 'D3'; },
        goal: function (b) { return ready(b) && b.cell('D3').f === '=C3/$C$8'; } }); },
      function (rng) { var g; return M({ prompt: '構成比を全行に入れたい。<b>C7 を絶対参照にして、最終行までコピー</b>して。', par: 8, keys: ['F2', 'F4', 'Enter', 'Up', 'Shift+Down*3', 'Ctrl+D'],
        setup: function (b) { g = put(b, costs(rng, 4), 'B2'); b.load([['構成比']], 'D2'); b.fmtRange('D2', { b: true, fill: '#ddebf7' }); b.load([['合計', '=SUM(C3:C6)']], 'B7'); b.fmtRange('B7:C7', { b: true });
          b.setRaw(3, 4, '=C3/C7'); b.fmtRange('D3:D6', { nf: 'percent', dec: 0 }); b.select('D3'); this.ghost = 'D3:D6'; },
        goal: function (b) { return ready(b) && every('D3:D6', function (r, c) { return b.cell(A(r, c)).f === '=C' + r + '/$C$7'; }); } }); }
    ]
  });

  // ===== Lv7 実戦コンボ =====
  item({
    id: 'combo.tidy', level: 7, title: 'もらった表を整える', keys: ['Ctrl+Shift+Right', 'Ctrl+B', '…'], mouse: 25, combo: true,
    requires: ['sel.jump', 'sel.all', 'fmt.bold', 'fmt.comma', 'alt.autofit'],
    what: '見出しを太字 → 数字を桁区切り → 列幅を自動調整、を続けて行う。',
    when: 'システムから出したまま・人から届いたままの表を、読める状態にするとき。',
    variants: [
      function (rng) { var g; return M({ prompt: '届いた表を整えて：<b>①見出しを太字 ②数字を桁区切り ③全列の幅を自動調整</b>', par: 14,
        keys: ['Ctrl+Shift+Right', 'Ctrl+B', 'Down', 'Right', 'Ctrl+Shift+Right', 'Ctrl+Shift+Down', 'Ctrl+Shift+1', 'Ctrl+A', 'Alt', 'H', 'O', 'I'],
        setup: function (b) { g = put(b, sales(rng, rng.int(5, 8), 3, 12300), origin(rng), false); narrow(b, g, 44); b.select(A(g.R0, g.C0)); },
        checks: function (b) { return [['見出しが太字', fmtAll(b, g.head, function (f) { return !!f.b; })], ['数字が桁区切り', fmtAll(b, g.nums, function (f) { return f.nf === 'comma'; })], ['列幅が足りている', b.fits(g.all)]]; },
        goal: function (b) { return ready(b) && this.checks(b).every(function (c) { return c[1]; }); } }); }
    ]
  });
  item({
    id: 'combo.total', level: 7, title: '合計行を作る', keys: ['type:Total', 'Tab', '…'], mouse: 25, combo: true,
    requires: ['edit.tab', 'sel.extend', 'fx.autosum', 'sel.row', 'fmt.bold'],
    what: 'ラベルを入力 → 合計式をまとめて入れる → 行を太字にする、を続けて行う。',
    when: '明細だけの表に合計行を足すとき。',
    variants: [
      function (rng) { var g, r; return M({ prompt: '<b>合計行を作って</b>：ラベルは Total、3か月それぞれの合計を入れて、行を太字に。', par: 13,
        keys: ['type:Total', 'Tab', 'Shift+Right*2', 'Alt+{eq}', 'Shift+Space', 'Ctrl+B'],
        setup: function (b) { g = put(b, sales(rng, rng.int(4, 6), 3), 'B2'); r = g.RL + 1; b.select(A(r, g.C0)); this.ghost = A(r, g.C0) + ':' + A(r, g.CL); },
        checks: function (b) { return [['ラベルが Total', b.value(r, g.C0) === 'Total'],
          ['3か月の合計式', every(A(r, g.C0 + 1) + ':' + A(r, g.CL), function (rr, c) { return b.cell(A(rr, c)).f === '=SUM(' + A(g.R1, c) + ':' + A(g.RL, c) + ')'; })],
          ['行が太字', fmtAll(b, A(r, g.C0) + ':' + A(r, g.CL), function (f) { return !!f.b; })]]; },
        goal: function (b) { return ready(b) && this.checks(b).every(function (c) { return c[1]; }); } }); }
    ]
  });
  item({
    id: 'combo.handoff', level: 7, title: '渡す前の仕上げ', keys: ['Alt', 'W', 'V', 'G', 'Ctrl+Home', 'Ctrl+S'], mouse: 15, combo: true,
    requires: ['alt.gridlines', 'nav.home', 'edit.save'],
    what: '目盛線を消す → A1 に戻る → 保存、を続けて行う。',
    when: 'ファイルを上司やクライアントに送る直前。',
    variants: [
      function (rng) { var g; return M({ prompt: '送る前の仕上げ：<b>①目盛線を消す ②カーソルを A1 に ③保存</b>', par: 6, keys: ['Alt', 'W', 'V', 'G', 'Ctrl+Home', 'Ctrl+S'], ghost: 'A1',
        setup: function (b) { g = put(b, sales(rng, 24, 6), 'B2'); b.fmtRange(g.all, { bd: { t: 1, b: 1, l: 1, r: 1 } }); b.select(A(g.RL - 3, g.CL)); b.saved = false; },
        checks: function (b) { return [['目盛線が消えている', b.sh.gridlines === false], ['カーソルが A1', b.activeA1() === 'A1' && !b.isMulti()], ['保存済み', b.saveCount > 0 && b.saved]]; },
        goal: function (b) { return ready(b) && this.checks(b).every(function (c) { return c[1]; }); } }); }
    ]
  });

  // ===== Lv8 関数 =====
  // 採点は「結果が合っていて、セル参照を使った数式になっているか」。打ち方は自由（loose）なので、手数では減点しない。
  // 文字列の条件は、日本語入力なしで打てるもの（OK / NG や記号）か、セルを指して渡す形にしている。
  function lc(r, c) { return A(r, c).toLowerCase(); }
  function lr(r1, c1, r2, c2) { return lc(r1, c1) + ':' + lc(r2, c2); }
  function ab(r1, c1, r2, c2) { function one(r, c) { return '$' + XL.colName(c).toLowerCase() + '$' + r; } return one(r1, c1) + ':' + one(r2, c2); }
  function isF(b, r, c) { var x = b.sh.get(r, c); return !!x && x.f !== undefined && /[A-Z]\$?\d/.test(x.f); }
  function close(v, want) { if (typeof want === 'number') return typeof v === 'number' && Math.abs(v - want) < 1e-6; return String(v).toUpperCase() === String(want).toUpperCase(); }
  function cellOk(b, r, c, want) { return isF(b, r, c) && close(b.value(r, c), want); }
  function colOk(b, c, r1, wants) { return wants.every(function (w, i) { return cellOk(b, r1 + i, c, w); }); }
  function head(b, r, c, text) { b.load([[text]], A(r, c)); b.fmtRange(A(r, c), { b: true, fill: '#ddebf7' }); }
  function col(rows, j) { return rows.slice(1).map(function (r) { return r[j]; }); }
  var REGIONS = ['関東', '関西', '中部', '九州'];
  var GOODS = ['ノート', 'ボールペン', '付箋', 'ファイル', 'マーカー', 'ホチキス', 'クリップ', '封筒'];

  function cogs(rng, n) {
    var names = rng.shuffle(DIVS).slice(0, n), rows = [['事業部', '売上', '原価']];
    names.forEach(function (nm) { var v = rng.int(20, 180) * 100; rows.push([nm, v, Math.round(v * rng.int(45, 80) / 100)]); });
    return rows;
  }
  function perf(rng, n) {
    var names = rng.shuffle(STORES).slice(0, n), rows = [['店舗', '売上', '目標']];
    names.forEach(function (nm, i) { var t = rng.int(4, 12) * 100, d = i === 0 ? 50 : i === 1 ? -50 : rng.int(-3, 3) * 50; rows.push([nm, t + d, t]); });
    return rows;
  }
  function byRegion(rng, n) {
    var regs = rng.shuffle(REGIONS).slice(0, 3), names = rng.shuffle(STORES).slice(0, n), rows = [['地域', '店舗', '売上']];
    names.forEach(function (nm, i) { rows.push([i < 3 ? regs[i] : rng.pick(regs), nm, rng.int(12, 95) * 10]); });
    return { rows: rows, regs: regs };
  }
  function master(rng, n, keyFirst) {
    var names = rng.shuffle(GOODS).slice(0, n), codes = rng.shuffle([101, 102, 103, 104, 105, 201, 202, 203, 301, 302]).slice(0, n);
    var rows = [keyFirst ? ['コード', '商品名', '単価'] : ['商品名', 'コード', '単価']];
    names.forEach(function (nm, i) { var price = rng.int(8, 98) * 10; rows.push(keyFirst ? [codes[i], nm, price] : [nm, codes[i], price]); });
    return { rows: rows, codes: codes, names: names, prices: rows.slice(1).map(function (r) { return r[2]; }) };
  }
  // 注文リスト（コード・数量）を左に、マスタを右に置く。戻り値に位置と正解をまとめる
  function lookupBoard(b, rng, keyFirst) {
    var ms = master(rng, rng.int(5, 6), keyFirst), n = rng.int(4, 5), picks = [], rows = [['コード', '数量']], o = {};
    for (var i = 0; i < n; i++) { var k = rng.int(0, ms.codes.length - 1); picks.push(k); rows.push([ms.codes[k], rng.int(1, 20)]); }
    o.g = put(b, rows, origin(rng));
    o.NAME = o.g.CL + 1; o.PRICE = o.g.CL + 2; o.M0 = o.g.CL + 4;
    head(b, o.g.R0, o.NAME, '商品名'); head(b, o.g.R0, o.PRICE, '単価');
    o.m = put(b, ms.rows, A(o.g.R0, o.M0));
    o.names = picks.map(function (k) { return ms.names[k]; }); o.prices = picks.map(function (k) { return ms.prices[k]; });
    b.sh.colW[o.NAME] = 96; b.sh.colW[keyFirst ? o.M0 + 1 : o.M0] = 96;
    return o;
  }

  item({
    id: 'fn.point', level: 8, title: '矢印でセルを指して数式を作る', keys: ['type:=', '{arrow}', 'type:−', '{arrow}', 'Enter'], mouse: 9, loose: true,
    what: '「=」を打ったあと矢印キーを押すと、そのセルの番地が数式に入る。番地を目で読んで打たなくていい。',
    when: 'すべての数式の基本。隣のセル同士の計算は、番地を打つより指すほうが速くて間違えない。',
    tip: '演算子（+ - * / や , や カッコ）を打つたびに、また矢印で指せる。指している間は左下に「参照」と出る。',
    variants: [
      function (rng) { var g, d, T; return M({ prompt: '一番上の事業の<b>粗利（売上 − 原価）</b>を出して。', keys: ['type:=', 'Left*2', 'type:-', 'Left', 'Enter'],
        setup: function (b) { d = cogs(rng, rng.int(4, 6)); g = put(b, d, origin(rng)); T = g.CL + 1; head(b, g.R0, T, '粗利'); b.select(A(g.R1, T)); this.ghost = A(g.R1, T); },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, d[1][1] - d[1][2]); } }); },
      function (rng) { var g, d, T; return M({ prompt: '一番上の事業の<b>利益率（営業利益 ÷ 売上）</b>を出して。', keys: ['type:=', 'Left', 'type:/', 'Left*2', 'Enter'],
        setup: function (b) { d = pnl(rng, rng.int(4, 6)); g = put(b, d, origin(rng)); T = g.CL + 1; head(b, g.R0, T, '利益率'); b.fmtRange(A(g.R1, T) + ':' + A(g.RL, T), { nf: 'percent', dec: 1 }); b.select(A(g.R1, T)); this.ghost = A(g.R1, T); },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, d[1][2] / d[1][1]); } }); }
    ]
  });
  item({
    id: 'fn.range', level: 8, title: '範囲を指して集計（AVERAGE / MAX）', keys: ['type:=AVERAGE(', 'Ctrl+Shift+{arrow}', 'Enter'], mouse: 11, loose: true,
    what: '関数のカッコの中で Ctrl + Shift + 矢印を押すと、データの端までを一気に範囲として指せる。',
    when: '平均・最大・最小・件数など、列や行をまとめて計算するとき。',
    tip: '見出しまで入ってしまったら、Shift + 矢印で 1 つ戻す。AVERAGE は文字のセルを無視するので結果は同じだが、範囲は正確に取るのが作法。',
    variants: [
      function (rng) { var g, d; return M({ prompt: '表の下に<b>平均</b>を出して。', keys: ['type:=average(', 'Up', 'Ctrl+Shift+Up', 'Shift+Down', 'type:)', 'Enter'],
        setup: function (b) { d = sales(rng, rng.int(5, 8), 1); g = put(b, d, origin(rng)); b.load([['平均']], A(g.RL + 1, g.C0)); b.select(A(g.RL + 1, g.CL)); this.ghost = A(g.RL + 1, g.CL); },
        goal: function (b) { var v = col(d, 1); return ready(b) && cellOk(b, g.RL + 1, g.CL, v.reduce(function (p, q) { return p + q; }, 0) / v.length); } }); },
      function (rng) { var g, d, T; return M({ prompt: '一番上の店舗で、<b>いちばん売れた月の売上（最大）</b>を出して。', keys: ['type:=max(', 'Left', 'Ctrl+Shift+Left', 'Shift+Right', 'type:)', 'Enter'],
        setup: function (b) { d = sales(rng, rng.int(3, 5), 6); g = put(b, d, origin(rng)); T = g.CL + 1; head(b, g.R0, T, '最大'); b.select(A(g.R1, T)); this.ghost = A(g.R1, T); },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, Math.max.apply(null, d[1].slice(1))); } }); }
    ]
  });
  item({
    id: 'fn.if', level: 8, title: 'IF（条件で出し分ける）', keys: ['type:=IF(条件, 合うとき, 合わないとき)'], mouse: 14, loose: true,
    what: '条件に合うかどうかで、表示する値を切り替える。=IF(C3>=D3,"OK","NG") のように書く。',
    when: '達成／未達、要確認フラグ、区分分けなど。目で見て判断していた作業を数式に任せる。',
    tip: '文字を出すときは "OK" のように二重引用符で囲む。以上は >=、以下は <=、等しくないは <>。',
    variants: [
      function (rng) { var g, d, T; return M({ prompt: '一番上の店舗に判定を入れて。<b>売上が目標以上なら OK、未満なら NG</b>。', keys: ['type:=if(', 'Left*2', 'type:>=', 'Left', 'type:,"OK","NG")', 'Enter'],
        setup: function (b) { d = perf(rng, rng.int(5, 7)); g = put(b, d, origin(rng)); T = g.CL + 1; head(b, g.R0, T, '判定'); b.select(A(g.R1, T)); this.ghost = A(g.R1, T); },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, d[1][1] >= d[1][2] ? 'OK' : 'NG'); } }); },
      function (rng) { var g, d, T; return M({ prompt: '<b>全部の店舗</b>に判定を入れて（選択済み）。売上が目標以上なら OK、未満なら NG。', keys: ['type:=if(', 'Left*2', 'type:>=', 'Left', 'type:,"OK","NG")', 'Ctrl+Enter'],
        setup: function (b) { d = perf(rng, rng.int(5, 7)); g = put(b, d, origin(rng)); T = g.CL + 1; head(b, g.R0, T, '判定'); b.select(A(g.R1, T) + ':' + A(g.RL, T)); },
        goal: function (b) { return ready(b) && colOk(b, T, g.R1, d.slice(1).map(function (r) { return r[1] >= r[2] ? 'OK' : 'NG'; })); } }); }
    ]
  });
  item({
    id: 'fn.iferror', level: 8, title: 'IFERROR（エラーを出さない）', keys: ['F2', 'type:=IFERROR(もとの式, エラーのとき)'], mouse: 16, loose: true,
    what: '式がエラー（#DIV/0! や #N/A）になるときだけ、代わりの値を出す。もとの式を IFERROR( … , 0) で包む。',
    when: '前期が 0 の伸び率、マスタにないコードの検索など。資料に # のエラーを残さないための定番。',
    tip: 'すでにある式を包むときは F2 → Home → → で「=」の後ろへ行き、iferror( を打つ。End で末尾へ飛んで ,0) を足す。',
    variants: [
      function (rng) { var g, d, T, z; return M({ prompt: '前期が 0 の事業で <b>#DIV/0!</b> が出ている。この式を、<b>エラーのときは 0</b> になるように直して。', keys: ['F2', 'Home', 'Right', 'type:iferror(', 'End', 'type:,0)', 'Enter'],
        setup: function (b) { growth(b, rng, this, false); },
        goal: function (b) { var o = this.o; return ready(b) && cellOk(b, o.g.R1 + o.z, o.T, 0); } }); },
      function (rng) { return M({ prompt: '伸び率の列に <b>#DIV/0!</b> が混じっている。<b>列全体</b>を、エラーのときは 0 になるように直して（選択済み）。', keys: ['F2', 'Home', 'Right', 'type:iferror(', 'End', 'type:,0)', 'Ctrl+Enter'],
        setup: function (b) { growth(b, rng, this, true); },
        goal: function (b) { var o = this.o; return ready(b) && colOk(b, o.T, o.g.R1, o.want); } }); }
    ]
  });
  function growth(b, rng, m, all) {
    var n = rng.int(5, 6), names = rng.shuffle(DIVS).slice(0, n), rows = [['事業部', '今期', '前期']], z = rng.int(1, n - 1), o = { z: z, want: [] };
    names.forEach(function (nm, i) { var prev = i === z ? 0 : rng.int(20, 90) * 10, now = rng.int(20, 99) * 10; rows.push([nm, now, prev]); o.want.push(prev ? now / prev - 1 : 0); });
    o.g = put(b, rows, origin(rng)); o.T = o.g.CL + 1; head(b, o.g.R0, o.T, '伸び率');
    for (var r = o.g.R1; r <= o.g.RL; r++) b.setRaw(r, o.T, '=' + A(r, o.g.C0 + 1) + '/' + A(r, o.g.CL) + '-1');
    b.fmtRange(A(o.g.R1, o.T) + ':' + A(o.g.RL, o.T), { nf: 'percent', dec: 0 });
    if (all) b.select(A(o.g.R1, o.T) + ':' + A(o.g.RL, o.T)); else { b.select(A(o.g.R1 + z, o.T)); m.ghost = A(o.g.R1 + z, o.T); }
    m.o = o;
  }
  item({
    id: 'fn.countif', level: 8, title: 'COUNTIF（条件に合う件数）', keys: ['type:=COUNTIF(範囲, 条件)'], mouse: 14, loose: true,
    what: '範囲の中で、条件に合うセルがいくつあるかを数える。',
    when: '達成店舗の数、NG の件数、一定額以上の取引の数など。「何件ある？」に即答するとき。',
    tip: '数字の条件は ">=500" のように、比較の記号ごと二重引用符で囲む。',
    variants: [
      function (rng) { var g, d, T; return M({ prompt: '判定が <b>OK の店舗はいくつ</b>ある？ 右のセルに出して。',
        setup: function (b) { d = perf(rng, rng.int(6, 9)).map(function (r, i) { return i ? [r[0], r[1], r[1] >= r[2] ? 'OK' : 'NG'] : ['店舗', '売上', '判定']; }); g = put(b, d, origin(rng)); T = g.CL + 3; b.load([['OK の数']], A(g.R1, T - 1)); b.select(A(g.R1, T)); this.ghost = A(g.R1, T);
          this.keys = ['type:=countif(' + lr(g.R1, g.CL, g.RL, g.CL) + ',"OK")', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, col(d, 2).filter(function (x) { return x === 'OK'; }).length); } }); },
      function (rng) { var g, d, T, th; return M({ prompt: '', 
        setup: function (b) { d = sales(rng, rng.int(7, 10), 1); th = 500; g = put(b, d, origin(rng)); T = g.CL + 3; b.load([[th + ' 以上']], A(g.R1, T - 1)); b.select(A(g.R1, T)); this.ghost = A(g.R1, T);
          this.prompt = '売上が <b>' + th + ' 以上の店舗はいくつ</b>ある？ 右のセルに出して。';
          this.keys = ['type:=countif(' + lr(g.R1, g.CL, g.RL, g.CL) + ',">=' + th + '")', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, col(d, 1).filter(function (x) { return x >= th; }).length); } }); }
    ]
  });
  item({
    id: 'fn.sumif', level: 8, title: 'SUMIF（条件に合うものだけ合計）', keys: ['type:=SUMIF(条件の範囲, 条件, 合計する範囲)'], mouse: 18, loose: true,
    what: '「地域が関東の行だけ」のように、条件に合う行の数字だけを合計する。',
    when: '明細の一覧から、地域別・担当別・費目別の集計表を作るとき。コンサルの資料作りで一番よく使う関数のひとつ。',
    tip: '条件は "関東" と打つより、集計表の見出しセルを指すほうが速く、コピーもできる。下にコピーするなら範囲に $ を付ける（F4）。',
    variants: [
      function (rng) { var g, d, T; return M({ prompt: '右の集計表の<b>一番上の地域</b>について、売上の合計を出して。',
        setup: function (b) { d = byRegion(rng, rng.int(8, 10)); g = put(b, d.rows, origin(rng)); T = g.CL + 3; put(b, [['地域', '売上合計']].concat(d.regs.map(function (x) { return [x, '']; })), A(g.R0, T - 1)); b.select(A(g.R1, T)); this.ghost = A(g.R1, T);
          this.keys = ['type:=sumif(' + lr(g.R1, g.C0, g.RL, g.C0) + ',', 'Left', 'type:,' + lr(g.R1, g.CL, g.RL, g.CL) + ')', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, sumBy(d.rows, d.regs[0])); } }); },
      function (rng) { var g, d, T; return M({ prompt: '右の集計表を<b>全部の地域</b>ぶん埋めて（選択済み）。範囲がずれないように <b>$</b> を付けて。',
        setup: function (b) { d = byRegion(rng, rng.int(8, 10)); g = put(b, d.rows, origin(rng)); T = g.CL + 3; put(b, [['地域', '売上合計']].concat(d.regs.map(function (x) { return [x, '']; })), A(g.R0, T - 1)); b.select(A(g.R1, T) + ':' + A(g.R1 + 2, T));
          this.keys = ['type:=sumif(' + ab(g.R1, g.C0, g.RL, g.C0) + ',', 'Left', 'type:,' + ab(g.R1, g.CL, g.RL, g.CL) + ')', 'Ctrl+Enter']; },
        goal: function (b) { return ready(b) && colOk(b, T, g.R1, d.regs.map(function (x) { return sumBy(d.rows, x); })); } }); }
    ]
  });
  function sumBy(rows, reg) { return rows.slice(1).filter(function (r) { return r[0] === reg; }).reduce(function (p, r) { return p + r[r.length - 1]; }, 0); }
  item({
    id: 'fn.sumifs', level: 8, title: 'SUMIFS（条件を 2 つ以上）', keys: ['type:=SUMIFS(合計する範囲, 範囲1, 条件1, 範囲2, 条件2)'], mouse: 22, loose: true,
    what: '「地域が関東 かつ 区分が新規」のように、複数の条件をすべて満たす行だけを合計する。',
    when: '地域×商品、月×担当のような、2 つの軸で切った集計を作るとき。',
    tip: 'SUMIF と違って、合計する範囲が最初に来る。順番を間違えやすいので「何を足すか → どこが何なら」と覚える。',
    variants: [
      function (rng) { var g, rows, T, regs, kind, want; return M({ prompt: '右の条件（<b>地域 と 区分の両方</b>）に合う売上の合計を出して。',
        setup: function (b) { var d = byRegion(rng, rng.int(8, 10)); regs = d.regs; rows = d.rows.map(function (r, i) { return i ? [r[0], i % 2 ? '新規' : rng.pick(['新規', '既存']), r[2]] : ['地域', '区分', '売上']; }); rows[2][1] = '既存';
          kind = rng.pick(['新規', '既存']); g = put(b, rows, origin(rng)); T = g.CL + 4; put(b, [['地域', '区分', '売上合計'], [regs[0], kind, '']], A(g.R0, T - 2)); b.select(A(g.R1, T)); this.ghost = A(g.R1, T);
          want = rows.slice(1).filter(function (r) { return r[0] === regs[0] && r[1] === kind; }).reduce(function (p, r) { return p + r[2]; }, 0);
          this.keys = ['type:=sumifs(' + lr(g.R1, g.CL, g.RL, g.CL) + ',' + lr(g.R1, g.C0, g.RL, g.C0) + ',', 'Left*2', 'type:,' + lr(g.R1, g.C0 + 1, g.RL, g.C0 + 1) + ',', 'Left', 'type:)', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, want); } }); }
    ]
  });
  item({
    id: 'fn.vlookup', level: 8, title: 'VLOOKUP（表から探して持ってくる）', keys: ['type:=VLOOKUP(探す値, 表, 何列目, 0)'], mouse: 20, loose: true,
    what: 'コードなどを手がかりに、別の表の同じ行から値を持ってくる。最後の 0（FALSE）は「完全に一致するものだけ」の意味。',
    when: '商品コードから商品名・単価を引く、社員番号から部署を引くなど。2 つの表をつなぐときの定番。',
    tip: '最後の 0 を忘れると「近い値」を返してしまい、気づきにくい間違いになる。探す値は、表のいちばん左の列になければいけない。',
    variants: [
      function (rng) { var o; return M({ prompt: '一番上の注文の<b>商品名</b>を、右の商品マスタから引いてきて。',
        setup: function (b) { o = lookupBoard(b, rng, true); b.select(A(o.g.R1, o.NAME)); this.ghost = A(o.g.R1, o.NAME);
          this.keys = ['type:=vlookup(', 'Left*2', 'type:,' + lr(o.m.R1, o.m.C0, o.m.RL, o.m.CL) + ',2,0)', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, o.g.R1, o.NAME, o.names[0]); } }); },
      function (rng) { var o; return M({ prompt: '<b>全部の注文</b>の<b>単価</b>を、商品マスタから引いてきて（選択済み）。表の範囲には <b>$</b> を付けて。',
        setup: function (b) { o = lookupBoard(b, rng, true); o.names.forEach(function (nm, i) { b.setRaw(o.g.R1 + i, o.NAME, nm); }); b.select(A(o.g.R1, o.PRICE) + ':' + A(o.g.RL, o.PRICE));
          this.keys = ['type:=vlookup(', 'Left*3', 'type:,' + ab(o.m.R1, o.m.C0, o.m.RL, o.m.CL) + ',3,0)', 'Ctrl+Enter']; },
        goal: function (b) { return ready(b) && colOk(b, o.PRICE, o.g.R1, o.prices); } }); }
    ]
  });
  item({
    id: 'fn.xlookup', level: 8, title: 'XLOOKUP（新しい検索。左側も引ける）', keys: ['type:=XLOOKUP(探す値, 探す列, 持ってくる列)'], mouse: 20, loose: true,
    what: '探す列と持ってくる列を別々に指定する。VLOOKUP と違い、探す列が左端でなくてもよく、列番号を数えなくていい。',
    when: 'Microsoft 365 / Excel 2021 以降が使える職場なら、VLOOKUP の代わりにこちらが主流になりつつある。',
    tip: '古い Excel で開く相手に渡すファイルでは使えない（#NAME? になる）。相手の環境が不明なら INDEX + MATCH か VLOOKUP にする。',
    variants: [
      function (rng) { var o; return M({ prompt: '一番上の注文の<b>商品名</b>を、右のマスタから引いてきて。マスタは<b>コードが左端にない</b>ので XLOOKUP で。',
        setup: function (b) { o = lookupBoard(b, rng, false); b.select(A(o.g.R1, o.NAME)); this.ghost = A(o.g.R1, o.NAME);
          this.keys = ['type:=xlookup(', 'Left*2', 'type:,' + lr(o.m.R1, o.m.C0 + 1, o.m.RL, o.m.C0 + 1) + ',' + lr(o.m.R1, o.m.C0, o.m.RL, o.m.C0) + ')', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, o.g.R1, o.NAME, o.names[0]); } }); },
      function (rng) { var o; return M({ prompt: '<b>全部の注文</b>の<b>単価</b>を XLOOKUP で引いてきて（選択済み）。範囲には <b>$</b> を付けて。',
        setup: function (b) { o = lookupBoard(b, rng, false); o.names.forEach(function (nm, i) { b.setRaw(o.g.R1 + i, o.NAME, nm); }); b.select(A(o.g.R1, o.PRICE) + ':' + A(o.g.RL, o.PRICE));
          this.keys = ['type:=xlookup(', 'Left*3', 'type:,' + ab(o.m.R1, o.m.C0 + 1, o.m.RL, o.m.C0 + 1) + ',' + ab(o.m.R1, o.m.CL, o.m.RL, o.m.CL) + ')', 'Ctrl+Enter']; },
        goal: function (b) { return ready(b) && colOk(b, o.PRICE, o.g.R1, o.prices); } }); }
    ]
  });
  item({
    id: 'fn.indexmatch', level: 8, title: 'INDEX + MATCH（どの Excel でも動く検索）', keys: ['type:=INDEX(持ってくる列, MATCH(探す値, 探す列, 0))'], mouse: 24, loose: true,
    what: 'MATCH で「何番目にあるか」を調べ、INDEX で「その番目の値」を取り出す。2 つを組み合わせて検索にする。',
    when: '探す列が左端にない表を、古い Excel でも動く形で引きたいとき。人が作った財務モデルでよく見かけるので、読めるようにしておく。',
    tip: 'MATCH の最後の 0 は「完全に一致」。カッコが二重になるので、最後は )) で閉じる。',
    variants: [
      function (rng) { var o; return M({ prompt: '一番上の注文の<b>商品名</b>を引いてきて。古い Excel でも動くように <b>INDEX と MATCH</b> で。',
        setup: function (b) { o = lookupBoard(b, rng, false); b.select(A(o.g.R1, o.NAME)); this.ghost = A(o.g.R1, o.NAME);
          this.keys = ['type:=index(' + lr(o.m.R1, o.m.C0, o.m.RL, o.m.C0) + ',match(', 'Left*2', 'type:,' + lr(o.m.R1, o.m.C0 + 1, o.m.RL, o.m.C0 + 1) + ',0))', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, o.g.R1, o.NAME, o.names[0]); } }); }
    ]
  });
  item({
    id: 'fn.round', level: 8, title: 'ROUND（四捨五入・切り捨て）', keys: ['type:=ROUND(数値, 桁数)'], mouse: 12, loose: true,
    what: '数値を指定した桁で丸める。桁数 0 で整数、-2 で百の位まで。ROUNDDOWN は切り捨て、ROUNDUP は切り上げ。',
    when: '円を千円・百万円単位に直すとき、端数を落とすとき。見た目だけ変える「表示形式」と違い、値そのものが丸まる。',
    tip: '表示形式で桁を隠しただけの数字は、合計したときに端数がずれて見える。資料の数字を合わせたいときは ROUND で値を丸める。',
    variants: [
      function (rng) { var g, d, T; return M({ prompt: '一番上の金額（円）を<b>千円単位に四捨五入</b>して。',
        setup: function (b) { d = costs(rng, rng.int(4, 6)).map(function (r, i) { return i ? [r[0], r[1] * 1000 + rng.int(1, 999)] : r; }); g = put(b, d, origin(rng)); b.fmtRange(g.nums, { nf: 'comma' }); b.sh.colW[g.CL] = 96; T = g.CL + 1; head(b, g.R0, T, '千円'); b.fmtRange(A(g.R1, T) + ':' + A(g.RL, T), { nf: 'comma' }); b.select(A(g.R1, T)); this.ghost = A(g.R1, T);
          this.keys = ['type:=round(', 'Left', 'type:/1000,0)', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, Math.round(d[1][1] / 1000)); } }); },
      function (rng) { var g, d, T; return M({ prompt: '一番上の金額の <b>100 円未満を切り捨て</b>て。',
        setup: function (b) { d = costs(rng, rng.int(4, 6)).map(function (r, i) { return i ? [r[0], r[1] * 10 + rng.int(1, 99)] : r; }); g = put(b, d, origin(rng)); b.fmtRange(g.nums, { nf: 'comma' }); T = g.CL + 1; head(b, g.R0, T, '切り捨て'); b.fmtRange(A(g.R1, T) + ':' + A(g.RL, T), { nf: 'comma' }); b.select(A(g.R1, T)); this.ghost = A(g.R1, T);
          this.keys = ['type:=rounddown(', 'Left', 'type:,-2)', 'Enter']; },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, Math.floor(d[1][1] / 100) * 100); } }); }
    ]
  });
  item({
    id: 'fn.concat', level: 8, title: '& で文字をつなぐ', keys: ['type:=A1&"-"&B1'], mouse: 12, loose: true,
    what: '& でセルの中身や文字をつなげて、1 つの文字列にする。',
    when: '地域コードと店舗番号から管理コードを作る、検索用のキーを作る（VLOOKUP の前準備）など。',
    tip: 'あいだに入れる文字は "-" のように二重引用符で囲む。数字も文字としてつながる。',
    variants: [
      function (rng) { var g, d, T; return M({ prompt: '一番上の行の<b>管理コード</b>を作って。地域コードと店舗No を <b>-（ハイフン）</b>でつなぐ。（例：E-101）', keys: ['type:=', 'Left*2', 'type:&"-"&', 'Left', 'Enter'],
        setup: function (b) { var n = rng.int(4, 6), rows = [['地域コード', '店舗No']]; for (var i = 0; i < n; i++) rows.push([rng.pick(['E', 'W', 'N', 'S']), rng.int(101, 199)]); d = rows; g = put(b, d, origin(rng)); b.sh.colW[g.C0] = 96; T = g.CL + 1; head(b, g.R0, T, '管理コード'); b.sh.colW[T] = 96; b.select(A(g.R1, T)); this.ghost = A(g.R1, T); },
        goal: function (b) { return ready(b) && cellOk(b, g.R1, T, d[1][0] + '-' + d[1][1]); } }); }
    ]
  });

  // ===== 実務課題（集大成） =====
  // 1 枚のシートで、関数とショートカットを組み合わせて資料を仕上げる。出題間隔には入れず、かかった時間を記録する。
  // 段階(stage)ごとに「どこを選んで(at)・何を押すか(keys)・できたか(ok)」を持つ。keys は at を選んだ状態から始める前提。
  var CASES = [];
  function kase(o) { CASES.push(o); }
  function stage(label, at, keys, ok, note) { return { label: label, at: at, keys: keys, ok: ok, note: note || '' }; }
  function rg(r1, c1, r2, c2) { return A(r1, c1) + ':' + A(r2, c2); }
  function sumOf(a) { return a.reduce(function (p, q) { return p + q; }, 0); }
  function boldAll(b, range) { return fmtAll(b, range, function (f) { return !!f.b; }); }
  function nfAll(b, range, nf) { return fmtAll(b, range, function (f) { return f.nf === nf; }); }
  function handoff() { return stage('カーソルを A1 に戻して保存', null, ['Ctrl+Home', 'Ctrl+S'], function (b) { return b.activeA1() === 'A1' && !b.isMulti() && b.saveCount > 0 && b.saved; }, '保存のあとに手を入れると未保存に戻るので、いちばん最後に。'); }
  function wide(b, c1, c2, w) { for (var c = c1; c <= c2; c++) b.sh.colW[c] = w; }

  kase({ id: 'case.report', title: '月次レポートを仕上げる', sub: '合計 → 構成比（$）→ 書式 → 保存', minutes: 2, uses: ['Alt+{eq}', 'F4', 'Ctrl+Enter', 'Ctrl+Shift+1', 'Ctrl+Shift+5'],
    build: function (rng) { var g, d, n, T, P, tot;
      return M({ prompt: '定例に出す月次レポート。<b>合計と構成比</b>を入れて、<b>見られる形</b>に整えて。終わったら A1 に戻して保存まで。',
        setup: function (b) {
          n = rng.int(5, 6); d = sales(rng, n, 3, 1230); d[0].push('合計', '構成比'); for (var i = 1; i <= n; i++) d[i].push('', '');
          g = put(b, d, 'B2'); T = g.C0 + 4; P = g.C0 + 5; b.load([['合計']], A(g.RL + 1, g.C0)); wide(b, g.C0 + 1, P, 84); b.select(A(g.R1, T));
          var rows = d.slice(1).map(function (r) { return r[1] + r[2] + r[3]; }); tot = sumOf(rows); var R = g.RL + 1;
          this.stages = [
            stage('店舗ごとの合計（' + XL.colName(T) + ' 列）', rg(g.R1, T, g.RL, T), ['Alt+{eq}'], function (b) { return colOk(b, T, g.R1, rows); }, '範囲を選んでから Alt + = を押すと、左に並んだ数字の合計がまとめて入る。'),
            stage('月ごとの合計（' + R + ' 行目）', rg(R, g.C0 + 1, R, T), ['Alt+{eq}'], function (b) { return [1, 2, 3].every(function (j) { return cellOk(b, R, g.C0 + j, sumOf(col(d, j))); }) && cellOk(b, R, T, tot); }),
            stage('構成比（店舗の合計 ÷ 全体の合計）', rg(g.R1, P, g.RL, P), ['type:=', 'Left', 'type:/', 'Left', 'Down*' + n, 'F4', 'Ctrl+Enter'], function (b) { return colOk(b, P, g.R1, rows.map(function (x) { return x / tot; })); }, '全体の合計セルは F4 で $ を付けて固定。Ctrl + Enter で選択範囲すべてに入る。'),
            stage('構成比を ％ 表示', rg(g.R1, P, g.RL, P), ['Ctrl+Shift+5'], function (b) { return nfAll(b, rg(g.R1, P, g.RL, P), 'percent'); }),
            stage('金額を桁区切り', rg(g.R1, g.C0 + 1, R, T), ['Ctrl+Shift+1'], function (b) { return nfAll(b, rg(g.R1, g.C0 + 1, R, T), 'comma'); }),
            stage('合計の行を太字', rg(R, g.C0, R, T), ['Ctrl+B'], function (b) { return boldAll(b, rg(R, g.C0, R, T)); }),
            stage('表に外枠の罫線', rg(g.R0, g.C0, R, P), ['Ctrl+Shift+{amp}'], function (b) { return outlined(b, rg(g.R0, g.C0, R, P)); }),
            handoff()
          ];
        } }); } });

  kase({ id: 'case.orders', title: '注文明細を完成させる', sub: 'VLOOKUP → 掛け算 → 合計 → 書式', minutes: 2, uses: ['type:=VLOOKUP(', 'Ctrl+Enter', 'Alt+{eq}', 'Ctrl+Shift+1'],
    build: function (rng) { var g, m, ms, n, picks = [], qty = [], R;
      return M({ prompt: '注文データが届いた。<b>単価をマスタから引いて、金額と合計</b>まで出して。数字は桁区切りで。',
        setup: function (b) {
          ms = master(rng, rng.int(5, 6), true); n = rng.int(5, 6); var rows = [['コード', '数量', '単価', '金額']];
          for (var i = 0; i < n; i++) { var k = rng.int(0, ms.codes.length - 1); picks.push(k); qty.push(rng.int(2, 30) * 10); rows.push([ms.codes[k], qty[i], '', '']); }
          g = put(b, rows, 'B2'); R = g.RL + 1; b.load([['合計']], A(R, g.C0)); m = put(b, ms.rows, A(g.R0, g.CL + 2)); b.sh.colW[m.C0 + 1] = 96; wide(b, g.C0 + 2, g.CL, 84);
          var prices = picks.map(function (k) { return ms.prices[k]; }), amts = prices.map(function (p, i) { return p * qty[i]; }), PR = g.C0 + 2, AM = g.CL;
          b.select(A(g.R1, PR));
          this.stages = [
            stage('単価をマスタから引く（全行）', rg(g.R1, PR, g.RL, PR), ['type:=vlookup(', 'Left*2', 'type:,' + ab(m.R1, m.C0, m.RL, m.CL) + ',3,0)', 'Ctrl+Enter'], function (b) { return colOk(b, PR, g.R1, prices); }, 'マスタの範囲には $ を付ける（F4）。最後の 0 は「完全一致」。XLOOKUP や INDEX+MATCH でもよい。'),
            stage('金額 ＝ 数量 × 単価（全行）', rg(g.R1, AM, g.RL, AM), ['type:=', 'Left*2', 'type:*', 'Left', 'Ctrl+Enter'], function (b) { return colOk(b, AM, g.R1, amts); }),
            stage('金額の合計', A(R, AM), ['Alt+{eq}', 'Enter'], function (b) { return cellOk(b, R, AM, sumOf(amts)); }),
            stage('単価と金額を桁区切り', rg(g.R1, PR, R, AM), ['Ctrl+Shift+1'], function (b) { return nfAll(b, rg(g.R1, PR, R, AM), 'comma'); }),
            stage('合計の行を太字', rg(R, g.C0, R, AM), ['Ctrl+B'], function (b) { return boldAll(b, rg(R, g.C0, R, AM)); }),
            handoff()
          ];
        } }); } });

  kase({ id: 'case.summary', title: '明細から地域別の集計表を作る', sub: 'SUMIF × 2 → 達成率 → IF で判定', minutes: 3, uses: ['type:=SUMIF(', 'F4', 'type:=IF(', 'Ctrl+Shift+5'],
    build: function (rng) { var g, q, d, regs, n;
      return M({ prompt: '店舗の明細から、右の<b>地域別の集計表</b>を埋めて。<b>達成率が 100% 以上なら OK、未満は NG</b> の判定も。',
        setup: function (b) {
          n = rng.int(8, 10); d = byRegion(rng, n); regs = d.regs; var rows = d.rows.map(function (r, i) { return i ? [r[0], r[1], r[2] * 10, (r[2] + rng.int(-3, 3) * 10) * 10] : ['地域', '店舗', '売上', '目標']; });
          rows[1][3] = rows[1][2] - 100; rows[2][3] = rows[2][2] + 4000;
          g = put(b, rows, 'B2'); q = put(b, [['地域', '売上', '目標', '達成率', '判定']].concat(regs.map(function (x) { return [x, '', '', '', '']; })), A(g.R0, g.CL + 2)); wide(b, g.C0 + 2, g.CL, 78); wide(b, q.C0 + 1, q.C0 + 2, 84);
          function by(j) { return regs.map(function (x) { return sumOf(rows.slice(1).filter(function (r) { return r[0] === x; }).map(function (r) { return r[j]; })); }); }
          var sv = by(2), tv = by(3), rate = sv.map(function (x, i) { return x / tv[i]; }), S1 = q.C0 + 1, T1 = q.C0 + 2, RT = q.C0 + 3, JD = q.CL;
          b.select(A(q.R1, S1));
          this.stages = [
            stage('地域ごとの売上合計', rg(q.R1, S1, q.RL, S1), ['type:=sumif(' + ab(g.R1, g.C0, g.RL, g.C0) + ',', 'Left', 'type:,' + ab(g.R1, g.C0 + 2, g.RL, g.C0 + 2) + ')', 'Ctrl+Enter'], function (b) { return colOk(b, S1, q.R1, sv); }, '条件は "関東" と打たず、集計表の地域のセルを指す。範囲 2 つには $ を付ける。'),
            stage('地域ごとの目標合計', rg(q.R1, T1, q.RL, T1), ['type:=sumif(' + ab(g.R1, g.C0, g.RL, g.C0) + ',', 'Left*2', 'type:,' + ab(g.R1, g.CL, g.RL, g.CL) + ')', 'Ctrl+Enter'], function (b) { return colOk(b, T1, q.R1, tv); }),
            stage('達成率 ＝ 売上 ÷ 目標', rg(q.R1, RT, q.RL, RT), ['type:=', 'Left*2', 'type:/', 'Left', 'Ctrl+Enter'], function (b) { return colOk(b, RT, q.R1, rate); }),
            stage('達成率を ％ 表示', rg(q.R1, RT, q.RL, RT), ['Ctrl+Shift+5'], function (b) { return nfAll(b, rg(q.R1, RT, q.RL, RT), 'percent'); }),
            stage('判定（100% 以上は OK、未満は NG）', rg(q.R1, JD, q.RL, JD), ['type:=if(', 'Left', 'type:>=1,"OK","NG")', 'Ctrl+Enter'], function (b) { return colOk(b, JD, q.R1, rate.map(function (x) { return x >= 1 ? 'OK' : 'NG'; })); }, '100% は数式の中では 1。文字は "OK" のように二重引用符で囲む。'),
            stage('売上と目標を桁区切り', rg(q.R1, S1, q.RL, T1), ['Ctrl+Shift+1'], function (b) { return nfAll(b, rg(q.R1, S1, q.RL, T1), 'comma'); }),
            handoff()
          ];
        } }); } });

  kase({ id: 'case.yoy', title: '前年比つきの表を提出用に整える', sub: '合計 → IFERROR → Alt のリボン操作', minutes: 3, uses: ['Alt+{eq}', 'type:=IFERROR(', 'Alt', 'H', 'B', 'A'],
    build: function (rng) { var g, n, R, G;
      return M({ prompt: '事業別の実績に<b>合計と伸び率</b>を入れて。前期が 0 の事業は<b>エラーにせず 0</b>。そのあと<b>罫線・中央揃え・目盛線</b>まで整えて。',
        setup: function (b) {
          n = rng.int(5, 6); var names = rng.shuffle(DIVS).slice(0, n), z = rng.int(1, n - 1), rows = [['事業部', '今期', '前期', '伸び率']], want = [];
          names.forEach(function (nm, i) { var prev = i === z ? 0 : rng.int(20, 90) * 100, now = rng.int(20, 99) * 100; rows.push([nm, now, prev, '']); want.push(prev ? now / prev - 1 : 0); });
          g = put(b, rows, 'B2'); R = g.RL + 1; G = g.CL; b.load([['合計']], A(R, g.C0)); wide(b, g.C0 + 1, G, 80);
          var sn = sumOf(col(rows, 1)), sp = sumOf(col(rows, 2)); want.push(sn / sp - 1);
          b.select(A(R, g.C0 + 1));
          this.stages = [
            stage('今期・前期の合計', rg(R, g.C0 + 1, R, g.C0 + 2), ['Alt+{eq}'], function (b) { return cellOk(b, R, g.C0 + 1, sn) && cellOk(b, R, g.C0 + 2, sp); }),
            stage('伸び率（今期 ÷ 前期 − 1。エラーは 0）を合計行まで', rg(g.R1, G, R, G), ['type:=iferror(', 'Left*2', 'type:/', 'Left', 'type:-1,0)', 'Ctrl+Enter'], function (b) { return colOk(b, G, g.R1, want); }, '式を IFERROR( … , 0) で包むと、#DIV/0! のときだけ 0 になる。'),
            stage('伸び率を ％ 表示', rg(g.R1, G, R, G), ['Ctrl+Shift+5'], function (b) { return nfAll(b, rg(g.R1, G, R, G), 'percent'); }),
            stage('金額を桁区切り', rg(g.R1, g.C0 + 1, R, g.C0 + 2), ['Ctrl+Shift+1'], function (b) { return nfAll(b, rg(g.R1, g.C0 + 1, R, g.C0 + 2), 'comma'); }),
            stage('見出しを中央揃え', rg(g.R0, g.C0, g.R0, G), ['Alt', 'H', 'A', 'C'], function (b) { return fmtAll(b, rg(g.R0, g.C0, g.R0, G), function (f) { return f.al === 'c'; }); }),
            stage('表全体に格子の罫線', rg(g.R0, g.C0, R, G), ['Alt', 'H', 'B', 'A'], function (b) { return fmtAll(b, rg(g.R0, g.C0, R, G), function (f) { return !!f.bd && f.bd.t && f.bd.b && f.bd.l && f.bd.r; }); }),
            stage('目盛線を消す', null, ['Alt', 'W', 'V', 'G'], function (b) { return b.sh.gridlines === false; }),
            handoff()
          ];
        } }); } });

  kase({ id: 'case.final', title: '卒業課題：明細から報告用の表まで', sub: '粗利 → SUMIF → 率 → 判定 → 合計 → 仕上げ', minutes: 5, uses: ['type:=SUMIF(', 'type:=IF(', 'Alt+{eq}', 'Alt', 'H', 'B', 'A'],
    build: function (rng) { var g, q, n, regs;
      return M({ prompt: '明細に<b>粗利</b>を足して、右に<b>地域別の報告用の表</b>を作って。<b>粗利率 30% 以上は OK</b>。合計・書式・罫線まで仕上げて保存。',
        setup: function (b) {
          n = rng.int(8, 9); var d = byRegion(rng, n); regs = d.regs; var rows = d.rows.map(function (r, i) { return i ? [r[0], r[1], r[2] * 100, Math.round(r[2] * 100 * rng.int(55, 80) / 100), ''] : ['地域', '店舗', '売上', '原価', '粗利']; });
          g = put(b, rows, 'B2'); var GP = g.CL; wide(b, g.C0 + 2, GP, 78);
          q = put(b, [['地域', '売上', '粗利', '粗利率', '判定']].concat(regs.map(function (x) { return [x, '', '', '', '']; })).concat([['合計', '', '', '', '']]), A(g.R0, g.CL + 2)); wide(b, q.C0 + 1, q.C0 + 2, 84);
          var gp = rows.slice(1).map(function (r) { return r[2] - r[3]; }), QL = q.RL - 1, R = q.RL, S1 = q.C0 + 1, G1 = q.C0 + 2, RT = q.C0 + 3, JD = q.CL;
          function by(vals) { return regs.map(function (x) { return sumOf(vals.filter(function (v, i) { return rows[i + 1][0] === x; })); }); }
          var sv = by(col(rows, 2)), gv = by(gp), rate = sv.map(function (x, i) { return gv[i] / x; }), ts = sumOf(sv), tg = sumOf(gv);
          b.select(A(g.R1, GP));
          this.stages = [
            stage('明細に粗利（売上 − 原価）を全行', rg(g.R1, GP, g.RL, GP), ['type:=', 'Left*2', 'type:-', 'Left', 'Ctrl+Enter'], function (b) { return colOk(b, GP, g.R1, gp); }),
            stage('地域ごとの売上合計', rg(q.R1, S1, QL, S1), ['type:=sumif(' + ab(g.R1, g.C0, g.RL, g.C0) + ',', 'Left', 'type:,' + ab(g.R1, g.C0 + 2, g.RL, g.C0 + 2) + ')', 'Ctrl+Enter'], function (b) { return colOk(b, S1, q.R1, sv); }, '条件は集計表の地域のセルを指す。範囲 2 つには $ を付ける。'),
            stage('地域ごとの粗利合計', rg(q.R1, G1, QL, G1), ['type:=sumif(' + ab(g.R1, g.C0, g.RL, g.C0) + ',', 'Left*2', 'type:,' + ab(g.R1, GP, g.RL, GP) + ')', 'Ctrl+Enter'], function (b) { return colOk(b, G1, q.R1, gv); }),
            stage('売上と粗利の合計（合計行）', rg(R, S1, R, G1), ['Alt+{eq}'], function (b) { return cellOk(b, R, S1, ts) && cellOk(b, R, G1, tg); }),
            stage('粗利率 ＝ 粗利 ÷ 売上（合計行まで）', rg(q.R1, RT, R, RT), ['type:=', 'Left', 'type:/', 'Left*2', 'Ctrl+Enter'], function (b) { return colOk(b, RT, q.R1, rate.concat([tg / ts])); }),
            stage('粗利率を ％ 表示', rg(q.R1, RT, R, RT), ['Ctrl+Shift+5'], function (b) { return nfAll(b, rg(q.R1, RT, R, RT), 'percent'); }),
            stage('判定（粗利率 30% 以上は OK、未満は NG）', rg(q.R1, JD, QL, JD), ['type:=if(', 'Left', 'type:>=0.3,"OK","NG")', 'Ctrl+Enter'], function (b) { return colOk(b, JD, q.R1, rate.map(function (x) { return x >= 0.3 ? 'OK' : 'NG'; })); }, '30% は数式の中では 0.3。'),
            stage('金額を桁区切り（明細と集計表）', rg(q.R1, S1, R, G1), ['Ctrl+Shift+1', 'Ctrl+Home', 'Right*3', 'Down*2', 'Ctrl+Shift+Right', 'Ctrl+Shift+Down', 'Ctrl+Shift+1'], function (b) { return nfAll(b, rg(q.R1, S1, R, G1), 'comma') && nfAll(b, rg(g.R1, g.C0 + 2, g.RL, GP), 'comma'); }, '離れた 2 か所。1 か所めを整えたら、もう 1 か所を選んで同じキー（F4 でも繰り返せる）。'),
            stage('合計の行を太字', rg(R, q.C0, R, JD), ['Ctrl+B'], function (b) { return boldAll(b, rg(R, q.C0, R, RT)); }),
            stage('集計表に格子の罫線', rg(q.R0, q.C0, R, JD), ['Alt', 'H', 'B', 'A'], function (b) { return fmtAll(b, rg(q.R0, q.C0, R, JD), function (f) { return !!f.bd && f.bd.t && f.bd.b && f.bd.l && f.bd.r; }); }),
            stage('目盛線を消す', null, ['Alt', 'W', 'V', 'G'], function (b) { return b.sh.gridlines === false; }),
            handoff()
          ];
        } }); } });

  // ---------- ミッション生成 ----------
  var byId = {};
  ITEMS.forEach(function (it, i) { it.app = 'excel'; it.order = i; byId[it.id] = it; });

  // variantIndex を省略するとランダム。同じ seed なら同じ盤面になる（やり直し用）
  function build(id, variantIndex, seed) {
    var it = byId[id];
    seed = seed === undefined ? Math.floor(Math.random() * 1e9) : seed;
    var rng = RNG(seed);
    var vi = variantIndex === undefined || variantIndex === null ? Math.floor(rng.next() * it.variants.length) : variantIndex % it.variants.length;
    var m = it.variants[vi](RNG(seed + 7919 * (vi + 1)));
    m.item = it; m.variant = vi; m.seed = seed;
    m.file = m.file || FILES[seed % FILES.length];
    m.who = WHO[(seed >> 3) % WHO.length];
    var b = new XL.Book();
    b.fileName = m.file;
    m.setup(b);
    if (m.par === undefined) m.par = KEYS.strokes(m.keys);      // 関数の課題は、手本の打鍵数を目安にする
    b.undoStack = b.undoStack || [];
    b.toast = null;
    m.book = b;
    return m;
  }

  var caseById = {};
  CASES.forEach(function (c) { c.app = 'excel'; caseById[c.id] = c; });
  // 実務課題を組み立てる。checks（段階ごとの出来）・goal（全部できて、入力中でない）・keys（手本を通しで）をここで付ける
  function buildCase(id, seed) {
    var cs = caseById[id];
    seed = seed === undefined ? Math.floor(Math.random() * 1e9) : seed;
    var m = cs.build(RNG(seed));
    m.item = cs; m.kase = cs; m.variant = 0; m.seed = seed;
    m.file = FILES[seed % FILES.length]; m.who = WHO[(seed >> 3) % 3];
    var b = new XL.Book();
    b.fileName = m.file;
    m.setup(b);
    m.checks = function (bk) { return m.stages.map(function (s) { var ok = false; try { ok = !!s.ok(bk); } catch (e) { ok = false; } return [s.label, ok]; }); };
    m.goal = function (bk) { return ready(bk) && m.checks(bk).every(function (c) { return c[1]; }); };
    m.atOk = function (s) { return !s.at || m.book.selA1() === s.at; };
    m.keys = []; m.stages.forEach(function (s) { m.keys = m.keys.concat(s.keys); });
    m.par = KEYS.strokes(m.keys);
    b.undoStack = []; b.toast = null; b.saved = false;
    m.book = b;
    return m;
  }

  root.EXCEL = { LEVELS: LEVELS, ITEMS: ITEMS, byId: byId, build: build, RNG: RNG, CASES: CASES, caseById: caseById, buildCase: buildCase };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.EXCEL;
})(typeof window !== 'undefined' ? window : globalThis);
