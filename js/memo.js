/* memo.js — キーの「覚え方」。Alt のあとに押す文字が、英語版のメニュー名のどの文字かを示す。
   en は英語版 Excel / PowerPoint のメニュー名、ja は日本語版の名前。文字が英語名に含まれないものは say（語呂）で補う。
   「なぜその文字になったか」の公式な説明ではなく、英語名と結び付けて覚えるための手がかり。 */
(function (root) {
  'use strict';
  var KEYS = root.KEYS || (typeof require !== 'undefined' ? require('./keys.js') : null);

  // Alt のあとに押す文字の道すじ。キーは「H O I」のように空白で区切る
  var TIPS = {
    excel: {
      'H': ['Home', 'ホーム'],
      'N': ['Insert', '挿入'],
      'P': ['Page Layout', 'ページ レイアウト'],
      'M': ['Formulas', '数式'],
      'A': ['Data', 'データ'],
      'R': ['Review', '校閲'],
      'W': ['View', '表示'],
      'H O': ['Format', '書式'],
      'H O I': ['AutoFit Column Width', '列の幅の自動調整'],
      'H O A': ['AutoFit Row Height', '行の高さの自動調整'],
      'H O W': ['Column Width', '列の幅'],
      'H O H': ['Row Height', '行の高さ'],
      'H O R': ['Rename Sheet', 'シート名の変更'],
      'H B': ['Borders', '罫線'],
      'H B A': ['All Borders', '格子'],
      'H B N': ['No Border', '枠なし'],
      'H A': ['Align', '揃える'],
      'H A C': ['Center', '中央'],
      'H A L': ['Left', '左'],
      'H A R': ['Right', '右'],
      'H H': ['Fill Color', '塗りつぶしの色', 'Highlight（目立たせる）の H'],
      'W F': ['Freeze Panes', 'ウィンドウ枠の固定'],
      'W F F': ['Freeze Panes', '同じ名前をもう一度'],
      'W V': ['View', '表示'],
      'W V G': ['Gridlines', '目盛線'],
      'A S': ['Sort', '並べ替え'],
      'A S D': ['Descending', '降順（大きい順）'],
      'A S A': ['Ascending', '昇順（小さい順）'],
      'A T': ['Filter', 'フィルター']
    },
    ppt: {
      'H': ['Home', 'ホーム'],
      'N': ['Insert', '挿入'],
      // 配置（Align）の中の名前は Align Left / Distribute Horizontally など。1 行に収めるため、決め手の単語だけを載せる
      'H G': ['Arrange', '配置'],
      'H G A': ['Align', '揃える'],
      'H G A L': ['Left', '左揃え'],
      'H G A C': ['Center', '左右中央揃え'],
      'H G A R': ['Right', '右揃え'],
      'H G A T': ['Top', '上揃え'],
      'H G A M': ['Middle', '上下中央揃え'],
      'H G A B': ['Bottom', '下揃え'],
      'H G A H': ['Horizontally', '左右に整列'],
      'H G A V': ['Vertically', '上下に整列'],
      'H G R': ['Bring to Front', '最前面へ移動'],
      'H G K': ['Send to Back', '最背面へ移動'],
      'H G F': ['Bring Forward', '前面へ移動'],
      'H G B': ['Send Backward', '背面へ移動'],
      'H G G': ['Group', 'グループ化'],
      'H G U': ['Ungroup', 'グループ解除']
    }
  };

  // Ctrl などと組み合わせる文字のうち、英語の頭文字（か、その中の 1 文字）とはっきり結び付くもの
  var COMBOS = {
    excel: {
      'Ctrl+B': ['Bold', '太字'], 'Ctrl+I': ['Italic', '斜体'], 'Ctrl+U': ['Underline', '下線'],
      'Ctrl+S': ['Save', '保存'], 'Ctrl+A': ['All', 'すべて選ぶ'], 'Ctrl+C': ['Copy', 'コピー'],
      'Ctrl+D': ['Down', '下へコピー'], 'Ctrl+R': ['Right', '右へコピー'],
      'Ctrl+F': ['Find', '検索'], 'Ctrl+N': ['New', '新規'], 'Ctrl+P': ['Print', '印刷'],
      'Ctrl+Shift+L': ['Filter', 'フィルター']
    },
    ppt: {
      'Ctrl+B': ['Bold', '太字'], 'Ctrl+I': ['Italic', '斜体'], 'Ctrl+U': ['Underline', '下線'],
      'Ctrl+S': ['Save', '保存'], 'Ctrl+A': ['All', 'すべて選ぶ'], 'Ctrl+C': ['Copy', 'コピー'],
      'Ctrl+G': ['Group', 'グループ化'], 'Ctrl+Shift+G': ['Group', 'Shift を足すと逆＝グループ解除'],
      'Ctrl+D': ['Duplicate', '複製'], 'Ctrl+Shift+D': ['Duplicate', 'スライドごと複製'],
      'Ctrl+E': ['Center', '中央揃え'], 'Ctrl+L': ['Left', '左揃え'], 'Ctrl+R': ['Right', '右揃え'],
      'Ctrl+Shift+C': ['Copy', '書式だけコピー'],
      'B': ['Black', '黒い画面'], 'W': ['White', '白い画面'], 'N': ['Next', '次へ'], 'P': ['Previous', '前へ']
    }
  };

  // 英語名の中で、そのキーの文字がある場所。単語の頭を優先し、なければ最初に出てくる場所。見つからなければ -1
  function spot(en, k) {
    var s = en.toUpperCase(), K = k.toUpperCase(), i;
    for (i = 0; i < s.length; i++) if (s[i] === K && (i === 0 || s[i - 1] === ' ')) return i;
    return s.indexOf(K);
  }
  function part(k, def) { return { k: k, en: def[0], ja: def[1], say: def[2] || '', hl: def[2] ? -1 : spot(def[0], k) }; }
  function strokes(tok) { return KEYS ? KEYS.strokes([tok]) : 1; }

  // 手本のキー列から、覚え方のまとまりを取り出す。at はそのまとまりが始まる手（0 始まり）、n は手数。
  // alt: Alt → 文字 → 文字…（parts は Alt のあとの文字ごと）／ combo: Ctrl+B のような 1 手
  function chunks(app, keys) {
    var tips = TIPS[app] || {}, combos = COMBOS[app] || {}, out = [], pos = 0, i = 0;
    while (i < keys.length) {
      var tok = keys[i];
      if (tok === 'Alt') {
        var j = i + 1, path = [], parts = [];
        while (j < keys.length && /^[A-Z0-9]$/.test(keys[j])) {
          path.push(keys[j]);
          var def = tips[path.join(' ')];
          if (!def) break;
          parts.push(part(keys[j], def)); j++;
        }
        if (parts.length) out.push({ kind: 'alt', at: pos, n: parts.length + 1, parts: parts });
        pos += j - i; i = j;
        continue;
      }
      var base = tok.replace(/\*\d+$/, ''), cd = combos[base];
      if (cd) out.push({ kind: 'combo', at: pos, n: strokes(tok), parts: [part(base.split('+').pop(), cd)], key: base });
      pos += strokes(tok); i++;
    }
    return out;
  }
  // いまの手（step）に合うまとまり：その手を含むもの → これから出てくるもの → 最後のもの
  function at(list, step) {
    if (!list.length) return null;
    var k;
    for (k = 0; k < list.length; k++) if (step >= list[k].at && step < list[k].at + list[k].n) return list[k];
    for (k = 0; k < list.length; k++) if (list[k].at >= step) return list[k];
    return list[list.length - 1];
  }

  root.MEMO = { TIPS: TIPS, COMBOS: COMBOS, chunks: chunks, at: at, spot: spot };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.MEMO;
})(typeof window !== 'undefined' ? window : globalThis);
