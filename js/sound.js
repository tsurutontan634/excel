/* sound.js — 効果音。音源ファイルを使わず、その場で合成する（鐘・木琴・やわらかい低音・キーの打鍵音） */
(function (root) {
  'use strict';
  var live = null, volume = 0.7;
  var PENTA = [523.25, 587.33, 659.25, 783.99, 880.0, 1046.5, 1174.66, 1318.51, 1567.98, 1760.0, 2093.0];   // ドレミソラ…（どの2音を重ねても濁らない）

  // 出口：音量 → コンプレッサー。別に、短い残響（ディレイ2本）を混ぜて空間を足す
  function graph(c) {
    var master = c.createGain(), comp = c.createDynamicsCompressor(), wet = c.createGain();
    master.gain.value = volume; comp.threshold.value = -16; comp.knee.value = 12; comp.ratio.value = 3; comp.attack.value = 0.003; comp.release.value = 0.2;
    master.connect(comp); comp.connect(c.destination);
    wet.gain.value = 0.2;
    [0.093, 0.171].forEach(function (t) {
      var d = c.createDelay(0.5), fb = c.createGain(), lp = c.createBiquadFilter();
      d.delayTime.value = t; fb.gain.value = 0.3; lp.type = 'lowpass'; lp.frequency.value = 2400;
      wet.connect(d); d.connect(lp); lp.connect(fb); fb.connect(d); lp.connect(master);
    });
    return { c: c, master: master, wet: wet };
  }
  var TIMBRE = {
    bell: { ratios: [1, 2, 3.01, 4.2], gains: [1, 0.42, 0.2, 0.09], decays: [1, 0.7, 0.45, 0.3], attack: 0.004 },
    wood: { ratios: [1, 3.93, 9.2], gains: [1, 0.3, 0.07], decays: [1, 0.22, 0.1], attack: 0.002 },
    soft: { ratios: [1, 2], gains: [1, 0.12], decays: [1, 0.6], attack: 0.014 }
  };
  function note(g, timbre, freq, t, dur, gain, dry) {
    var T = TIMBRE[timbre], c = g.c, bus = c.createGain();
    bus.gain.value = gain; bus.connect(g.master); if (!dry) bus.connect(g.wet);
    T.ratios.forEach(function (r, i) {
      var o = c.createOscillator(), e = c.createGain(), d = Math.max(0.03, dur * T.decays[i]);
      o.type = 'sine'; o.frequency.value = freq * r;
      e.gain.setValueAtTime(0.0001, t); e.gain.exponentialRampToValueAtTime(T.gains[i], t + T.attack); e.gain.exponentialRampToValueAtTime(0.0001, t + d);
      o.connect(e); e.connect(bus); o.start(t); o.stop(t + d + 0.02);
    });
  }
  function thump(g, t, gain) {            // 判子を押すような低い「トン」
    var c = g.c, o = c.createOscillator(), e = c.createGain();
    o.type = 'sine'; o.frequency.setValueAtTime(150, t); o.frequency.exponentialRampToValueAtTime(52, t + 0.09);
    e.gain.setValueAtTime(0.0001, t); e.gain.exponentialRampToValueAtTime(gain, t + 0.005); e.gain.exponentialRampToValueAtTime(0.0001, t + 0.16);
    o.connect(e); e.connect(g.master); o.start(t); o.stop(t + 0.2);
  }
  function tick(g, t, gain) {             // キーの打鍵音：ごく短いノイズ＋小さな低音
    var c = g.c, len = Math.floor(c.sampleRate * 0.022), buf = c.createBuffer(1, len, c.sampleRate), d = buf.getChannelData(0), i;
    for (i = 0; i < len; i++) d[i] = (Math.random() * 2 - 1) * Math.pow(1 - i / len, 3);
    var src = c.createBufferSource(), bp = c.createBiquadFilter(), e = c.createGain();
    src.buffer = buf; bp.type = 'bandpass'; bp.frequency.value = 1900 + Math.random() * 500; bp.Q.value = 0.9; e.gain.value = gain;
    src.connect(bp); bp.connect(e); e.connect(g.master); src.start(t);
    var o = c.createOscillator(), e2 = c.createGain();
    o.type = 'sine'; o.frequency.setValueAtTime(190, t); o.frequency.exponentialRampToValueAtTime(90, t + 0.03);
    e2.gain.setValueAtTime(gain * 0.9, t); e2.gain.exponentialRampToValueAtTime(0.0001, t + 0.04);
    o.connect(e2); e2.connect(g.master); o.start(t); o.stop(t + 0.05);
  }
  var KINDS = {
    key: function (g, t) { tick(g, t, 0.13); },
    good: function (g, t, o) {            // PERFECT：連続するほど音階が上がる
      var n = Math.min(6, Math.max(0, (o.combo || 1) - 1));
      thump(g, t, 0.22); note(g, 'bell', PENTA[n + 2], t + 0.01, 0.55, 0.16); note(g, 'bell', PENTA[n + 4], t + 0.085, 0.8, 0.17);
    },
    hard: function (g, t) { note(g, 'wood', 392.0, t, 0.32, 0.22); note(g, 'wood', 523.25, t + 0.09, 0.4, 0.2); },
    again: function (g, t) { note(g, 'soft', 311.13, t, 0.28, 0.2, true); note(g, 'soft', 233.08, t + 0.13, 0.42, 0.2, true); },
    intro: function (g, t) { [523.25, 659.25, 783.99].forEach(function (f, i) { note(g, 'bell', f, t + i * 0.07, 0.7, 0.13); }); },
    tick: function (g, t) { note(g, 'wood', 880.0, t, 0.22, 0.17); note(g, 'wood', 1318.51, t + 0.05, 0.25, 0.13); },
    known: function (g, t) { note(g, 'wood', 659.25, t, 0.3, 0.2); note(g, 'wood', 987.77, t + 0.07, 0.35, 0.18); },
    start: function (g, t) { note(g, 'wood', 392.0, t, 0.25, 0.2); note(g, 'wood', 587.33, t + 0.1, 0.25, 0.2); note(g, 'wood', 783.99, t + 0.2, 0.4, 0.2); },
    end: function (g, t) { [523.25, 783.99, 1046.5, 1318.51].forEach(function (f, i) { note(g, 'bell', f, t + i * 0.1, 1.3, 0.13); }); },
    rank: function (g, t) { thump(g, t, 0.25); [783.99, 1046.5, 1318.51, 1567.98, 2093.0].forEach(function (f, i) { note(g, 'bell', f, t + i * 0.075, 1.5, 0.12); }); },
    best: function (g, t) { thump(g, t, 0.25); [659.25, 880.0, 1318.51, 1760.0].forEach(function (f, i) { note(g, 'bell', f, t + i * 0.08, 1.2, 0.13); }); }
  };
  function unlock() {
    try {
      if (!live) { var AC = root.AudioContext || root.webkitAudioContext; if (!AC) return null; live = graph(new AC()); }
      if (live.c.state === 'suspended') live.c.resume();
      return live;
    } catch (e) { return null; }
  }
  function play(kind, opts) {
    try { var g = unlock(); if (!g || !KINDS[kind] || volume <= 0) return; g.master.gain.value = volume; KINDS[kind](g, g.c.currentTime + 0.005, opts || {}); } catch (e) { /* 音が出せなくても続行 */ }
  }
  // 音を画面外で合成して、無音でないか・割れていないかを数値で確かめる（テスト用）
  function measure(kind, opts) {
    var OC = root.OfflineAudioContext || root.webkitOfflineAudioContext, c = new OC(1, 44100 * 2, 44100), g = graph(c);
    KINDS[kind](g, 0.01, opts || {});
    return c.startRendering().then(function (buf) {
      var d = buf.getChannelData(0), peak = 0, sum = 0, i;
      for (i = 0; i < d.length; i++) { var a = Math.abs(d[i]); if (a > peak) peak = a; sum += a * a; }
      return { peak: peak, rms: Math.sqrt(sum / d.length) };
    });
  }
  root.SND = { play: play, unlock: unlock, measure: measure, kinds: Object.keys(KINDS), setVolume: function (v) { volume = Math.max(0, Math.min(1, v)); } };
})(typeof window !== 'undefined' ? window : globalThis);
