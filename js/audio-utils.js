/* WAV 읽기 + MP3 변환 (lamejs). 브라우저 전역 lamejs 또는 Node require('lamejs') 사용 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory(require('lamejs'));
  else root.AudioUtils = factory(root.lamejs);
})(typeof globalThis !== 'undefined' ? globalThis : typeof self !== 'undefined' ? self : this, function (lamejs) {
  'use strict';

  /** WAV(PCM 16bit) 파싱 → {sampleRate, channels, samples:Int16Array, durationMs} */
  function parseWav(u8) {
    var dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    function str(o, n) { var s = ''; for (var i = 0; i < n; i++) s += String.fromCharCode(dv.getUint8(o + i)); return s; }
    if (str(0, 4) !== 'RIFF' || str(8, 4) !== 'WAVE') throw new Error('WAV 형식이 아닙니다');
    var off = 12, fmt = null, data = null;
    while (off + 8 <= u8.length) {
      var id = str(off, 4), size = dv.getUint32(off + 4, true);
      if (id === 'fmt ') fmt = { channels: dv.getUint16(off + 10, true), sampleRate: dv.getUint32(off + 12, true), bits: dv.getUint16(off + 22, true) };
      else if (id === 'data') { data = { off: off + 8, size: Math.min(size, u8.length - off - 8) }; break; }
      off += 8 + size + (size % 2);
    }
    if (!fmt || !data) throw new Error('WAV 헤더를 읽을 수 없습니다');
    if (fmt.bits !== 16) throw new Error('16bit WAV만 지원합니다');
    var n = Math.floor(data.size / 2);
    var samples = new Int16Array(n);
    for (var i = 0; i < n; i++) samples[i] = dv.getInt16(data.off + i * 2, true);
    return { sampleRate: fmt.sampleRate, channels: fmt.channels, samples: samples,
      durationMs: Math.round(n / fmt.channels / fmt.sampleRate * 1000) };
  }

  /** WAV → MP3 (모노 기준). 실패하면 예외 */
  function wavToMp3(u8, kbps) {
    var w = parseWav(u8);
    var mono = w.samples;
    if (w.channels === 2) { mono = new Int16Array(w.samples.length / 2); for (var i = 0; i < mono.length; i++) mono[i] = (w.samples[2 * i] + w.samples[2 * i + 1]) >> 1; }
    var enc = new lamejs.Mp3Encoder(1, w.sampleRate, kbps || 64);
    var chunks = [], block = 1152 * 8, total = 0;
    for (var p = 0; p < mono.length; p += block) {
      var buf = enc.encodeBuffer(mono.subarray(p, p + block));
      if (buf.length) { chunks.push(new Uint8Array(buf)); total += buf.length; }
    }
    var end = enc.flush(); if (end.length) { chunks.push(new Uint8Array(end)); total += end.length; }
    var out = new Uint8Array(total), o = 0;
    chunks.forEach(function (c) { out.set(c, o); o += c.length; });
    return { data: out, durationMs: w.durationMs };
  }

  function base64ToBytes(b64) {
    if (typeof atob === 'function') {
      var bin = atob(b64), u8 = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
      return u8;
    }
    return new Uint8Array(Buffer.from(b64, 'base64'));
  }

  return { parseWav: parseWav, wavToMp3: wavToMp3, base64ToBytes: base64ToBytes };
});
