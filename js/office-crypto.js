/*!
 * office-crypto.js — giải mã mật khẩu mở file OOXML (ECMA-376) thuần JS.
 *
 * Hỗ trợ:
 *   - Agile Encryption (v4.4): AES-CBC, SHA-1/256/384/512, spinCount lặp khóa.
 *   - Standard Encryption (v3.2/v4.2): AES-ECB, SHA-1, 50.000 vòng lặp khóa.
 * Chỉ xử lý mật khẩu do chính người dùng cung cấp (nhập tay, danh sách gợi ý
 * hoặc mẫu ký tự tự đặt) và không gửi bất kỳ dữ liệu nào ra ngoài thiết bị.
 *
 * Thuần JS (không DOM, không Web Crypto) để chạy được cả trong Web Worker.
 * Không log mật khẩu; không giữ tham chiếu tới khóa ngoài phạm vi hàm.
 *
 * Tham chiếu: [MS-OFFCRYPTO] §2.3.4.4, §2.3.4.5, §2.3.4.7, §2.3.4.10–§2.3.4.15.
 */
(function (root, factory) {
  'use strict';
  var api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.OfficeCrypto = api;
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var SEGMENT_SIZE = 4096;
  var BLOCK_KEY_VERIFIER_INPUT = [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79];
  var BLOCK_KEY_VERIFIER_HASH = [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e];
  var BLOCK_KEY_VALUE = [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6];

  function makeError(code) {
    var err = new Error(code);
    err.code = code;
    return err;
  }

  /* ------------------------------ Tiện ích byte ------------------------- */

  function toBytes(input) {
    if (input instanceof Uint8Array) return input;
    if (typeof ArrayBuffer !== 'undefined' && input instanceof ArrayBuffer) {
      return new Uint8Array(input);
    }
    if (typeof ArrayBuffer !== 'undefined' && ArrayBuffer.isView(input)) {
      return new Uint8Array(input.buffer, input.byteOffset, input.byteLength);
    }
    throw makeError('CRYPTO_CORRUPT');
  }

  function concat(a, b) {
    var out = new Uint8Array(a.length + b.length);
    out.set(a, 0);
    out.set(b, a.length);
    return out;
  }

  function padTruncate(src, size, padByte) {
    if (src.length === size) return src;
    var out = new Uint8Array(size);
    var n = Math.min(size, src.length);
    out.set(src.subarray(0, n));
    for (var i = n; i < size; i++) out[i] = padByte;
    return out;
  }

  function bytesEqual(a, b, len) {
    var n = (len == null) ? Math.min(a.length, b.length) : len;
    if (n > a.length || n > b.length) return false;
    for (var i = 0; i < n; i++) {
      if (a[i] !== b[i]) return false;
    }
    return true;
  }

  function writeU32LE(bytes, off, value) {
    bytes[off] = value & 0xff;
    bytes[off + 1] = (value >>> 8) & 0xff;
    bytes[off + 2] = (value >>> 16) & 0xff;
    bytes[off + 3] = (value >>> 24) & 0xff;
  }

  function writeU32BE(bytes, off, value) {
    bytes[off] = (value >>> 24) & 0xff;
    bytes[off + 1] = (value >>> 16) & 0xff;
    bytes[off + 2] = (value >>> 8) & 0xff;
    bytes[off + 3] = value & 0xff;
  }

  function readU32LE(bytes, off) {
    return (bytes[off] | (bytes[off + 1] << 8) | (bytes[off + 2] << 16) | (bytes[off + 3] << 24)) >>> 0;
  }

  function readU32BE(bytes, off) {
    return ((bytes[off] << 24) | (bytes[off + 1] << 16) | (bytes[off + 2] << 8) | bytes[off + 3]) >>> 0;
  }

  function readU16LE(bytes, off) {
    return bytes[off] | (bytes[off + 1] << 8);
  }

  function readU64LE(bytes, off) {
    var lo = readU32LE(bytes, off);
    var hi = readU32LE(bytes, off + 4);
    return hi * 0x100000000 + lo;
  }

  function utf16leBytes(str) {
    var out = new Uint8Array(str.length * 2);
    for (var i = 0; i < str.length; i++) {
      var c = str.charCodeAt(i);
      out[i * 2] = c & 0xff;
      out[i * 2 + 1] = c >> 8;
    }
    return out;
  }

  function utf8Decode(bytes) {
    var out = '';
    var i = 0;
    while (i < bytes.length) {
      var b = bytes[i++];
      if (b < 0x80) {
        out += String.fromCharCode(b);
      } else if (b < 0xe0) {
        out += String.fromCharCode(((b & 0x1f) << 6) | (bytes[i++] & 0x3f));
      } else if (b < 0xf0) {
        out += String.fromCharCode(((b & 0x0f) << 12) | ((bytes[i++] & 0x3f) << 6) | (bytes[i++] & 0x3f));
      } else {
        var cp = ((b & 0x07) << 18) | ((bytes[i++] & 0x3f) << 12) | ((bytes[i++] & 0x3f) << 6) | (bytes[i++] & 0x3f);
        cp -= 0x10000;
        out += String.fromCharCode(0xd800 + (cp >> 10), 0xdc00 + (cp & 0x3ff));
      }
    }
    return out;
  }

  var B64_LOOKUP = (function () {
    var table = new Int16Array(256);
    var chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
    var i;
    for (i = 0; i < 256; i++) table[i] = -1;
    for (i = 0; i < 64; i++) table[chars.charCodeAt(i)] = i;
    return table;
  })();

  function base64Decode(str) {
    var out = [];
    var buf = 0;
    var bits = 0;
    for (var i = 0; i < str.length; i++) {
      var code = str.charCodeAt(i);
      if (code === 0x3d) break; // '='
      var value = B64_LOOKUP[code & 0xff];
      if (value < 0) continue;
      buf = (buf << 6) | value;
      bits += 6;
      if (bits >= 8) {
        bits -= 8;
        out.push((buf >> bits) & 0xff);
      }
    }
    return new Uint8Array(out);
  }

  /* --------------------------------- SHA-1 ------------------------------ */

  function sha1(data) {
    var len = data.length;
    var padLen = ((len + 9 + 63) >> 6) << 6;
    var msg = new Uint8Array(padLen);
    msg.set(data);
    msg[len] = 0x80;
    var bitsHi = Math.floor((len * 8) / 0x100000000);
    var bitsLo = (len * 8) % 0x100000000;
    writeU32BE(msg, padLen - 8, bitsHi);
    writeU32BE(msg, padLen - 4, bitsLo);

    var h0 = 0x67452301, h1 = 0xefcdab89, h2 = 0x98badcfe, h3 = 0x10325476, h4 = 0xc3d2e1f0;
    var w = new Uint32Array(80);
    var block, i;
    for (block = 0; block < padLen; block += 64) {
      for (i = 0; i < 16; i++) w[i] = readU32BE(msg, block + i * 4);
      for (i = 16; i < 80; i++) {
        var v = w[i - 3] ^ w[i - 8] ^ w[i - 14] ^ w[i - 16];
        w[i] = ((v << 1) | (v >>> 31)) >>> 0;
      }
      var a = h0, b = h1, c = h2, d = h3, e = h4;
      for (i = 0; i < 80; i++) {
        var f, k;
        if (i < 20) { f = (b & c) | ((~b) & d); k = 0x5a827999; }
        else if (i < 40) { f = b ^ c ^ d; k = 0x6ed9eba1; }
        else if (i < 60) { f = (b & c) | (b & d) | (c & d); k = 0x8f1bbcdc; }
        else { f = b ^ c ^ d; k = 0xca62c1d6; }
        var t = ((((a << 5) | (a >>> 27)) >>> 0) + f + e + k + w[i]) >>> 0;
        e = d; d = c; c = ((b << 30) | (b >>> 2)) >>> 0; b = a; a = t;
      }
      h0 = (h0 + a) >>> 0; h1 = (h1 + b) >>> 0; h2 = (h2 + c) >>> 0;
      h3 = (h3 + d) >>> 0; h4 = (h4 + e) >>> 0;
    }
    var out = new Uint8Array(20);
    writeU32BE(out, 0, h0); writeU32BE(out, 4, h1); writeU32BE(out, 8, h2);
    writeU32BE(out, 12, h3); writeU32BE(out, 16, h4);
    return out;
  }

  /* -------------------------------- SHA-256 ----------------------------- */

  var K256 = new Uint32Array([
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2
  ]);

  function sha256(data) {
    var len = data.length;
    var padLen = ((len + 9 + 63) >> 6) << 6;
    var msg = new Uint8Array(padLen);
    msg.set(data);
    msg[len] = 0x80;
    writeU32BE(msg, padLen - 8, Math.floor((len * 8) / 0x100000000));
    writeU32BE(msg, padLen - 4, (len * 8) % 0x100000000);

    var h0 = 0x6a09e667, h1 = 0xbb67ae85, h2 = 0x3c6ef372, h3 = 0xa54ff53a;
    var h4 = 0x510e527f, h5 = 0x9b05688c, h6 = 0x1f83d9ab, h7 = 0x5be0cd19;
    var w = new Uint32Array(64);
    var block, i;
    for (block = 0; block < padLen; block += 64) {
      for (i = 0; i < 16; i++) w[i] = readU32BE(msg, block + i * 4);
      for (i = 16; i < 64; i++) {
        var x = w[i - 15];
        var s0 = (((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3)) >>> 0;
        var y = w[i - 2];
        var s1 = (((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10)) >>> 0;
        w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
      }
      var a = h0, b = h1, c = h2, d = h3, e = h4, f = h5, g = h6, h = h7;
      for (i = 0; i < 64; i++) {
        var S1 = (((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7))) >>> 0;
        var ch = ((e & f) ^ ((~e) & g)) >>> 0;
        var t1 = (h + S1 + ch + K256[i] + w[i]) >>> 0;
        var S0 = (((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10))) >>> 0;
        var maj = ((a & b) ^ (a & c) ^ (b & c)) >>> 0;
        var t2 = (S0 + maj) >>> 0;
        h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = b; b = a; a = (t1 + t2) >>> 0;
      }
      h0 = (h0 + a) >>> 0; h1 = (h1 + b) >>> 0; h2 = (h2 + c) >>> 0; h3 = (h3 + d) >>> 0;
      h4 = (h4 + e) >>> 0; h5 = (h5 + f) >>> 0; h6 = (h6 + g) >>> 0; h7 = (h7 + h) >>> 0;
    }
    var out = new Uint8Array(32);
    writeU32BE(out, 0, h0); writeU32BE(out, 4, h1); writeU32BE(out, 8, h2); writeU32BE(out, 12, h3);
    writeU32BE(out, 16, h4); writeU32BE(out, 20, h5); writeU32BE(out, 24, h6); writeU32BE(out, 28, h7);
    return out;
  }

  /* ----------------------------- SHA-512 / 384 -------------------------- */

  var K512_HEX = (
    '428a2f98d728ae22,7137449123ef65cd,b5c0fbcfec4d3b2f,e9b5dba58189dbbc,' +
    '3956c25bf348b538,59f111f1b605d019,923f82a4af194f9b,ab1c5ed5da6d8118,' +
    'd807aa98a3030242,12835b0145706fbe,243185be4ee4b28c,550c7dc3d5ffb4e2,' +
    '72be5d74f27b896f,80deb1fe3b1696b1,9bdc06a725c71235,c19bf174cf692694,' +
    'e49b69c19ef14ad2,efbe4786384f25e3,0fc19dc68b8cd5b5,240ca1cc77ac9c65,' +
    '2de92c6f592b0275,4a7484aa6ea6e483,5cb0a9dcbd41fbd4,76f988da831153b5,' +
    '983e5152ee66dfab,a831c66d2db43210,b00327c898fb213f,bf597fc7beef0ee4,' +
    'c6e00bf33da88fc2,d5a79147930aa725,06ca6351e003826f,142929670a0e6e70,' +
    '27b70a8546d22ffc,2e1b21385c26c926,4d2c6dfc5ac42aed,53380d139d95b3df,' +
    '650a73548baf63de,766a0abb3c77b2a8,81c2c92e47edaee6,92722c851482353b,' +
    'a2bfe8a14cf10364,a81a664bbc423001,c24b8b70d0f89791,c76c51a30654be30,' +
    'd192e819d6ef5218,d69906245565a910,f40e35855771202a,106aa07032bbd1b8,' +
    '19a4c116b8d2d0c8,1e376c085141ab53,2748774cdf8eeb99,34b0bcb5e19b48a8,' +
    '391c0cb3c5c95a63,4ed8aa4ae3418acb,5b9cca4f7763e373,682e6ff3d6b2b8a3,' +
    '748f82ee5defb2fc,78a5636f43172f60,84c87814a1f0ab72,8cc702081a6439ec,' +
    '90befffa23631e28,a4506cebde82bde9,bef9a3f7b2c67915,c67178f2e372532b,' +
    'ca273eceea26619c,d186b8c721c0c207,eada7dd6cde0eb1e,f57d4f7fee6ed178,' +
    '06f067aa72176fba,0a637dc5a2c898a6,113f9804bef90dae,1b710b35131c471b,' +
    '28db77f523047d84,32caab7b40c72493,3c9ebe0a15c9bebc,431d67c49c100d4c,' +
    '4cc5d4becb3e42b6,597f299cfc657e2a,5fcb6fab3ad6faec,6c44198c4a475817'
  ).split(',');

  var K512H = new Uint32Array(80);
  var K512L = new Uint32Array(80);
  (function () {
    for (var i = 0; i < 80; i++) {
      K512H[i] = parseInt(K512_HEX[i].slice(0, 8), 16);
      K512L[i] = parseInt(K512_HEX[i].slice(8), 16);
    }
  })();

  var IV512 = ['6a09e667f3bcc908', 'bb67ae8584caa73b', '3c6ef372fe94f82b', 'a54ff53a5f1d36f1',
    '510e527fade682d1', '9b05688c2b3e6c1f', '1f83d9abfb41bd6b', '5be0cd19137e2179'];
  var IV384 = ['cbbb9d5dc1059ed8', '629a292a367cd507', '9159015a3070dd17', '152fecd8f70e5939',
    '67332667ffc00b31', '8eb44a8768581511', 'db0c2e0d64f98fa7', '47b5481dbefa4fa4'];

  function ivFromHex(list) {
    var out = new Uint32Array(16);
    for (var i = 0; i < 8; i++) {
      out[i * 2] = parseInt(list[i].slice(0, 8), 16);
      out[i * 2 + 1] = parseInt(list[i].slice(8), 16);
    }
    return out;
  }

  function sha512WithIV(data, iv, outLen) {
    var len = data.length;
    var padLen = ((len + 17 + 127) >> 7) << 7;
    var msg = new Uint8Array(padLen);
    msg.set(data);
    msg[len] = 0x80;
    var bits = len * 8;
    writeU32BE(msg, padLen - 8, Math.floor(bits / 0x100000000));
    writeU32BE(msg, padLen - 4, bits % 0x100000000);

    var aH = iv[0], aL = iv[1], bH = iv[2], bL = iv[3], cH = iv[4], cL = iv[5], dH = iv[6], dL = iv[7];
    var eH = iv[8], eL = iv[9], fH = iv[10], fL = iv[11], gH = iv[12], gL = iv[13], hH = iv[14], hL = iv[15];
    var WH = new Uint32Array(80);
    var WL = new Uint32Array(80);
    var block, i;

    for (block = 0; block < padLen; block += 128) {
      for (i = 0; i < 16; i++) {
        WH[i] = readU32BE(msg, block + i * 8);
        WL[i] = readU32BE(msg, block + i * 8 + 4);
      }
      for (i = 16; i < 80; i++) {
        var x15H = WH[i - 15], x15L = WL[i - 15];
        // sigma0 = ROTR1 ^ ROTR8 ^ SHR7
        var g0h = (((x15H >>> 1) | (x15L << 31)) ^ ((x15H >>> 8) | (x15L << 24)) ^ (x15H >>> 7)) >>> 0;
        var g0l = (((x15L >>> 1) | (x15H << 31)) ^ ((x15L >>> 8) | (x15H << 24)) ^ ((x15L >>> 7) | (x15H << 25))) >>> 0;
        var x2H = WH[i - 2], x2L = WL[i - 2];
        // sigma1 = ROTR19 ^ ROTR61 ^ SHR6
        var g1h = (((x2H >>> 19) | (x2L << 13)) ^ ((x2L >>> 29) | (x2H << 3)) ^ (x2H >>> 6)) >>> 0;
        var g1l = (((x2L >>> 19) | (x2H << 13)) ^ ((x2H >>> 29) | (x2L << 3)) ^ ((x2L >>> 6) | (x2H << 26))) >>> 0;
        var lo = g1l + WL[i - 7] + g0l + WL[i - 16];
        var carry = Math.floor(lo / 0x100000000);
        WL[i] = lo >>> 0;
        WH[i] = (g1h + WH[i - 7] + g0h + WH[i - 16] + carry) >>> 0;
      }

      var sAH = aH, sAL = aL, sBH = bH, sBL = bL, sCH = cH, sCL = cL, sDH = dH, sDL = dL;
      var sEH = eH, sEL = eL, sFH = fH, sFL = fL, sGH = gH, sGL = gL, sHH = hH, sHL = hL;

      for (i = 0; i < 80; i++) {
        // Sigma1(e) = ROTR14 ^ ROTR18 ^ ROTR41
        var S1h = (((sEH >>> 14) | (sEL << 18)) ^ ((sEH >>> 18) | (sEL << 14)) ^ ((sEL >>> 9) | (sEH << 23))) >>> 0;
        var S1l = (((sEL >>> 14) | (sEH << 18)) ^ ((sEL >>> 18) | (sEH << 14)) ^ ((sEH >>> 9) | (sEL << 23))) >>> 0;
        var chH = ((sEH & sFH) ^ ((~sEH) & sGH)) >>> 0;
        var chL = ((sEL & sFL) ^ ((~sEL) & sGL)) >>> 0;

        var t1l = sHL + S1l + chL + K512L[i] + WL[i];
        var c1 = Math.floor(t1l / 0x100000000);
        var T1l = t1l >>> 0;
        var T1h = (sHH + S1h + chH + K512H[i] + WH[i] + c1) >>> 0;

        // Sigma0(a) = ROTR28 ^ ROTR34 ^ ROTR39
        var S0h = (((sAH >>> 28) | (sAL << 4)) ^ ((sAL >>> 2) | (sAH << 30)) ^ ((sAL >>> 7) | (sAH << 25))) >>> 0;
        var S0l = (((sAL >>> 28) | (sAH << 4)) ^ ((sAH >>> 2) | (sAL << 30)) ^ ((sAH >>> 7) | (sAL << 25))) >>> 0;
        var majH = ((sAH & sBH) ^ (sAH & sCH) ^ (sBH & sCH)) >>> 0;
        var majL = ((sAL & sBL) ^ (sAL & sCL) ^ (sBL & sCL)) >>> 0;

        var t2l = S0l + majL;
        var c2 = t2l > 0xffffffff ? 1 : 0;
        var T2l = t2l >>> 0;
        var T2h = (S0h + majH + c2) >>> 0;

        var el = sDL + T1l;
        var c3 = el > 0xffffffff ? 1 : 0;

        sHH = sGH; sHL = sGL;
        sGH = sFH; sGL = sFL;
        sFH = sEH; sFL = sEL;
        sEH = (sDH + T1h + c3) >>> 0; sEL = el >>> 0;
        sDH = sCH; sDL = sCL;
        sCH = sBH; sCL = sBL;
        sBH = sAH; sBL = sAL;
        var al = T1l + T2l;
        var c4 = al > 0xffffffff ? 1 : 0;
        sAH = (T1h + T2h + c4) >>> 0;
        sAL = al >>> 0;
      }

      var lo1 = aL + sAL; var k1 = Math.floor(lo1 / 0x100000000);
      var lo2 = bL + sBL; var k2 = Math.floor(lo2 / 0x100000000);
      var lo3 = cL + sCL; var k3 = Math.floor(lo3 / 0x100000000);
      var lo4 = dL + sDL; var k4 = Math.floor(lo4 / 0x100000000);
      var lo5 = eL + sEL; var k5 = Math.floor(lo5 / 0x100000000);
      var lo6 = fL + sFL; var k6 = Math.floor(lo6 / 0x100000000);
      var lo7 = gL + sGL; var k7 = Math.floor(lo7 / 0x100000000);
      var lo8 = hL + sHL; var k8 = Math.floor(lo8 / 0x100000000);
      aH = (aH + sAH + k1) >>> 0; aL = lo1 >>> 0;
      bH = (bH + sBH + k2) >>> 0; bL = lo2 >>> 0;
      cH = (cH + sCH + k3) >>> 0; cL = lo3 >>> 0;
      dH = (dH + sDH + k4) >>> 0; dL = lo4 >>> 0;
      eH = (eH + sEH + k5) >>> 0; eL = lo5 >>> 0;
      fH = (fH + sFH + k6) >>> 0; fL = lo6 >>> 0;
      gH = (gH + sGH + k7) >>> 0; gL = lo7 >>> 0;
      hH = (hH + sHH + k8) >>> 0; hL = lo8 >>> 0;
    }

    var full = new Uint8Array(64);
    writeU32BE(full, 0, aH); writeU32BE(full, 4, aL);
    writeU32BE(full, 8, bH); writeU32BE(full, 12, bL);
    writeU32BE(full, 16, cH); writeU32BE(full, 20, cL);
    writeU32BE(full, 24, dH); writeU32BE(full, 28, dL);
    writeU32BE(full, 32, eH); writeU32BE(full, 36, eL);
    writeU32BE(full, 40, fH); writeU32BE(full, 44, fL);
    writeU32BE(full, 48, gH); writeU32BE(full, 52, gL);
    writeU32BE(full, 56, hH); writeU32BE(full, 60, hL);
    return outLen ? full.subarray(0, outLen) : full;
  }

  var SHA512_IV = ivFromHex(IV512);
  var SHA384_IV = ivFromHex(IV384);

  function sha512(data) { return sha512WithIV(data, SHA512_IV, 64); }
  function sha384(data) { return sha512WithIV(data, SHA384_IV, 48); }

  var HASHES = {
    SHA1: { fn: sha1, size: 20 },
    SHA256: { fn: sha256, size: 32 },
    SHA384: { fn: sha384, size: 48 },
    SHA512: { fn: sha512, size: 64 }
  };

  function pickHash(name) {
    var key = String(name || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    return HASHES[key] || null;
  }

  /* ---------------------------------- AES -------------------------------- */

  var SBOX = null;
  var INV_SBOX = null;

  (function buildSbox() {
    var hex = '637c777bf26b6fc53001672bfed7ab76ca82c97dfa5947f0add4a2af9ca472c0' +
      'b7fd9326363ff7cc34a5e5f171d8311504c723c31896059a071280e2eb27b275' +
      '09832c1a1b6e5aa0523bd6b329e32f8453d100ed20fcb15b6acbbe394a4c58cf' +
      'd0efaafb434d338545f9027f503c9fa851a3408f929d38f5bcb6da2110fff3d2' +
      'cd0c13ec5f974417c4a77e3d645d197360814fdc222a908846eeb814de5e0bdb' +
      'e0323a0a4906245cc2d3ac629195e479e7c8376d8dd54ea96c56f4ea657aae08' +
      'ba78252e1ca6b4c6e8dd741f4bbd8b8a703eb5664803f60e613557b986c11d9e' +
      'e1f8981169d98e949b1e87e9ce5528df8ca1890dbfe6426841992d0fb054bb16';
    SBOX = new Uint8Array(256);
    INV_SBOX = new Uint8Array(256);
    for (var i = 0; i < 256; i++) {
      SBOX[i] = parseInt(hex.substr(i * 2, 2), 16);
    }
    for (i = 0; i < 256; i++) INV_SBOX[SBOX[i]] = i;
  })();

  function xtime(a) {
    return ((a << 1) ^ ((a & 0x80) ? 0x1b : 0)) & 0xff;
  }

  function buildMul(c) {
    var table = new Uint8Array(256);
    for (var i = 0; i < 256; i++) {
      var x = i;
      var y = c;
      var r = 0;
      while (y) {
        if (y & 1) r ^= x;
        x = xtime(x);
        y >>= 1;
      }
      table[i] = r & 0xff;
    }
    return table;
  }

  var MUL9 = buildMul(0x09);
  var MUL11 = buildMul(0x0b);
  var MUL13 = buildMul(0x0d);
  var MUL14 = buildMul(0x0e);

  function expandKey(key) {
    var Nk = key.length >> 2;
    var Nr = Nk + 6;
    var words = 4 * (Nr + 1);
    var w = new Uint8Array(words * 4);
    w.set(key.subarray(0, Nk * 4));
    var rcon = 1;
    var told = new Uint8Array(4);
    for (var i = Nk; i < words; i++) {
      var p = (i - 1) * 4;
      told[0] = w[p]; told[1] = w[p + 1]; told[2] = w[p + 2]; told[3] = w[p + 3];
      if (i % Nk === 0) {
        var t0 = told[0];
        told[0] = SBOX[told[1]] ^ rcon;
        told[1] = SBOX[told[2]];
        told[2] = SBOX[told[3]];
        told[3] = SBOX[t0];
        rcon = xtime(rcon);
      } else if (Nk > 6 && (i % Nk) === 4) {
        told[0] = SBOX[told[0]]; told[1] = SBOX[told[1]];
        told[2] = SBOX[told[2]]; told[3] = SBOX[told[3]];
      }
      var q = (i - Nk) * 4;
      var o = i * 4;
      w[o] = w[q] ^ told[0];
      w[o + 1] = w[q + 1] ^ told[1];
      w[o + 2] = w[q + 2] ^ told[2];
      w[o + 3] = w[q + 3] ^ told[3];
    }
    return { key: w, rounds: Nr };
  }

  function decryptBlock(rk, input, inOff, out, outOff) {
    var w = rk.key;
    var rounds = rk.rounds;
    var s = new Uint8Array(16);
    var i;
    for (i = 0; i < 16; i++) s[i] = input[inOff + i];

    var roundOff = rounds * 16;
    for (i = 0; i < 16; i++) s[i] ^= w[roundOff + i];

    for (var round = rounds - 1; round >= 1; round--) {
      // InvShiftRows
      var t = new Uint8Array(16);
      t.set(s);
      for (var r = 0; r < 4; r++) {
        for (var c = 0; c < 4; c++) {
          s[c * 4 + r] = t[((c - r + 4) & 3) * 4 + r];
        }
      }
      // InvSubBytes
      for (i = 0; i < 16; i++) s[i] = INV_SBOX[s[i]];
      // AddRoundKey
      roundOff = round * 16;
      for (i = 0; i < 16; i++) s[i] ^= w[roundOff + i];
      // InvMixColumns
      for (c = 0; c < 4; c++) {
        var k = c * 4;
        var a0 = s[k], a1 = s[k + 1], a2 = s[k + 2], a3 = s[k + 3];
        s[k] = MUL14[a0] ^ MUL11[a1] ^ MUL13[a2] ^ MUL9[a3];
        s[k + 1] = MUL9[a0] ^ MUL14[a1] ^ MUL11[a2] ^ MUL13[a3];
        s[k + 2] = MUL13[a0] ^ MUL9[a1] ^ MUL14[a2] ^ MUL11[a3];
        s[k + 3] = MUL11[a0] ^ MUL13[a1] ^ MUL9[a2] ^ MUL14[a3];
      }
    }

    // vòng cuối: InvShiftRows, InvSubBytes, AddRoundKey(0)
    var last = new Uint8Array(16);
    last.set(s);
    for (r = 0; r < 4; r++) {
      for (c = 0; c < 4; c++) {
        s[c * 4 + r] = last[((c - r + 4) & 3) * 4 + r];
      }
    }
    for (i = 0; i < 16; i++) out[outOff + i] = INV_SBOX[s[i]] ^ w[i];
  }

  function aesEcbDecrypt(rk, data, onProgress) {
    var total = data.length - (data.length % 16);
    var out = new Uint8Array(total);
    var step = 16 * 4096;
    for (var i = 0; i < total; i += 16) {
      decryptBlock(rk, data, i, out, i);
      if (onProgress && (i % step) === 0) onProgress(i / total);
    }
    return out;
  }

  function aesCbcDecrypt(rk, iv, data) {
    var total = data.length - (data.length % 16);
    var out = new Uint8Array(total);
    var prev = new Uint8Array(16);
    prev.set(iv.subarray(0, 16));
    for (var i = 0; i < total; i += 16) {
      decryptBlock(rk, data, i, out, i);
      for (var j = 0; j < 16; j++) {
        out[i + j] ^= prev[j];
        prev[j] = data[i + j];
      }
    }
    return out;
  }

  /* -------------------------- Dẫn xuất khóa (Agile) ---------------------- */

  /**
   * DeriveEncryptionKey (agile) — [MS-OFFCRYPTO] §2.3.4.11.
   * H = H(salt || UTF16LE(password)); lặp H = H(LE32(i) || H); Hfinal = H(H || blockKey);
   * sau đó pad 0x36 / cắt cho đủ keyBits/8.
   */
  function deriveAgileKey(password, salt, spinCount, blockKey, keyBits, hash, onSpin) {
    var pw = utf16leBytes(password);
    var h = hash.fn(concat(salt, pw));
    var hashLen = h.length;
    var buf = new Uint8Array(4 + hashLen);
    if (spinCount > 0) {
      var chunk = Math.max(1, Math.floor(spinCount / 20));
      for (var i = 0; i < spinCount; i++) {
        writeU32LE(buf, 0, i);
        buf.set(h, 4);
        h = hash.fn(buf);
        if (onSpin && (i % chunk) === 0) onSpin(i / spinCount);
      }
    }
    var bk = blockKey instanceof Uint8Array ? blockKey : new Uint8Array(blockKey);
    var hfinal = hash.fn(concat(h, bk));
    return padTruncate(hfinal, keyBits >> 3, 0x36);
  }

  function generateIv(keySalt, blockKey, blockSize, hash) {
    var base;
    if (blockKey) {
      var bk = blockKey instanceof Uint8Array ? blockKey : new Uint8Array(blockKey);
      base = hash.fn(concat(keySalt, bk));
    } else {
      base = keySalt;
    }
    return padTruncate(base, blockSize, 0x36);
  }

  /* ------------------------------ XML tối giản --------------------------- */

  function attrsOf(tagText) {
    var out = {};
    var re = /([A-Za-z_][\w.\-]*(?::[\w.\-]+)?)\s*=\s*"([^"]*)"/g;
    var m;
    while ((m = re.exec(tagText))) {
      out[m[1].replace(/^[^:]*:/, '')] = m[2];
    }
    return out;
  }

  function findTag(xml, localName) {
    var re = new RegExp('<(?:[\\w.\\-]+:)?' + localName + '\\b[^>]*>');
    var m = re.exec(xml);
    return m ? m[0] : null;
  }

  /* ------------------------------ Giải mã Agile --------------------------- */

  function decryptAgile(info, pkg, password, onProgress) {
    var xml = utf8Decode(info.subarray(8));
    var keyDataTag = findTag(xml, 'keyData');
    var encKeyTag = findTag(xml, 'encryptedKey');
    if (!keyDataTag || !encKeyTag) throw makeError('CRYPTO_CORRUPT');

    var keyData = attrsOf(keyDataTag);
    var encKey = attrsOf(encKeyTag);

    if (String(encKey.cipherAlgorithm || 'AES').toUpperCase() !== 'AES') {
      throw makeError('CRYPTO_UNSUPPORTED');
    }
    if (String(encKey.cipherChaining || 'ChainingModeCBC').indexOf('CBC') === -1) {
      throw makeError('CRYPTO_UNSUPPORTED');
    }

    var hash = pickHash(encKey.hashAlgorithm);
    if (!hash) throw makeError('CRYPTO_UNSUPPORTED');
    var dataHash = pickHash(keyData.hashAlgorithm);
    if (!dataHash) throw makeError('CRYPTO_UNSUPPORTED');

    var salt = base64Decode(encKey.saltValue || '');
    var saltSize = parseInt(encKey.saltSize, 10) || salt.length;
    var blockSize = parseInt(encKey.blockSize, 10) || 16;
    var keyBits = parseInt(encKey.keyBits, 10) || 256;
    var hashSize = parseInt(encKey.hashSize, 10) || hash.size;
    var spinCount = parseInt(encKey.spinCount, 10) || 0;

    if (blockSize !== 16 || keyBits % 8 !== 0) throw makeError('CRYPTO_UNSUPPORTED');
    if (salt.length === 0) throw makeError('CRYPTO_CORRUPT');

    var progress = onProgress || function () {};
    var span = 0.2;
    var spinReport = function (base) {
      return function (fraction) { progress(base + fraction * span); };
    };

    var key1 = deriveAgileKey(password, salt, spinCount, BLOCK_KEY_VERIFIER_INPUT, keyBits, hash, spinReport(0));
    var iv = generateIv(salt, null, blockSize, hash);
    var verifier = aesCbcDecrypt(expandKey(key1), iv, base64Decode(encKey.encryptedVerifierHashInput || ''));

    var key2 = deriveAgileKey(password, salt, spinCount, BLOCK_KEY_VERIFIER_HASH, keyBits, hash, spinReport(span));
    var storedHash = aesCbcDecrypt(expandKey(key2), iv, base64Decode(encKey.encryptedVerifierHashValue || ''));

    var computed = hash.fn(verifier.subarray(0, saltSize));
    if (!bytesEqual(computed, storedHash, hashSize)) {
      throw makeError('CRYPTO_PASSWORD');
    }
    progress(0.4);

    var key3 = deriveAgileKey(password, salt, spinCount, BLOCK_KEY_VALUE, keyBits, hash, spinReport(span * 2));
    var decKey = aesCbcDecrypt(expandKey(key3), iv, base64Decode(encKey.encryptedKeyValue || ''));
    var dataKeyBits = parseInt(keyData.keyBits, 10) || keyBits;
    if (dataKeyBits % 8 !== 0) throw makeError('CRYPTO_UNSUPPORTED');
    var intermediate = padTruncate(decKey, dataKeyBits >> 3, 0x00);
    progress(0.6);

    var dataSalt = base64Decode(keyData.saltValue || '');
    var dataBlockSize = parseInt(keyData.blockSize, 10) || 16;
    var segKey = expandKey(intermediate);

    if (pkg.length < 8) throw makeError('CRYPTO_CORRUPT');
    var streamSize = readU64LE(pkg, 0);
    var encrypted = pkg.subarray(8);
    var out = new Uint8Array(streamSize);
    var offset = 0;
    var total = 0;
    var segIndex = 0;
    var blockKeyBuf = new Uint8Array(4);

    while (offset < encrypted.length && total < streamSize) {
      var remaining = streamSize - total;
      var encSegSize = remaining >= SEGMENT_SIZE ? SEGMENT_SIZE : remaining;
      if (encSegSize % dataBlockSize !== 0) {
        encSegSize += dataBlockSize - (encSegSize % dataBlockSize);
      }
      var available = encrypted.length - offset;
      if (encSegSize > available) encSegSize = available - (available % dataBlockSize);
      if (encSegSize <= 0) break;

      writeU32LE(blockKeyBuf, 0, segIndex);
      var segIv = generateIv(dataSalt, blockKeyBuf, dataBlockSize, dataHash);
      var segIn = encrypted.subarray(offset, offset + encSegSize);
      var segOut = aesCbcDecrypt(segKey, segIv, segIn);
      var need = Math.min(SEGMENT_SIZE, remaining, segOut.length);
      out.set(segOut.subarray(0, need), total);

      total += need;
      offset += encSegSize;
      segIndex += 1;
      if ((segIndex % 12) === 0 || total >= streamSize) {
        progress(0.6 + 0.4 * (streamSize ? total / streamSize : 1));
      }
    }

    if (total < streamSize) throw makeError('CRYPTO_CORRUPT');
    progress(1);
    return out;
  }

  /* ----------------------------- Giải mã Standard ------------------------- */

  function deriveStandardKey(password, salt, keyBits, onSpin) {
    var pw = utf16leBytes(password);
    var h = sha1(concat(salt, pw));
    var buf = new Uint8Array(24);
    for (var i = 0; i < 50000; i++) {
      writeU32LE(buf, 0, i);
      buf.set(h, 4);
      h = sha1(buf);
      if (onSpin && (i % 2500) === 0) onSpin(i / 50000);
    }
    var fin = new Uint8Array(24);
    fin.set(h, 0);
    writeU32LE(fin, 20, 0);
    var hfinal = sha1(fin);

    var ipad = new Uint8Array(64);
    var opad = new Uint8Array(64);
    for (i = 0; i < 64; i++) { ipad[i] = 0x36; opad[i] = 0x5c; }
    for (i = 0; i < 20; i++) {
      ipad[i] ^= hfinal[i];
      opad[i] ^= hfinal[i];
    }
    var x1 = sha1(ipad);
    var x2 = sha1(opad);
    var x3 = concat(x1, x2);
    return padTruncate(x3, keyBits >> 3, 0x00);
  }

  function decryptStandard(info, pkg, password, onProgress) {
    if (info.length < 12 + 72) throw makeError('CRYPTO_CORRUPT');
    var headerSize = readU32LE(info, 8);
    var headerOff = 12;
    if (headerSize < 32 || headerOff + headerSize + 72 > info.length) throw makeError('CRYPTO_CORRUPT');

    var keyBits = readU32LE(info, headerOff + 16);
    if (keyBits !== 128 && keyBits !== 192 && keyBits !== 256) throw makeError('CRYPTO_UNSUPPORTED');
    var algId = readU32LE(info, headerOff + 8);
    if (algId !== 0 && algId !== 0x660e && algId !== 0x660f && algId !== 0x6610) {
      throw makeError('CRYPTO_UNSUPPORTED');
    }

    var verifierOff = headerOff + headerSize;
    var saltSize = readU32LE(info, verifierOff);
    if (saltSize <= 0 || saltSize > 64) throw makeError('CRYPTO_CORRUPT');
    var salt = info.subarray(verifierOff + 4, verifierOff + 4 + saltSize);
    var encVerifierOff = verifierOff + 4 + saltSize;
    var encVerifier = info.subarray(encVerifierOff, encVerifierOff + 16);
    var verifierHashSize = readU32LE(info, encVerifierOff + 16) || 20;
    var encHashOff = encVerifierOff + 20;
    var encHash = info.subarray(encHashOff, encHashOff + 32);

    var progress = onProgress || function () {};
    var key = deriveStandardKey(password, salt, keyBits, function (f) { progress(f * 0.5); });
    var rk = expandKey(key);

    var verifier = aesEcbDecrypt(rk, encVerifier);
    var stored = aesEcbDecrypt(rk, encHash);
    var computed = sha1(verifier.subarray(0, 16));
    if (!bytesEqual(computed, stored, verifierHashSize)) {
      throw makeError('CRYPTO_PASSWORD');
    }
    progress(0.55);

    if (pkg.length < 8) throw makeError('CRYPTO_CORRUPT');
    var streamSize = readU64LE(pkg, 0);
    var encrypted = pkg.subarray(8);
    var decrypted = aesEcbDecrypt(rk, encrypted, function (f) { progress(0.55 + f * 0.45); });
    if (decrypted.length < streamSize) throw makeError('CRYPTO_CORRUPT');
    progress(1);
    return decrypted.subarray(0, streamSize);
  }

  function verifyPasswordFast(encryptionInfo, password) {
    var info = toBytes(encryptionInfo);
    var pw = (password == null) ? '' : String(password);
    if (info.length < 8) throw makeError('CRYPTO_CORRUPT');
    var major = readU16LE(info, 0), minor = readU16LE(info, 2);
    if (major === 4 && minor === 4) {
      var xml = utf8Decode(info.subarray(8));
      var tag = findTag(xml, 'encryptedKey');
      if (!tag) throw makeError('CRYPTO_CORRUPT');
      var a = attrsOf(tag), hash = pickHash(a.hashAlgorithm);
      if (!hash) throw makeError('CRYPTO_UNSUPPORTED');
      var salt = base64Decode(a.saltValue || ''), saltSize = parseInt(a.saltSize, 10) || salt.length;
      var keyBits = parseInt(a.keyBits, 10) || 256, spins = parseInt(a.spinCount, 10) || 0;
      if (!salt.length || !spins || saltSize <= 0) throw makeError('CRYPTO_CORRUPT');
      var iv = generateIv(salt, null, 16, hash);
      var k1 = deriveAgileKey(pw, salt, spins, BLOCK_KEY_VERIFIER_INPUT, keyBits, hash);
      var verifier = aesCbcDecrypt(expandKey(k1), iv, base64Decode(a.encryptedVerifierHashInput || ''));
      var k2 = deriveAgileKey(pw, salt, spins, BLOCK_KEY_VERIFIER_HASH, keyBits, hash);
      var stored = aesCbcDecrypt(expandKey(k2), iv, base64Decode(a.encryptedVerifierHashValue || ''));
      return bytesEqual(hash.fn(verifier.subarray(0, saltSize)), stored, parseInt(a.verifierHashSize, 10) || hash.size);
    }
    if (minor === 2 && (major === 2 || major === 3 || major === 4)) {
      if (info.length < 84) throw makeError('CRYPTO_CORRUPT');
      var hs = readU32LE(info, 8), vo = 12 + hs;
      if (hs < 32 || vo + 72 > info.length) throw makeError('CRYPTO_CORRUPT');
      var bits = readU32LE(info, 28), so = vo + 4, sz = readU32LE(info, vo);
      if (bits !== 128 && bits !== 192 && bits !== 256) throw makeError('CRYPTO_UNSUPPORTED');
      var s = info.subarray(so, so + sz), ev = info.subarray(so + sz, so + sz + 16);
      var vhs = readU32LE(info, so + sz + 16) || 20, eh = info.subarray(so + sz + 20, so + sz + 52);
      var rk = expandKey(deriveStandardKey(pw, s, bits));
      var decV = aesEcbDecrypt(rk, ev), decH = aesEcbDecrypt(rk, eh);
      return bytesEqual(sha1(decV.subarray(0, 16)), decH, vhs);
    }
    throw makeError('CRYPTO_UNSUPPORTED');
  }

  function bytesToHex(bytes) {
    var out = '';
    for (var i = 0; i < bytes.length; i++) out += (bytes[i] < 16 ? '0' : '') + bytes[i].toString(16);
    return out;
  }

  function formatOfficeHash(encryptionInfoBytes) {
    var info = toBytes(encryptionInfoBytes), major = readU16LE(info, 0), minor = readU16LE(info, 2);
    if (minor === 2 && (major === 2 || major === 3 || major === 4)) {
      var hsize = readU32LE(info, 8), off = 12 + hsize, bits = readU32LE(info, 28);
      var saltSize = readU32LE(info, off), salt = info.subarray(off + 4, off + 4 + saltSize);
      var encOff = off + 4 + saltSize, verifier = info.subarray(encOff, encOff + 16);
      var verifierHashSize = readU32LE(info, encOff + 16) || 20;
      var hash = info.subarray(encOff + 20, encOff + 52);
      return '$office$*2007*' + verifierHashSize + '*' + bits + '*' + saltSize + '*' + bytesToHex(salt) + '*' + bytesToHex(verifier) + '*' + bytesToHex(hash);
    }
    if (major === 4 && minor === 4) {
      var x = utf8Decode(info.subarray(8)), t = findTag(x, 'encryptedKey'), kd = findTag(x, 'keyData');
      if (!t || !kd) throw makeError('CRYPTO_CORRUPT');
      var a = attrsOf(t), salt = base64Decode(a.saltValue || '');
      var saltSize = parseInt(a.saltSize, 10) || salt.length;
      var ev = base64Decode(a.encryptedVerifierHashInput || ''), eh = base64Decode(a.encryptedVerifierHashValue || '').subarray(0, 32);
      var passwordKeyBits = parseInt(a.keyBits, 10) || 0;
      var passwordHash = String(a.hashAlgorithm || '').toUpperCase();
      var version = passwordHash === 'SHA1' && passwordKeyBits === 128 ? '2010' :
        (passwordHash === 'SHA512' && passwordKeyBits === 256 ? '2013' : '');
      if (!version) throw makeError('CRYPTO_UNSUPPORTED');
      return '$office$*' + version + '*' + (parseInt(a.spinCount, 10) || 0) + '*' + (parseInt(a.keyBits, 10) || 256) + '*' + saltSize + '*' + bytesToHex(salt) + '*' + bytesToHex(ev) + '*' + bytesToHex(eh);
    }
    throw makeError('CRYPTO_UNSUPPORTED');
  }

  /* --------------------------------- API --------------------------------- */

  function describeEncryption(infoBytes) {
    var bytes;
    try {
      bytes = toBytes(infoBytes);
    } catch (err) {
      return { type: 'unknown', supported: false };
    }
    if (bytes.length < 8) return { type: 'unknown', supported: false };
    var vMajor = readU16LE(bytes, 0);
    var vMinor = readU16LE(bytes, 2);
    if (vMajor === 4 && vMinor === 4) return { type: 'agile', supported: true };
    if (vMinor === 2 && (vMajor === 2 || vMajor === 3 || vMajor === 4)) {
      return { type: 'standard', supported: true };
    }
    if (vMinor === 3) return { type: 'extensible', supported: false };
    return { type: 'unknown', supported: false };
  }

  /**
   * Giải mã mật khẩu mở file. Chạy đồng bộ (gọi trong Web Worker).
   * Trả về Uint8Array (nội dung OOXML/ZIP đã giải mã) hoặc ném lỗi có .code:
   *   CRYPTO_PASSWORD | CRYPTO_UNSUPPORTED | CRYPTO_CORRUPT.
   */
  function decrypt(encryptionInfo, encryptedPackage, password, onProgress) {
    var info = toBytes(encryptionInfo);
    var pkg = toBytes(encryptedPackage);
    var pw = (password == null) ? '' : String(password);
    if (info.length < 8) throw makeError('CRYPTO_CORRUPT');
    if (onProgress) onProgress(0);

    var vMajor = readU16LE(info, 0);
    var vMinor = readU16LE(info, 2);
    if (vMajor === 4 && vMinor === 4) return decryptAgile(info, pkg, pw, onProgress);
    if (vMinor === 2 && (vMajor === 2 || vMajor === 3 || vMajor === 4)) {
      return decryptStandard(info, pkg, pw, onProgress);
    }
    throw makeError('CRYPTO_UNSUPPORTED');
  }

  return {
    decrypt: decrypt,
    verifyPasswordFast: verifyPasswordFast,
    formatOfficeHash: formatOfficeHash,
    describeEncryption: describeEncryption,
    segSize: SEGMENT_SIZE
  };
});
