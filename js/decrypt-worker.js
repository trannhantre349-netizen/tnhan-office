/*!
 * decrypt-worker.js — Web Worker giải mã mật khẩu mở file Office.
 * Nạp lõi office-crypto.js và chạy vòng lặp hash/AES nặng ngoài luồng UI.
 * Không log mật khẩu ra bất kỳ đâu.
 */
'use strict';

importScripts('./office-crypto.js');

var lastProgress = -1;

self.onmessage = function (event) {
  var data = event.data || {};
  var password = data.password;
  var info = data.encryptionInfo;
  var pkg = data.encryptedPackage;

  try {
    var out = self.OfficeCrypto.decrypt(info, pkg, password, function (value) {
      var pct = Math.round(value * 100);
      if (pct !== lastProgress) {
        lastProgress = pct;
        self.postMessage({ type: 'progress', value: pct });
      }
    });

    var buf = out.buffer.slice(out.byteOffset, out.byteOffset + out.byteLength);
    self.postMessage({ type: 'done', buffer: buf }, [buf]);
  } catch (err) {
    var code = (err && err.code) ? err.code : 'CRYPTO_CORRUPT';
    self.postMessage({ type: 'error', code: code });
  }
};
