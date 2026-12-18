'use strict';
importScripts('./office-crypto.js');
self.onmessage = function (event) {
  var data = event.data || {}, info = new Uint8Array(data.encryptionInfo), batch = data.batch || [];
  var tested = 0, reported = 0, last = '';
  for (var i = 0; i < batch.length; i++) {
    last = batch[i];
    try {
      if (self.OfficeCrypto.verifyPasswordFast(info, last)) {
        self.postMessage({ type: 'found', password: last, tested: tested + 1, lastCandidate: last });
        return;
      }
    } catch (err) {
      if (!err || err.code !== 'CRYPTO_PASSWORD') throw err;
    }
    tested++;
    if ((tested % 8) === 0) {
      self.postMessage({ type: 'progress', tested: tested - reported, lastCandidate: last });
      reported = tested;
    }
  }
  self.postMessage({ type: 'done', tested: tested - reported, lastCandidate: last });
};
