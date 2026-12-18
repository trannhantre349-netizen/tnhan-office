/*!
 * office-optimize.js — xóa metadata & nén ảnh nhúng cho tài liệu OOXML.
 *
 * Thuần JS, không phụ thuộc giao diện. Cần JSZip (lấy từ biến toàn cục hoặc configure()).
 * Mọi thao tác chạy trong RAM; không gửi dữ liệu đi đâu, không ghi ra đĩa.
 *
 * Nguyên tắc an toàn:
 *  - Không dùng XMLSerializer, chỉ cắt thẻ con tùy chọn trên chuỗi XML gốc rồi kiểm tra DOMParser.
 *  - Không xóa file docProps/*.xml khỏi ZIP để tránh liên kết treo ở _rels/.rels và [Content_Types].xml.
 *  - Nén ảnh mặc định giữ nguyên đường dẫn & định dạng gốc để không phá .rels.
 */
(function (root, factory) {
  'use strict';
  var api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.OfficeOptimize = api;
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var ZIP_LIB = null;

  var MEDIA_RE = /^[^/]+\/media\//i;
  var COMPRESSIBLE = { jpg: true, jpeg: true, png: true };

  var GROUP_LABEL = {
    author: 'Tác giả & người sửa',
    desc: 'Thông tin mô tả',
    time: 'Thời gian & phiên bản'
  };

  /* Các trường tùy chọn trong docProps/core.xml. */
  var CORE_FIELDS = [
    { key: 'creator', label: 'Tác giả (dc:creator)', group: 'author' },
    { key: 'lastModifiedBy', label: 'Người sửa gần nhất (cp:lastModifiedBy)', group: 'author' },
    { key: 'title', label: 'Tiêu đề (dc:title)', group: 'desc' },
    { key: 'subject', label: 'Chủ đề (dc:subject)', group: 'desc' },
    { key: 'description', label: 'Mô tả (dc:description)', group: 'desc' },
    { key: 'keywords', label: 'Từ khóa (cp:keywords)', group: 'desc' },
    { key: 'category', label: 'Danh mục (cp:category)', group: 'desc' },
    { key: 'contentStatus', label: 'Trạng thái (cp:contentStatus)', group: 'desc' },
    { key: 'created', label: 'Ngày tạo (dcterms:created)', group: 'time' },
    { key: 'modified', label: 'Ngày sửa cuối (dcterms:modified)', group: 'time' },
    { key: 'lastPrinted', label: 'Lần in cuối (cp:lastPrinted)', group: 'time' },
    { key: 'revision', label: 'Số phiên bản sửa (cp:revision)', group: 'time' }
  ];

  /* Các thẻ định danh tùy chọn trong docProps/app.xml. */
  var APP_FIELDS = [
    { key: 'Company', label: 'Công ty (Company)' },
    { key: 'Manager', label: 'Quản lý (Manager)' },
    { key: 'HyperlinkBase', label: 'Liên kết cơ sở (HyperlinkBase)' },
    { key: 'Template', label: 'Mẫu (Template)' }
  ];

  function makeError(code, message) {
    var err = new Error(message || code);
    err.code = code;
    return err;
  }

  function configure(options) {
    if (options && options.JSZip) ZIP_LIB = options.JSZip;
    return ZIP_LIB;
  }

  function getZip() {
    if (ZIP_LIB) return ZIP_LIB;
    if (typeof JSZip !== 'undefined') { ZIP_LIB = JSZip; return ZIP_LIB; }
    throw makeError('NO_ZIP_LIB', 'Thiếu thư viện JSZip để đọc file nén.');
  }

  function loadZip(arrayBuffer) {
    var Zip = getZip();
    return Zip.loadAsync(arrayBuffer).catch(function () {
      throw makeError('INVALID', 'Không đọc được file nén bên trong tài liệu.');
    });
  }

  function extensionOf(path) {
    var name = String(path || '').split('/').pop();
    var dot = name.lastIndexOf('.');
    return dot > 0 ? name.slice(dot + 1).toLowerCase() : '';
  }

  function round1(value) {
    return Math.round(value * 10) / 10;
  }

  function escapeRegExp(str) {
    return String(str).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  function findEntry(zip, path) {
    var exact = zip.file(path);
    if (exact) return exact;
    var lower = path.toLowerCase();
    var names = Object.keys(zip.files);
    for (var i = 0; i < names.length; i++) {
      if (names[i].toLowerCase() === lower) return zip.files[names[i]];
    }
    return null;
  }

  function kindOf(names) {
    var seen = { word: false, excel: false, powerpoint: false };
    names.forEach(function (p) {
      var lower = String(p).toLowerCase();
      if (/^word\//.test(lower)) seen.word = true;
      else if (/^xl\//.test(lower)) seen.excel = true;
      else if (/^ppt\//.test(lower)) seen.powerpoint = true;
    });
    if (seen.word) return 'word';
    if (seen.excel) return 'excel';
    if (seen.powerpoint) return 'powerpoint';
    return 'unknown';
  }

  /* ------------------------------ XML nhỏ gọn --------------------------- */

  /* Mẫu tên thẻ: cho phép tiền tố namespace tùy ý (dc:, cp:, dcterms:, ...). */
  function namePattern(localName) {
    return '(?:[A-Za-z_][\\w.-]*:)?' + escapeRegExp(localName);
  }

  function stripTags(text) {
    return String(text).replace(/<[^>]*>/g, '');
  }

  function elementInfo(xml, localName) {
    var n = namePattern(localName);
    var paired = new RegExp('<' + n + '\\b[^>]*>([\\s\\S]*?)<\\/' + n + '\\s*>');
    var found = paired.exec(xml);
    if (found) return { present: true, value: stripTags(found[1]).trim() };
    var selfRe = new RegExp('<' + n + '\\b[^>]*\\/>');
    if (selfRe.test(xml)) return { present: true, value: '' };
    return { present: false, value: '' };
  }

  /* Cắt hẳn thẻ con tùy chọn: cả dạng <tag .../> lẫn <tag ...>...</tag>. */
  function removeElement(xml, localName) {
    var n = namePattern(localName);
    var re = new RegExp(
      '<' + n + '\\b[^>]*\\/>' +
      '|<' + n + '\\b[^>]*>[\\s\\S]*?<\\/' + n + '\\s*>',
      'g'
    );
    return xml.replace(re, '');
  }

  function removeElements(xml, keys) {
    var out = xml;
    for (var i = 0; i < keys.length; i++) out = removeElement(out, keys[i]);
    return out;
  }

  function countCustomProperties(xml) {
    var found = xml.match(/<property[\s/>]/g);
    return found ? found.length : 0;
  }

  function isWellFormedXml(xml) {
    if (typeof DOMParser === 'undefined') return xml.indexOf('<parsererror') === -1;
    try {
      var doc = new DOMParser().parseFromString(xml, 'application/xml');
      var errors = doc.getElementsByTagName('parsererror');
      if (errors && errors.length) return false;
      var root = doc.documentElement;
      if (!root || /parsererror/i.test(root.nodeName)) return false;
      return true;
    } catch (err) {
      return false;
    }
  }

  function generateZipBlob(zip) {
    return zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
      platform: 'DOS'
    });
  }

  /* ------------------------------ A. Metadata --------------------------- */

  async function inspectMetadata(arrayBuffer) {
    var zip = await loadZip(arrayBuffer);
    var names = Object.keys(zip.files).filter(function (p) { return !zip.files[p].dir; });

    var coreEntry = findEntry(zip, 'docProps/core.xml');
    var appEntry = findEntry(zip, 'docProps/app.xml');
    var customEntry = findEntry(zip, 'docProps/custom.xml');

    var coreXml = coreEntry ? await coreEntry.async('string') : '';
    var appXml = appEntry ? await appEntry.async('string') : '';
    var customXml = customEntry ? await customEntry.async('string') : '';

    var core = CORE_FIELDS.map(function (field) {
      var info = coreXml ? elementInfo(coreXml, field.key) : { present: false, value: '' };
      return {
        key: field.key,
        label: field.label,
        group: field.group,
        groupLabel: GROUP_LABEL[field.group],
        present: info.present,
        value: info.value
      };
    });

    var app = APP_FIELDS.map(function (field) {
      var info = appXml ? elementInfo(appXml, field.key) : { present: false, value: '' };
      return {
        key: field.key,
        label: field.label,
        present: info.present,
        value: info.value
      };
    });

    var customCount = customXml ? countCustomProperties(customXml) : 0;
    var presentCount = core.filter(function (f) { return f.present; }).length +
      app.filter(function (f) { return f.present; }).length +
      (customCount > 0 ? 1 : 0);

    return {
      kind: kindOf(names),
      hasCore: !!coreEntry,
      hasApp: !!appEntry,
      hasCustom: !!customEntry,
      core: core,
      app: app,
      custom: { present: !!customEntry, count: customCount },
      totalPresent: presentCount
    };
  }

  async function cleanMetadata(arrayBuffer, options) {
    var opts = options || {};
    var coreKeys = opts.core || [];
    var appKeys = opts.app || [];
    var wantCustom = !!opts.custom;

    var zip = await loadZip(arrayBuffer);
    var removed = [];

    var coreEntry = findEntry(zip, 'docProps/core.xml');
    if (coreEntry && coreKeys.length) {
      var coreXml = await coreEntry.async('string');
      var coreNext = removeElements(coreXml, coreKeys);
      if (coreNext !== coreXml && isWellFormedXml(coreNext)) {
        zip.file(coreEntry.name, coreNext);
        removed.push('core');
      }
    }

    var appEntry = findEntry(zip, 'docProps/app.xml');
    if (appEntry && appKeys.length) {
      var appXml = await appEntry.async('string');
      var appNext = removeElements(appXml, appKeys);
      if (appNext !== appXml && isWellFormedXml(appNext)) {
        zip.file(appEntry.name, appNext);
        removed.push('app');
      }
    }

    var customEntry = findEntry(zip, 'docProps/custom.xml');
    if (customEntry && wantCustom) {
      var customXml = await customEntry.async('string');
      var customNext = customXml.replace(/(<Properties\b[^>]*>)[\s\S]*?(<\/Properties\s*>)/, '$1$2');
      if (customNext !== customXml && isWellFormedXml(customNext)) {
        zip.file(customEntry.name, customNext);
        removed.push('custom');
      }
    }

    if (!removed.length) return { changed: false, removed: [] };

    var blob = await generateZipBlob(zip);
    return { changed: true, removed: removed, blob: blob };
  }

  /* ------------------------- B. Nén ảnh nhúng --------------------------- */

  function normalizeOptions(options) {
    var o = options || {};
    var maxDim = (typeof o.maxDim === 'number' && isFinite(o.maxDim)) ? o.maxDim : 0;
    if (maxDim < 0) maxDim = 0;
    var quality = (typeof o.quality === 'number' && o.quality > 0 && o.quality <= 1) ? o.quality : 0.75;
    return {
      maxDim: Math.round(maxDim),
      quality: quality,
      convertPngToJpeg: !!o.convertPngToJpeg
    };
  }

  function decodeImage(blob) {
    return new Promise(function (resolve, reject) {
      if (typeof createImageBitmap === 'function') {
        createImageBitmap(blob).then(function (bitmap) {
          resolve({
            source: bitmap,
            width: bitmap.width,
            height: bitmap.height,
            release: function () { try { bitmap.close(); } catch (err) { /* bỏ qua */ } }
          });
        }).catch(function () {
          reject(makeError('IMAGE_DECODE', 'Không giải mã được ảnh.'));
        });
        return;
      }

      var url = URL.createObjectURL(blob);
      var img = new Image();
      img.onload = function () {
        resolve({
          source: img,
          width: img.naturalWidth || img.width,
          height: img.naturalHeight || img.height,
          release: function () { try { URL.revokeObjectURL(url); } catch (err) { /* bỏ qua */ } }
        });
      };
      img.onerror = function () {
        try { URL.revokeObjectURL(url); } catch (err) { /* bỏ qua */ }
        reject(makeError('IMAGE_DECODE', 'Không giải mã được ảnh.'));
      };
      img.src = url;
    });
  }

  function drawToCanvas(source, width, height, maxDim) {
    var w = width;
    var h = height;
    if (maxDim > 0 && (w > maxDim || h > maxDim)) {
      var scale = maxDim / Math.max(w, h);
      w = Math.max(1, Math.round(w * scale));
      h = Math.max(1, Math.round(h * scale));
    }
    var canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    var ctx = canvas.getContext('2d');
    ctx.drawImage(source, 0, 0, w, h);
    return canvas;
  }

  function canvasHasAlpha(canvas) {
    var ctx = canvas.getContext('2d');
    var data = ctx.getImageData(0, 0, canvas.width, canvas.height).data;
    for (var i = 3; i < data.length; i += 4) {
      if (data[i] < 255) return true;
    }
    return false;
  }

  function encodeCanvas(canvas, type, quality) {
    return new Promise(function (resolve, reject) {
      try {
        canvas.toBlob(function (blob) {
          if (!blob) { reject(makeError('ENCODE_FAILED', 'Không mã hoá được ảnh.')); return; }
          resolve(blob);
        }, type, quality);
      } catch (err) {
        reject(makeError('ENCODE_FAILED', 'Không mã hoá được ảnh.'));
      }
    });
  }

  async function processImage(blob, ext, opts) {
    var decoded = await decodeImage(blob);
    var canvas = null;
    try {
      canvas = drawToCanvas(decoded.source, decoded.width, decoded.height, opts.maxDim);
      var isJpeg = (ext === 'jpg' || ext === 'jpeg');
      if (isJpeg) {
        var jpegOnly = await encodeCanvas(canvas, 'image/jpeg', opts.quality);
        return { format: 'jpeg', blob: jpegOnly, jpeg: jpegOnly, hasAlpha: false };
      }

      var pngBlob = await encodeCanvas(canvas, 'image/png', undefined);
      var hasAlpha = false;
      var jpegAlt = null;
      if (opts.convertPngToJpeg) {
        hasAlpha = canvasHasAlpha(canvas);
        if (!hasAlpha) jpegAlt = await encodeCanvas(canvas, 'image/jpeg', opts.quality);
      }
      return { format: 'png', blob: pngBlob, jpeg: jpegAlt, hasAlpha: hasAlpha };
    } finally {
      if (canvas) {
        canvas.width = 0;
        canvas.height = 0;
      }
      decoded.release();
    }
  }

  function replaceTargetInRels(content, oldName, newName) {
    var re = new RegExp('(Target\\s*=\\s*")([^"]*\\/)?' + escapeRegExp(oldName) + '(")', 'g');
    return content.replace(re, function (match, p1, p2, p3) {
      return p1 + (p2 || '') + newName + p3;
    });
  }

  function countTargetInRels(content, oldName) {
    var re = new RegExp('Target\\s*=\\s*"(?:[^"]*\\/)?' + escapeRegExp(oldName) + '"', 'g');
    var found = content.match(re);
    return found ? found.length : 0;
  }

  /* Chèn <Default Extension="jpg" .../> nếu chưa có (không phân biệt hoa thường). */
  function ensureJpgContentType(xml) {
    if (/Extension\s*=\s*"jpg"/i.test(xml)) return { xml: xml, changed: false, ok: true };
    var idx = xml.lastIndexOf('</Types>');
    if (idx === -1) return { xml: xml, changed: false, ok: false };
    var insert = '<Default Extension="jpg" ContentType="image/jpeg"/>';
    return { xml: xml.slice(0, idx) + insert + xml.slice(idx), changed: true, ok: true };
  }

  async function compressOfficeMedia(arrayBuffer, options, onProgress, signal) {
    var opts = normalizeOptions(options);
    var zip = await loadZip(arrayBuffer);
    var names = Object.keys(zip.files);

    var mediaPaths = names.filter(function (p) {
      return !zip.files[p].dir && MEDIA_RE.test(p);
    });
    mediaPaths.sort();

    var usedPaths = {};
    names.forEach(function (p) { if (!zip.files[p].dir) usedPaths[p.toLowerCase()] = true; });

    var results = [];
    var replacements = {};
    var conversions = [];
    var total = mediaPaths.length;

    for (var i = 0; i < total; i++) {
      if (signal && signal.aborted) throw makeError('ABORTED', 'Đã hủy.');

      var path = mediaPaths[i];
      var fileName = path.split('/').pop();
      if (typeof onProgress === 'function') {
        onProgress({ index: i + 1, total: total, name: fileName });
      }

      var entry = { path: path, name: fileName };
      try {
        var ext = extensionOf(path);
        var original = await zip.files[path].async('blob');
        entry.oldSize = original.size;

        if (!COMPRESSIBLE[ext]) {
          entry.newSize = entry.oldSize;
          entry.saved = 0;
          entry.action = 'skipped';
          entry.label = 'Bỏ qua (định dạng)';
          results.push(entry);
          continue;
        }

        var outcome = await processImage(original, ext, opts);
        var pct = function (newSize) {
          return round1((entry.oldSize - newSize) / entry.oldSize * 100);
        };

        if (ext === 'jpg' || ext === 'jpeg') {
          if (outcome.blob.size < entry.oldSize) {
            entry.newSize = outcome.blob.size;
            entry.saved = entry.oldSize - outcome.blob.size;
            entry.action = 'reduced';
            entry.label = 'Giảm ' + pct(entry.newSize) + '%';
            replacements[path] = outcome.blob;
          } else {
            entry.newSize = entry.oldSize;
            entry.saved = 0;
            entry.action = 'kept';
            entry.label = 'Giữ nguyên (không nhỏ hơn)';
          }
          results.push(entry);
          continue;
        }

        /* Ảnh PNG. */
        var pngSize = outcome.blob.size;
        var newPath = path.slice(0, -4) + '.jpg';
        var canConvert = opts.convertPngToJpeg && outcome.jpeg && !outcome.hasAlpha &&
          outcome.jpeg.size < entry.oldSize && outcome.jpeg.size < pngSize &&
          !usedPaths[newPath.toLowerCase()];

        if (canConvert) {
          usedPaths[newPath.toLowerCase()] = true;
          var conv = {
            oldPath: path,
            newPath: newPath,
            oldName: fileName,
            newName: newPath.split('/').pop(),
            blob: outcome.jpeg,
            entry: entry
          };
          conversions.push(conv);
          entry.newSize = outcome.jpeg.size;
          entry.saved = entry.oldSize - outcome.jpeg.size;
          entry.action = 'converted';
          entry.label = 'Chuyển sang JPEG · giảm ' + pct(entry.newSize) + '%';
          entry.newName = conv.newName;
        } else if (pngSize < entry.oldSize) {
          entry.newSize = pngSize;
          entry.saved = entry.oldSize - pngSize;
          entry.action = 'reduced';
          entry.label = 'Giảm ' + pct(entry.newSize) + '%';
          replacements[path] = outcome.blob;
        } else {
          entry.newSize = entry.oldSize;
          entry.saved = 0;
          entry.action = 'kept';
          entry.label = 'Giữ nguyên (không nhỏ hơn)';
        }
        results.push(entry);
      } catch (err) {
        if (err && err.code === 'ABORTED') throw err;
        entry.newSize = entry.oldSize;
        entry.saved = 0;
        entry.action = 'error';
        entry.label = 'Lỗi đọc ảnh — giữ nguyên';
        results.push(entry);
      }
    }

    /* Cập nhật .rels & [Content_Types].xml nếu có ảnh chuyển sang .jpg. */
    var applied = [];
    var reverted = [];

    if (conversions.length) {
      var relsPaths = names.filter(function (p) {
        return !zip.files[p].dir && /\.rels$/i.test(p);
      });
      var contentTypesPath = null;
      for (var c = 0; c < names.length; c++) {
        if (!zip.files[names[c]].dir && names[c].toLowerCase() === '[content_types].xml') {
          contentTypesPath = names[c];
          break;
        }
      }

      var relsCache = {};
      for (var r = 0; r < relsPaths.length; r++) {
        relsCache[relsPaths[r]] = await zip.files[relsPaths[r]].async('string');
      }

      conversions.forEach(function (conv) {
        var found = 0;
        for (var k = 0; k < relsPaths.length; k++) {
          found += countTargetInRels(relsCache[relsPaths[k]], conv.oldName);
        }
        conv.found = found;
      });

      var toApply = conversions.filter(function (conv) { return conv.found > 0; });
      var notFound = conversions.filter(function (conv) { return conv.found === 0; });

      var relsOk = true;
      var relsNext = {};
      if (toApply.length) {
        for (var rp = 0; rp < relsPaths.length; rp++) {
          var content = relsCache[relsPaths[rp]];
          var nextContent = content;
          toApply.forEach(function (conv) {
            nextContent = replaceTargetInRels(nextContent, conv.oldName, conv.newName);
          });
          if (nextContent !== content && !isWellFormedXml(nextContent)) { relsOk = false; break; }
          relsNext[relsPaths[rp]] = nextContent;
        }
      }

      var ctOk = false;
      var ctNext = null;
      if (relsOk && toApply.length && contentTypesPath) {
        var ctXml = await zip.files[contentTypesPath].async('string');
        var ct = ensureJpgContentType(ctXml);
        if (!ct.changed) ctOk = true;
        else if (ct.ok !== false && isWellFormedXml(ct.xml)) { ctOk = true; ctNext = ct.xml; }
      }

      if (toApply.length && relsOk && ctOk) {
        for (var rp2 = 0; rp2 < relsPaths.length; rp2++) {
          if (relsNext[relsPaths[rp2]] !== relsCache[relsPaths[rp2]]) {
            zip.file(relsPaths[rp2], relsNext[relsPaths[rp2]]);
          }
        }
        if (ctNext) zip.file(contentTypesPath, ctNext);
        applied = toApply;
        reverted = notFound;
      } else {
        reverted = conversions.slice();
        applied = [];
      }
    }

    /* Ghi thay đổi ảnh vào ZIP. */
    Object.keys(replacements).forEach(function (p) { zip.file(p, replacements[p]); });
    applied.forEach(function (conv) {
      zip.file(conv.newPath, conv.blob);
      zip.remove(conv.oldPath);
    });
    reverted.forEach(function (conv) {
      var e = conv.entry;
      if (e) {
        e.newSize = e.oldSize;
        e.saved = 0;
        e.action = 'kept';
        e.label = 'Giữ nguyên (không cập nhật được liên kết)';
        e.newName = '';
      }
    });

    var totalOld = 0;
    var totalNew = 0;
    results.forEach(function (item) {
      totalOld += item.oldSize || 0;
      totalNew += (typeof item.newSize === 'number' ? item.newSize : (item.oldSize || 0));
    });

    var savedTotal = totalOld - totalNew;
    if (savedTotal <= 0) {
      return {
        changed: false,
        results: results,
        totalOld: totalOld,
        totalNew: totalOld,
        savedTotal: 0,
        mediaCount: results.length
      };
    }

    var outBlob = await generateZipBlob(zip);
    return {
      changed: true,
      blob: outBlob,
      results: results,
      totalOld: totalOld,
      totalNew: totalNew,
      savedTotal: savedTotal,
      mediaCount: results.length
    };
  }

  return {
    configure: configure,
    inspectMetadata: inspectMetadata,
    cleanMetadata: cleanMetadata,
    compressOfficeMedia: compressOfficeMedia,
    CORE_FIELDS: CORE_FIELDS,
    APP_FIELDS: APP_FIELDS
  };
});
