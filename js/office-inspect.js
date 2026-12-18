/*!
 * office-inspect.js — soi dung lượng & trích xuất ảnh cho tài liệu OOXML.
 *
 * Thuần JS, không phụ thuộc DOM. Cần JSZip (lấy từ biến toàn cục hoặc configure()).
 * Mọi thao tác đọc dữ liệu ngay trong RAM; không gửi đi đâu, không ghi ra đĩa.
 */
(function (root, factory) {
  'use strict';
  var api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.OfficeInspect = api;
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var ZIP_LIB = null;

  /* Chỉ xem trước các định dạng ảnh an toàn. svg/emf/wmf/tif vẫn tải được nhưng không render. */
  var PREVIEW_EXT = { png: true, jpg: true, jpeg: true, gif: true, webp: true, bmp: true };

  var MEDIA_RE = /^[^/]+\/media\//i;

  var GROUPS = [
    { key: 'macro', label: 'Macro (VBA)' },
    { key: 'media', label: 'Ảnh & media' },
    { key: 'content', label: 'Sheet / Slide / Tài liệu' },
    { key: 'shared', label: 'Chuỗi dùng chung & kiểu dáng' },
    { key: 'meta', label: 'Dữ liệu phụ & metadata' },
    { key: 'other', label: 'Khác' }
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

  /* ------------------------- Phân nhóm thành phần ----------------------- */

  function groupOf(path) {
    var p = path.toLowerCase();
    if (/(^|\/)vbaproject\.bin$/.test(p)) return 'macro';
    if (MEDIA_RE.test(p)) return 'media';
    if (/^xl\/(worksheets|chartsheets)\//.test(p)) return 'content';
    if (/^ppt\/slides\//.test(p)) return 'content';
    if (/^word\/document\.xml$/.test(p)) return 'content';
    if (/(^|\/)sharedstrings\.xml$/.test(p)) return 'shared';
    if (/(^|\/)styles\.xml$/.test(p)) return 'shared';
    if (/^[^/]+\/theme\//.test(p)) return 'shared';
    if (/(^|\/)customxml\//.test(p)) return 'meta';
    if (/^docprops\//.test(p)) return 'meta';
    if (/(^|\/)embeddings\//.test(p)) return 'meta';
    if (/(^|\/)comments/.test(p)) return 'meta';
    return 'other';
  }

  function kindOf(entries) {
    var seen = { word: false, excel: false, powerpoint: false };
    entries.forEach(function (entry) {
      var p = entry.path.toLowerCase();
      if (/^word\//.test(p)) seen.word = true;
      else if (/^xl\//.test(p)) seen.excel = true;
      else if (/^ppt\//.test(p)) seen.powerpoint = true;
    });
    if (seen.word) return 'word';
    if (seen.excel) return 'excel';
    if (seen.powerpoint) return 'powerpoint';
    return 'unknown';
  }

  /* --------------------------- Tiện ích ZIP ----------------------------- */

  function entrySizes(file) {
    var data = file && file._data;
    if (!data) return { uncompressed: null, compressed: null };
    var uncompressed = (typeof data.uncompressedSize === 'number') ? data.uncompressedSize : null;
    var compressed = (typeof data.compressedSize === 'number') ? data.compressedSize : null;
    return { uncompressed: uncompressed, compressed: compressed };
  }

  async function collectEntries(zip) {
    var names = Object.keys(zip.files);
    var entries = [];
    for (var i = 0; i < names.length; i++) {
      var file = zip.files[names[i]];
      if (file.dir) continue;
      var sizes = entrySizes(file);
      var uncompressed = sizes.uncompressed;
      if (uncompressed === null) {
        var bytes = await file.async('uint8array');
        uncompressed = bytes.length;
      }
      entries.push({
        path: names[i],
        uncompressed: uncompressed,
        compressed: (sizes.compressed === null ? uncompressed : sizes.compressed)
      });
    }
    return { names: names, entries: entries };
  }

  /* ---------------------------- Gợi ý xử lý ----------------------------- */

  function buildSuggestions(info) {
    var out = [];
    if (info.mediaPercent >= 50) {
      out.push('Ảnh & media chiếm ' + info.mediaPercent + '% dung lượng — có thể nén hoặc trích bớt ảnh ở tab "Trích xuất ảnh" để giảm kích thước file.');
    }
    if (info.hasMacro) {
      out.push('File chứa macro (vbaProject.bin) — công cụ giữ nguyên macro, chỉ mở file từ nguồn bạn tin cậy.');
    }
    if (info.customPercent >= 20) {
      out.push('Phần customXml chiếm ' + info.customPercent + '% — thường do dữ liệu mở rộng hoặc đối tượng nhúng; nên rà lại nguồn gốc file.');
    }
    if (info.stylesPercent >= 12) {
      out.push('styles.xml chiếm ' + info.stylesPercent + '% — có thể do quá nhiều kiểu dáng dùng một lần, nên dọn lại định dạng.');
    }
    if (info.fileCount === 0) {
      out.push('Không có entry nào để phân tích.');
    } else if (!out.length) {
      out.push('Cấu trúc file cân đối, chưa thấy thành phần bất thường.');
    }
    return out;
  }

  /* --------------------------- Soi dung lượng --------------------------- */

  async function inspectOffice(arrayBuffer) {
    var zip = await loadZip(arrayBuffer);
    var collected = await collectEntries(zip);
    var entries = collected.entries;

    var totalUncompressed = 0;
    var totalCompressed = 0;
    var groupMap = {};
    var hasMacro = false;
    var largestCustom = 0;
    var stylesSize = 0;

    entries.forEach(function (entry) {
      totalUncompressed += entry.uncompressed;
      totalCompressed += entry.compressed;

      var key = groupOf(entry.path);
      if (!groupMap[key]) groupMap[key] = { size: 0, count: 0 };
      groupMap[key].size += entry.uncompressed;
      groupMap[key].count += 1;
      if (key === 'macro') hasMacro = true;

      var lower = entry.path.toLowerCase();
      if (/(^|\/)customxml\//.test(lower) && entry.uncompressed > largestCustom) {
        largestCustom = entry.uncompressed;
      }
      if (/(^|\/)styles\.xml$/.test(lower) && entry.uncompressed > stylesSize) {
        stylesSize = entry.uncompressed;
      }
    });

    var percentOf = function (size) {
      return totalUncompressed ? round1(size / totalUncompressed * 100) : 0;
    };

    var groups = [];
    GROUPS.forEach(function (group) {
      var data = groupMap[group.key];
      if (!data) return;
      groups.push({
        key: group.key,
        label: group.label,
        count: data.count,
        size: data.size,
        percent: percentOf(data.size)
      });
    });

    var top = entries.slice()
      .sort(function (a, b) { return b.uncompressed - a.uncompressed; })
      .slice(0, 15)
      .map(function (entry) {
        return {
          path: entry.path,
          uncompressed: entry.uncompressed,
          compressed: entry.compressed,
          percent: percentOf(entry.uncompressed)
        };
      });

    var suggestions = buildSuggestions({
      fileCount: entries.length,
      hasMacro: hasMacro,
      mediaPercent: groupMap.media ? percentOf(groupMap.media.size) : 0,
      customPercent: percentOf(largestCustom),
      stylesPercent: percentOf(stylesSize)
    });

    return {
      kind: kindOf(entries),
      entryCount: collected.names.length,
      fileCount: entries.length,
      totalUncompressed: totalUncompressed,
      totalCompressed: totalCompressed,
      ratioPct: totalUncompressed ? round1(totalCompressed / totalUncompressed * 100) : 100,
      groups: groups,
      top: top,
      hasMacro: hasMacro,
      suggestions: suggestions
    };
  }

  /* ---------------------------- Trích xuất ảnh -------------------------- */

  async function listMedia(arrayBuffer) {
    var zip = await loadZip(arrayBuffer);
    var names = Object.keys(zip.files);
    var items = [];
    for (var i = 0; i < names.length; i++) {
      var path = names[i];
      var file = zip.files[path];
      if (file.dir) continue;
      if (!MEDIA_RE.test(path)) continue;
      var blob = await file.async('blob');
      var ext = extensionOf(path);
      items.push({
        name: path.split('/').pop(),
        path: path,
        ext: ext,
        size: blob.size,
        previewable: !!PREVIEW_EXT[ext],
        blob: blob
      });
    }
    items.sort(function (a, b) {
      if (a.path < b.path) return -1;
      if (a.path > b.path) return 1;
      return 0;
    });
    return { items: items };
  }

  function dedupeName(name, used) {
    var out = name;
    var dot = name.lastIndexOf('.');
    var stem = dot > 0 ? name.slice(0, dot) : name;
    var ext = dot > 0 ? name.slice(dot) : '';
    var n = 2;
    while (used[out.toLowerCase()]) {
      out = stem + ' (' + n + ')' + ext;
      n++;
    }
    used[out.toLowerCase()] = true;
    return out;
  }

  async function exportMediaZip(items, selectedPaths) {
    var Zip = getZip();
    var zip = new Zip();
    var used = {};
    var chosen = [];
    var wanted = selectedPaths || [];
    (items || []).forEach(function (item) {
      if (wanted.indexOf(item.path) === -1) return;
      chosen.push(item);
    });
    chosen.forEach(function (item) {
      zip.file(dedupeName(item.name, used), item.blob);
    });
    return zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
      platform: 'DOS'
    });
  }

  return {
    configure: configure,
    inspectOffice: inspectOffice,
    listMedia: listMedia,
    exportMediaZip: exportMediaZip,
    PREVIEW_EXT: PREVIEW_EXT
  };
});
