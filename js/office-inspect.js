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

  /* ------------------------- Kiểm định trước xuất ------------------------ */

  function xmlParseHasError(text) {
    if (typeof DOMParser === 'undefined') return null;
    try {
      var doc = new DOMParser().parseFromString(text, 'application/xml');
      return doc.getElementsByTagName('parsererror').length > 0;
    } catch (err) {
      return true;
    }
  }

  function xmlAttrLoose(tagText, name) {
    var re = new RegExp('\\b' + name + '\\s*=\\s*(?:"([^"]*)"|\'([^\']*)\')', 'i');
    var m = re.exec(tagText);
    return m ? (m[1] !== undefined ? m[1] : m[2]) : null;
  }

  function countMatches(text, re) {
    var m = text.match(re);
    return m ? m.length : 0;
  }

  function resolveRelTarget(baseDir, target) {
    var joined = baseDir ? baseDir + '/' + target : target;
    var parts = joined.split('/');
    var out = [];
    for (var i = 0; i < parts.length; i++) {
      var p = parts[i];
      if (!p || p === '.') continue;
      if (p === '..') { out.pop(); continue; }
      out.push(p);
    }
    return out.join('/');
  }

  function isExternalTarget(target) {
    var t = String(target || '').trim();
    return /^(https?:\/\/|mailto:|file:|\\\\|#)/i.test(t);
  }

  async function preflightCheckZip(zip) {
    var parseErrors = [];
    var warnings = [];
    var names = Object.keys(zip.files || {});
    var fileSet = {};
    var lowerSet = {};
    names.forEach(function (n) {
      if (zip.files[n].dir) return;
      fileSet[n] = true;
      lowerSet[n.toLowerCase()] = n;
    });

    var relsFiles = [];
    var xmlFiles = [];
    names.forEach(function (n) {
      var file = zip.files[n];
      if (file.dir) return;
      var lower = n.toLowerCase();
      if (/\.rels$/.test(lower)) relsFiles.push(n);
      else if (/\.xml$/.test(lower)) xmlFiles.push(n);
    });

    var allXml = xmlFiles.concat(relsFiles);
    var texts = {};
    for (var i = 0; i < allXml.length; i++) {
      var path = allXml[i];
      var text = await zip.files[path].async('string');
      texts[path] = text;
      var bad = xmlParseHasError(text);
      if (bad === true) parseErrors.push(path + ': XML không hợp lệ (parsererror).');
    }

    /* sharedStrings: đối chiếu count/uniqueCount với số <si> thực tế. */
    Object.keys(texts).forEach(function (path) {
      if (!/(^|\/)sharedstrings\.xml$/i.test(path)) return;
      var text = texts[path];
      var sstTag = (/<sst\b[^>]*>/.exec(text) || [])[0] || '';
      var siCount = countMatches(text, /<si(?=[\s/>])/g);
      var declaredCount = xmlAttrLoose(sstTag, 'count');
      var declaredUnique = xmlAttrLoose(sstTag, 'uniqueCount');
      if (declaredCount !== null && parseInt(declaredCount, 10) !== siCount) {
        warnings.push(path + ': thuộc tính count=' + declaredCount + ' nhưng có ' + siCount + ' thẻ <si>.');
      }
      if (declaredUnique !== null && parseInt(declaredUnique, 10) !== siCount) {
        warnings.push(path + ': thuộc tính uniqueCount=' + declaredUnique + ' nhưng có ' + siCount + ' thẻ <si>.');
      }
    });

    /* worksheets: dataValidations count khớp số thẻ dataValidation con. */
    Object.keys(texts).forEach(function (path) {
      if (!/(^|\/)worksheets\/sheet[^/]*\.xml$/i.test(path)) return;
      var text = texts[path];
      var re = /<dataValidations\b[^>]*>[\s\S]*?<\/dataValidations>|<dataValidations\b[^>]*\/>/g;
      var block;
      while ((block = re.exec(text)) !== null) {
        var tag = (/<dataValidations\b[^>]*>/.exec(block[0]) || [])[0] || '';
        var declared = xmlAttrLoose(tag, 'count');
        if (declared === null) continue;
        var actual = countMatches(block[0], /<dataValidation(?=[\s/>])/g);
        if (parseInt(declared, 10) !== actual) {
          warnings.push(path + ': dataValidations count=' + declared + ' nhưng có ' + actual + ' thẻ dataValidation.');
        }
      }
    });

    /* word headers chứa watermark VML: root <w:hdr> phải khai báo xmlns:v và xmlns:o. */
    Object.keys(texts).forEach(function (path) {
      if (!/^word\/header[^/]*\.xml$/i.test(path)) return;
      var text = texts[path];
      if (text.indexOf('<v:shape') < 0 && text.indexOf('PowerPlusWaterMarkObject') < 0) return;
      var rootTag = (/<w:hdr\b[^>]*>/.exec(text) || [])[0] || '';
      if (!rootTag) {
        warnings.push(path + ': có watermark VML nhưng không tìm thấy thẻ gốc <w:hdr>.');
        return;
      }
      if (!/\bxmlns:v\s*=/.test(rootTag)) warnings.push(path + ': thẻ <w:hdr> thiếu xmlns:v dù có <v:shape>/watermark.');
      if (!/\bxmlns:o\s*=/.test(rootTag)) warnings.push(path + ': thẻ <w:hdr> thiếu xmlns:o dù có <v:shape>/watermark.');
    });

    /* .rels: Relationship trỏ target nội bộ bị mồ côi. */
    relsFiles.forEach(function (path) {
      var text = texts[path];
      var dirParts = path.split('/').slice(0, -1);
      if (dirParts[dirParts.length - 1] === '_rels') dirParts.pop();
      var baseDir = dirParts.join('/');
      var re = /<Relationship\b[^>]*>/g;
      var tag;
      while ((tag = re.exec(text)) !== null) {
        var tagText = tag[0];
        if (/\bTargetMode\s*=\s*["']External["']/i.test(tagText)) continue;
        var target = xmlAttrLoose(tagText, 'Target');
        if (target === null || target === '' || isExternalTarget(target)) continue;
        var resolved;
        if (target.charAt(0) === '/') resolved = target.replace(/^\/+/, '');
        else resolved = resolveRelTarget(baseDir, target);
        if (!fileSet[resolved] && !lowerSet[resolved.toLowerCase()]) {
          warnings.push(path + ': Relationship trỏ mục tiêu nội bộ không tồn tại — ' + target + '.');
        }
      }
    });

    return { xmlChecked: allXml.length, parseErrors: parseErrors, warnings: warnings };
  }

  async function preflightCheckBuffer(arrayBuffer) {
    var zip = await loadZip(arrayBuffer);
    return preflightCheckZip(zip);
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

  /* -------------------- Liên kết workbook ngoài & Power Query ---------- */

  function xmlDecodeText(s) {
    return String(s || '')
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
      .replace(/&#x([0-9a-f]+);/gi, function (_, n) { return String.fromCharCode(parseInt(n, 16)); })
      .replace(/&amp;/g, '&');
  }

  function xmlAttr(tagText, name) {
    var re = new RegExp('\\b' + name + '\\s*=\\s*(?:"([^"]*)"|\'([^\']*)\')', 'i');
    var m = re.exec(tagText);
    return m ? xmlDecodeText(m[1] !== undefined ? m[1] : m[2]) : '';
  }

  function relTargetFor(zip, partPath) {
    // partPath vd 'xl/externalLinks/externalLink1.xml' -> 'xl/externalLinks/_rels/externalLink1.xml.rels'
    var slash = partPath.lastIndexOf('/');
    var base = partPath.slice(0, slash + 1);
    var file = partPath.slice(slash + 1);
    var relsPath = base + '_rels/' + file + '.rels';
    var entry = zip.file(relsPath);
    return entry ? entry.async('string') : Promise.resolve('');
  }

  function parseExternalLinkTargets(relsXml) {
    var targets = [];
    var re = /<Relationship\b[^>]*>/g, tag;
    while ((tag = re.exec(relsXml || '')) !== null) {
      var t = xmlAttr(tag[0], 'Target');
      if (t) targets.push(t);
    }
    return targets;
  }

  function truncate(s, n) { s = String(s || ''); return s.length > n ? s.slice(0, n - 1) + '…' : s; }

  async function inspectExternalLinks(arrayBuffer) {
    var zip = await loadZip(arrayBuffer);
    var names = Object.keys(zip.files);
    var rows = [];
    var hasPowerQuery = false;
    var extLinkParts = [];

    names.forEach(function (n) {
      var lower = n.toLowerCase();
      if (!zip.files[n].dir && /^xl\/externallinks\/externallink\d*\.xml$/i.test(lower)) extLinkParts.push(n);
    });
    extLinkParts.sort();

    for (var i = 0; i < extLinkParts.length; i++) {
      var part = extLinkParts[i];
      var relsXml = await relTargetFor(zip, part);
      var targets = parseExternalLinkTargets(relsXml);
      var sheetCount = 0;
      try {
        var text = await zip.file(part).async('string');
        sheetCount = countMatches(text, /<sheetName\b/gi);
      } catch (_) { /* bỏ qua */ }
      rows.push({
        kind: 'externalLink',
        part: part,
        detail: 'Workbook ngoài: ' + truncate(targets.join(' ; ') || '(không đọc được .rels)', 160) + (sheetCount ? ' · ' + sheetCount + ' sheet' : '')
      });
    }

    var connEntry = zip.file('xl/connections.xml');
    if (connEntry) {
      var connXml = await connEntry.async('string');
      var mashup = /Microsoft\.Mashup\.OleDb|DataMashup/i.test(connXml);
      if (mashup) hasPowerQuery = true;
      var connRe = /<connection\b[^>]*>/gi, ct;
      var connCount = 0;
      while ((ct = connRe.exec(connXml)) !== null) {
        connCount++;
        var tag = ct[0];
        var name = xmlAttr(tag, 'name') || xmlAttr(tag, 'id') || ('#' + connCount);
        var type = xmlAttr(tag, 'type') || '';
        var connStr = '';
        var csRe = /<dbpr:connection\b[^>]*\bconnection="([^"]*)"/i;
        var csm = csRe.exec(connXml);
        if (csm) connStr = csm[1];
        rows.push({ kind: 'connection', part: 'xl/connections.xml', detail: 'Kết nối "' + truncate(name, 60) + '"' + (type ? ' · ' + type : '') + (connStr ? ' · ' + truncate(xmlDecodeText(connStr), 80) : '') + (mashup ? ' · Power Query/Mashup' : '') });
      }
      if (!connCount) rows.push({ kind: 'connection', part: 'xl/connections.xml', detail: 'connections.xml tồn tại' + (mashup ? ' · Power Query/Mashup' : '') });
    }

    var qtParts = names.filter(function (n) { return !zip.files[n].dir && /^xl\/querytables\/querytable\d*\.xml$/i.test(n); }).sort();
    for (var q = 0; q < qtParts.length; q++) {
      var qName = '';
      try {
        var qText = await zip.file(qtParts[q]).async('string');
        qName = xmlAttr((/<queryTable\b[^>]*>/i.exec(qText) || [''])[0], 'name') || '';
      } catch (_) { /* bỏ qua */ }
      rows.push({ kind: 'queryTable', part: qtParts[q], detail: 'Bảng truy vấn' + (qName ? ' "' + truncate(qName, 60) + '"' : '') });
    }

    var customParts = names.filter(function (n) { return !zip.files[n].dir && /^customxml\/item\d+\.xml$/i.test(n); });
    var mashupParts = [];
    for (var c = 0; c < customParts.length; c++) {
      try {
        var cText = await zip.file(customParts[c]).async('string');
        if (/DataMashup/i.test(cText)) { hasPowerQuery = true; mashupParts.push(customParts[c]); }
      } catch (_) { /* bỏ qua */ }
    }
    mashupParts.forEach(function (p) {
      rows.push({ kind: 'powerQuery', part: p, detail: 'DataMashup (Power Query) trong customXml' });
    });

    // Công thức tham chiếu workbook ngoài [1]... hoặc [TenFile.xlsx]...
    var sheetParts = names.filter(function (n) { return !zip.files[n].dir && /^xl\/worksheets\/.*\.xml$/i.test(n); }).sort();
    var formulas = [];
    var fRe = /<f\b[^>]*>([\s\S]*?)<\/f>/gi;
    var extRefRe = /\[(?:\d+|[^\]\s]+\.(?:xlsx|xlsm|xls|csv|ods))\][^\s,;)]*/i;
    for (var s = 0; s < sheetParts.length; s++) {
      var sText;
      try { sText = await zip.file(sheetParts[s]).async('string'); } catch (_) { continue; }
      var fm;
      while ((fm = fRe.exec(sText)) !== null) {
        var formula = xmlDecodeText(fm[1]);
        var em = extRefRe.exec(formula);
        if (em) formulas.push({ part: sheetParts[s], detail: truncate(em[0], 120) + ' — ' + truncate(formula, 120) });
        if (formulas.length >= 400) break;
      }
      if (formulas.length >= 400) break;
    }

    return {
      rows: rows.concat(formulas),
      hasExternalLinks: rows.some(function (r) { return r.kind === 'externalLink'; }) || names.some(function (n) { return /^xl\/externallinks\//i.test(n); }),
      hasConnections: rows.some(function (r) { return r.kind === 'connection' || r.kind === 'queryTable'; }),
      hasPowerQuery: hasPowerQuery || names.some(function (n) { return /^xl\/externallinks\//i.test(n) || /mashup/i.test(n); }),
      formulaCount: formulas.length
    };
  }

  return {
    configure: configure,
    inspectOffice: inspectOffice,
    inspectExternalLinks: inspectExternalLinks,
    preflightCheckZip: preflightCheckZip,
    preflightCheckBuffer: preflightCheckBuffer,
    listMedia: listMedia,
    exportMediaZip: exportMediaZip,
    PREVIEW_EXT: PREVIEW_EXT
  };
});
