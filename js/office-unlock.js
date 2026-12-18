/*!
 * office-unlock.js — Nhận dạng và gỡ khóa chỉnh sửa (edit protection) cho OOXML.
 *
 * Phạm vi: chỉ gỡ khóa chỉnh sửa (sheetProtection, workbookProtection, fileSharing,
 * w:documentProtection, w:writeProtection, w:readOnlyRecommended).
 * KHÔNG xử lý mật khẩu mở file (AES/OLE2) và không làm thay đổi dữ liệu hay công thức.
 *
 * Module thuần: không phụ thuộc DOM. Cần JSZip (truyền qua configure() hoặc lấy từ global).
 */
(function (root, factory) {
  'use strict';
  var api = factory();
  if (typeof module === 'object' && module.exports) {
    module.exports = api;
  } else {
    root.OfficeUnlock = api;
  }
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var SIG_OLE2 = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  var SIG_ZIP = [0x50, 0x4b];

  var MSG = {
    EMPTY: 'File rỗng hoặc không đọc được nội dung.',
    OLE2: 'File đang đặt mật khẩu mở file (AES) hoặc là định dạng cũ (.xls/.doc) — công cụ chỉ gỡ khóa chỉnh sửa trên .xlsx/.xlsm/.docx/.docm.',
    INVALID: 'Định dạng không hợp lệ: file không phải tài liệu Office OOXML (.xlsx/.xlsm/.docx/.docm).',
    NO_ZIP_LIB: 'Thiếu thư viện JSZip để đọc file nén.',
    UNLOCK_FAILED: 'Không gỡ được khóa nào trên file này.'
  };

  var MIME_TYPES = {
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    xlsm: 'application/vnd.ms-excel.sheet.macroEnabled.12',
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    docm: 'application/vnd.ms-word.document.macroEnabled.12'
  };

  var DOC_TYPES = {
    xlsx: 'Bảng tính Excel (.xlsx)',
    xlsm: 'Bảng tính Excel có macro (.xlsm)',
    docx: 'Văn bản Word (.docx)',
    docm: 'Văn bản Word có macro (.docm)'
  };

  var ZIP_LIB = null;

  /* ------------------------------------------------------------------ *
   * Lỗi có mã rõ ràng
   * ------------------------------------------------------------------ */

  function makeError(code, message) {
    var err = new Error(message);
    err.name = 'OfficeUnlockError';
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
    throw makeError('NO_ZIP_LIB', MSG.NO_ZIP_LIB);
  }

  /* ------------------------------------------------------------------ *
   * Tiện ích byte / tên file
   * ------------------------------------------------------------------ */

  function sniff(bytes) {
    if (!bytes || bytes.length < 4) return 'unknown';
    var ole2 = true;
    for (var i = 0; i < SIG_OLE2.length; i++) {
      if (bytes[i] !== SIG_OLE2[i]) { ole2 = false; break; }
    }
    if (ole2) return 'ole2';
    if (bytes[0] === SIG_ZIP[0] && bytes[1] === SIG_ZIP[1]) {
      // 0x0304: entry thường, 0x0506: ZIP rỗng, 0x0708: spanned
      if (bytes[2] === 0x03 || bytes[2] === 0x05 || bytes[2] === 0x07) return 'zip';
    }
    return 'unknown';
  }

  function extensionOf(fileName) {
    var m = /\.([A-Za-z0-9]+)\s*$/.exec(String(fileName || ''));
    return m ? m[1].toLowerCase() : '';
  }

  function describeExtension(ext) {
    return DOC_TYPES[String(ext || '').toLowerCase()] || 'Không xác định';
  }

  function outputFileName(originalName, ext) {
    var name = String(originalName || 'file');
    var base = name.replace(/\.[A-Za-z0-9]+$/, '');
    if (!base) base = 'file';
    return base + '-mo-khoa.' + String(ext || '').toLowerCase();
  }

  function localName(rawName) {
    var idx = String(rawName).indexOf(':');
    return idx === -1 ? rawName : String(rawName).slice(idx + 1);
  }

  function decodeEntities(value) {
    return String(value).replace(/&(#x[0-9A-Fa-f]+|#[0-9]+|amp|lt|gt|quot|apos);/g, function (all, ent) {
      if (ent === 'amp') return '&';
      if (ent === 'lt') return '<';
      if (ent === 'gt') return '>';
      if (ent === 'quot') return '"';
      if (ent === 'apos') return "'";
      var code;
      if (ent.charAt(1) === 'x' || ent.charAt(1) === 'X') code = parseInt(ent.slice(2), 16);
      else code = parseInt(ent.slice(1), 10);
      if (!isFinite(code)) return all;
      try { return String.fromCodePoint(code); } catch (e) { return all; }
    });
  }

  /* ------------------------------------------------------------------ *
   * Quét thẻ XML bằng tay (không dùng XMLSerializer để ghi đè)
   * ------------------------------------------------------------------ */

  var NAME_END = /[\s/>]/;

  function parseAttrs(inner) {
    var attrs = {};
    var re = /([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    var m;
    while ((m = re.exec(inner)) !== null) {
      attrs[m[1]] = decodeEntities(m[2] !== undefined ? m[2] : m[3]);
    }
    return attrs;
  }

  /**
   * Đọc thẻ kế tiếp từ vị trí `from`.
   * Bỏ qua comment, CDATA, processing instruction và DOCTYPE.
   */
  function nextTag(xml, from) {
    var n = xml.length;
    var i = from;
    while (i < n) {
      var lt = xml.indexOf('<', i);
      if (lt === -1) return null;
      if (xml.startsWith('<!--', lt)) {
        var c1 = xml.indexOf('-->', lt + 4);
        i = c1 === -1 ? n : c1 + 3;
        continue;
      }
      if (xml.startsWith('<![CDATA[', lt)) {
        var c2 = xml.indexOf(']]>', lt + 9);
        i = c2 === -1 ? n : c2 + 3;
        continue;
      }
      if (xml.startsWith('<?', lt)) {
        var c3 = xml.indexOf('?>', lt + 2);
        i = c3 === -1 ? n : c3 + 2;
        continue;
      }
      if (xml.startsWith('<!', lt)) {
        var c4 = xml.indexOf('>', lt + 2);
        i = c4 === -1 ? n : c4 + 1;
        continue;
      }

      var j = lt + 1;
      var closing = xml.charAt(j) === '/';
      if (closing) j++;

      var nameStart = j;
      while (j < n && !NAME_END.test(xml.charAt(j))) j++;
      var rawName = xml.slice(nameStart, j);
      if (!rawName) { i = lt + 1; continue; }

      // tìm '>' cuối thẻ, tôn trọng giá trị thuộc tính đang trong dấu ngoặc
      var k = j;
      var quote = '';
      while (k < n) {
        var ch = xml.charAt(k);
        if (quote) {
          if (ch === quote) quote = '';
        } else if (ch === '"' || ch === "'") {
          quote = ch;
        } else if (ch === '>') {
          break;
        }
        k++;
      }
      if (k >= n) return null;

      var inner = xml.slice(j, k);
      var selfClosing = /\/\s*$/.test(inner);
      return {
        start: lt,
        end: k + 1,
        closing: closing,
        name: rawName,
        local: localName(rawName),
        selfClosing: selfClosing,
        attrs: closing ? {} : parseAttrs(selfClosing ? inner.replace(/\/\s*$/, '') : inner)
      };
    }
    return null;
  }

  function findClosingTag(xml, from, local) {
    var depth = 1;
    var pos = from;
    var tag;
    while ((tag = nextTag(xml, pos)) !== null) {
      pos = tag.end;
      if (tag.local !== local) continue;
      if (tag.closing) {
        depth--;
        if (depth === 0) return tag.end;
      } else if (!tag.selfClosing) {
        depth++;
      }
    }
    return -1;
  }

  /**
   * Liệt kê các phần tử theo local name.
   * Trả về [{ start, end, self, attrs }] với `start`/`end` là khoảng byte cần cắt.
   */
  function findElements(xml, local) {
    var out = [];
    var pos = 0;
    var tag;
    while ((tag = nextTag(xml, pos)) !== null) {
      pos = tag.end;
      if (tag.closing || tag.local !== local) continue;
      if (tag.selfClosing) {
        out.push({ start: tag.start, end: tag.end, self: true, attrs: tag.attrs });
        continue;
      }
      var close = findClosingTag(xml, tag.end, local);
      if (close === -1) {
        // Không tìm thấy thẻ đóng: chỉ cắt riêng thẻ mở để tránh làm hỏng file.
        out.push({ start: tag.start, end: tag.end, self: true, attrs: tag.attrs });
        continue;
      }
      out.push({ start: tag.start, end: close, self: false, attrs: tag.attrs });
      pos = close;
    }
    return out;
  }

  function attrOf(attrs, wanted) {
    if (!attrs) return undefined;
    if (Object.prototype.hasOwnProperty.call(attrs, wanted)) return attrs[wanted];
    for (var key in attrs) {
      if (!Object.prototype.hasOwnProperty.call(attrs, key)) continue;
      if (localName(key) === wanted) return attrs[key];
    }
    return undefined;
  }

  function isTrueFlag(value, defaultValue) {
    if (value === undefined || value === null || value === '') return !!defaultValue;
    var v = String(value).toLowerCase();
    return !(v === '0' || v === 'false' || v === 'off' || v === 'no');
  }

  /* ------------------------------------------------------------------ *
   * Cắt thẻ mục tiêu trên chuỗi XML gốc
   * ------------------------------------------------------------------ */

  function stripElement(xml, element) {
    var exclude = [];
    if (element === 'sheetProtection') {
      // Chỉ gỡ ngoài khối <sheetData> để không chạm vào dữ liệu ô (inlineStr).
      var sheetData = findElements(xml, 'sheetData');
      for (var d = 0; d < sheetData.length; d++) {
        exclude.push({ start: sheetData[d].start, end: sheetData[d].end });
      }
    }

    var targets = findElements(xml, element).filter(function (range) {
      for (var e = 0; e < exclude.length; e++) {
        if (range.start >= exclude[e].start && range.end <= exclude[e].end) return false;
      }
      return true;
    });

    if (!targets.length) return { xml: xml, removed: 0 };

    var out = '';
    var cursor = 0;
    for (var t = 0; t < targets.length; t++) {
      out += xml.slice(cursor, targets[t].start);
      cursor = targets[t].end;
    }
    out += xml.slice(cursor);
    return { xml: out, removed: targets.length };
  }

  function isWellFormedXml(xml) {
    if (typeof DOMParser === 'undefined') {
      return xml.indexOf('<parsererror') === -1;
    }
    try {
      var doc = new DOMParser().parseFromString(xml, 'application/xml');
      var errors = doc.getElementsByTagName('parsererror');
      if (errors && errors.length) return false;
      var root = doc.documentElement;
      if (!root || localName(root.nodeName) === 'parsererror') return false;
      return true;
    } catch (e) {
      return false;
    }
  }

  /* ------------------------------------------------------------------ *
   * Truy cập ZIP
   * ------------------------------------------------------------------ */

  function findEntry(zip, path) {
    if (!path) return null;
    var exact = zip.file(path);
    if (exact) return exact;
    var lower = path.toLowerCase();
    var names = Object.keys(zip.files);
    for (var i = 0; i < names.length; i++) {
      if (names[i].toLowerCase() === lower) return zip.files[names[i]];
    }
    return null;
  }

  function resolvePart(basePath, target) {
    if (!target) return '';
    var t = String(target).replace(/\\/g, '/');
    if (t.charAt(0) === '/') {
      return t.replace(/^\/+/, '');
    }
    var baseDir = String(basePath).split('/').slice(0, -1);
    var segments = baseDir.concat(t.split('/'));
    var stack = [];
    for (var i = 0; i < segments.length; i++) {
      var seg = segments[i];
      if (!seg || seg === '.') continue;
      if (seg === '..') { stack.pop(); continue; }
      stack.push(seg);
    }
    return stack.join('/');
  }

  function relsPathFor(partPath) {
    var segs = String(partPath).split('/');
    var file = segs.pop();
    return segs.concat(['_rels', file + '.rels']).join('/');
  }

  function parseSheets(workbookXml, relsXml) {
    var rels = {};
    if (relsXml) {
      findElements(relsXml, 'Relationship').forEach(function (node) {
        if (node.attrs.Id) rels[node.attrs.Id] = node.attrs.Target;
      });
    }

    var container = findElements(workbookXml, 'sheets')[0];
    var scope = container ? workbookXml.slice(container.start, container.end) : workbookXml;

    return findElements(scope, 'sheet').map(function (node) {
      var rid = attrOf(node.attrs, 'id');
      var target = rid ? rels[rid] : '';
      return {
        name: node.attrs.name || '',
        state: node.attrs.state || 'visible',
        part: target ? resolvePart('xl/workbook.xml', target) : ''
      };
    });
  }

  /* ------------------------------------------------------------------ *
   * Mô tả từng loại khóa
   * ------------------------------------------------------------------ */

  function describeSheetProtection(attrs) {
    var parts = [];
    if (isTrueFlag(attrOf(attrs, 'sheet'), true)) parts.push('khóa cấu trúc sheet');
    if (isTrueFlag(attrOf(attrs, 'objects'), false)) parts.push('khóa đối tượng');
    if (isTrueFlag(attrOf(attrs, 'scenarios'), false)) parts.push('khóa kịch bản');
    if (attrOf(attrs, 'password') || attrOf(attrs, 'hashValue')) parts.push('có mật khẩu bảo vệ');
    return parts.length ? parts.join(', ') : 'đang bật bảo vệ sheet';
  }

  function describeWorkbookProtection(attrs) {
    var parts = [];
    if (isTrueFlag(attrOf(attrs, 'lockStructure'), false)) parts.push('khóa thêm/xóa/đổi tên sheet');
    if (isTrueFlag(attrOf(attrs, 'lockWindows'), false)) parts.push('khóa vị trí cửa sổ');
    if (isTrueFlag(attrOf(attrs, 'lockRevision'), false)) parts.push('khóa theo dõi thay đổi');
    if (attrOf(attrs, 'workbookPassword') || attrOf(attrs, 'revisionsPassword')) parts.push('có mật khẩu');
    return parts.length ? parts.join(', ') : 'đang bật bảo vệ workbook';
  }

  function describeFileSharing(attrs) {
    var parts = [];
    if (isTrueFlag(attrOf(attrs, 'readOnlyRecommended'), false)) parts.push('khuyến nghị mở chỉ đọc');
    if (attrOf(attrs, 'reservationPassword') || attrOf(attrs, 'userName')) parts.push('yêu cầu mật khẩu để sửa');
    return parts.length ? parts.join(', ') : 'đang bật chia sẻ file';
  }

  function editModeLabel(value) {
    var v = String(value || '').toLowerCase();
    if (v === 'readonly') return 'chỉ cho phép đọc';
    if (v === 'comments') return 'chỉ cho phép bình luận';
    if (v === 'trackedchanges') return 'chỉ cho phép theo dõi thay đổi';
    if (v === 'forms') return 'chỉ cho phép điền biểu mẫu';
    return 'hạn chế chỉnh sửa';
  }

  function describeDocumentProtection(attrs) {
    var parts = [editModeLabel(attrOf(attrs, 'edit'))];
    if (!isTrueFlag(attrOf(attrs, 'enforcement'), true)) parts.push('chưa bật hiệu lực');
    else parts.push('đang bật hiệu lực');
    if (attrOf(attrs, 'hashValue') || attrOf(attrs, 'cryptProviderType')) parts.push('có mật khẩu');
    return parts.join(', ');
  }

  function describeWriteProtection(attrs) {
    var parts = ['yêu cầu mật khẩu để chỉnh sửa'];
    if (isTrueFlag(attrOf(attrs, 'recommended'), false)) parts.push('khuyến nghị mở chỉ đọc');
    return parts.join(', ');
  }

  /* ------------------------------------------------------------------ *
   * Phân tích file
   * ------------------------------------------------------------------ */

  function makeLock(type, element, part, title, detail) {
    return {
      id: type + '::' + part,
      type: type,
      element: element,
      part: part,
      title: title,
      detail: detail
    };
  }

  function analyzeExcel(zip, workbookEntry) {
    var workbookPath = workbookEntry.name;
    return workbookEntry.async('string').then(function (workbookXml) {
      var relsEntry = findEntry(zip, relsPathFor(workbookPath));
      return (relsEntry ? relsEntry.async('string') : Promise.resolve('')).then(function (relsXml) {
        var sheets = parseSheets(workbookXml, relsXml);
        var locks = [];

        var tasks = sheets.map(function (sheet) {
          if (!sheet.part) return Promise.resolve();
          var entry = findEntry(zip, sheet.part);
          if (!entry) return Promise.resolve();
          return entry.async('string').then(function (sheetXml) {
            var nodes = findElements(sheetXml, 'sheetProtection');
            if (!nodes.length) return;
            var sheetLabel = sheet.name || '(không tên)';
            var suffix = sheet.state && sheet.state !== 'visible' ? ' — trạng thái: ' + sheet.state : '';
            locks.push(makeLock(
              'sheetProtection',
              'sheetProtection',
              entry.name,
              'Bảo vệ sheet "' + sheetLabel + '"' + suffix,
              describeSheetProtection(nodes[0].attrs)
            ));
          });
        });

        return Promise.all(tasks).then(function () {
          var wbProtection = findElements(workbookXml, 'workbookProtection');
          if (wbProtection.length) {
            locks.push(makeLock(
              'workbookProtection',
              'workbookProtection',
              workbookPath,
              'Bảo vệ workbook (cấu trúc)',
              describeWorkbookProtection(wbProtection[0].attrs)
            ));
          }

          var fileSharing = findElements(workbookXml, 'fileSharing');
          if (fileSharing.length) {
            locks.push(makeLock(
              'fileSharing',
              'fileSharing',
              workbookPath,
              'Chia sẻ file (mật khẩu yêu cầu để sửa)',
              describeFileSharing(fileSharing[0].attrs)
            ));
          }

          return {
            kind: 'excel',
            parts: { main: workbookPath },
            sheets: sheets,
            locks: locks
          };
        });
      });
    });
  }

  function analyzeWord(zip, documentEntry) {
    var settingsPath = 'word/settings.xml';
    var settingsEntry = findEntry(zip, settingsPath);
    var locks = [];

    var task = settingsEntry
      ? settingsEntry.async('string').then(function (settingsXml) {
        var docProtection = findElements(settingsXml, 'documentProtection');
        if (docProtection.length) {
          locks.push(makeLock(
            'documentProtection',
            'documentProtection',
            settingsEntry.name,
            'Hạn chế chỉnh sửa (Restrict Editing)',
            describeDocumentProtection(docProtection[0].attrs)
          ));
        }

        var writeProtection = findElements(settingsXml, 'writeProtection');
        if (writeProtection.length) {
          locks.push(makeLock(
            'writeProtection',
            'writeProtection',
            settingsEntry.name,
            'Mật khẩu chỉnh sửa (write protection)',
            describeWriteProtection(writeProtection[0].attrs)
          ));
        }

        var readOnly = findElements(settingsXml, 'readOnlyRecommended');
        if (readOnly.length) {
          locks.push(makeLock(
            'readOnlyRecommended',
            'readOnlyRecommended',
            settingsEntry.name,
            'Đề nghị mở ở chế độ chỉ đọc',
            'Word gợi ý người dùng mở file ở chế độ chỉ đọc'
          ));
        }
      })
      : Promise.resolve();

    return task.then(function () {
      return {
        kind: 'word',
        parts: { main: documentEntry.name, settings: settingsEntry ? settingsEntry.name : '' },
        sheets: [],
        locks: locks
      };
    });
  }

  function analyze(arrayBuffer) {
    var Zip;
    try {
      Zip = getZip();
    } catch (err) {
      return Promise.reject(err);
    }

    if (!arrayBuffer || !arrayBuffer.byteLength) {
      return Promise.reject(makeError('EMPTY', MSG.EMPTY));
    }

    var kind = sniff(new Uint8Array(arrayBuffer));
    if (kind === 'ole2') return Promise.reject(makeError('OLE2', MSG.OLE2));
    if (kind !== 'zip') return Promise.reject(makeError('INVALID', MSG.INVALID));

    var loaded;
    try {
      loaded = Zip.loadAsync(arrayBuffer);
    } catch (err) {
      return Promise.reject(makeError('INVALID', MSG.INVALID));
    }

    return loaded.then(function (zip) {
      var workbookEntry = findEntry(zip, 'xl/workbook.xml');
      var documentEntry = findEntry(zip, 'word/document.xml');
      if (!workbookEntry && !documentEntry) throw makeError('INVALID', MSG.INVALID);
      if (workbookEntry) return analyzeExcel(zip, workbookEntry);
      return analyzeWord(zip, documentEntry);
    }, function () {
      throw makeError('INVALID', MSG.INVALID);
    });
  }

  /* ------------------------------------------------------------------ *
   * Gỡ khóa
   * ------------------------------------------------------------------ */

  function parseLockId(id) {
    var idx = String(id || '').indexOf('::');
    if (idx === -1) return null;
    var element = String(id).slice(0, idx);
    var part = String(id).slice(idx + 2);
    if (!element || !part) return null;
    return { element: element, part: part };
  }

  function unlock(arrayBuffer, selectedIds) {
    var Zip;
    try {
      Zip = getZip();
    } catch (err) {
      return Promise.reject(err);
    }

    return Zip.loadAsync(arrayBuffer).then(function (zip) {
      var byPart = {};
      var order = [];

      (selectedIds || []).forEach(function (id) {
        var parsed = parseLockId(id);
        if (!parsed) return;
        if (!byPart[parsed.part]) { byPart[parsed.part] = []; order.push(parsed.part); }
        if (byPart[parsed.part].indexOf(parsed.element) === -1) byPart[parsed.part].push(parsed.element);
      });

      var removed = [];
      var warnings = [];

      var chain = Promise.resolve();
      order.forEach(function (part) {
        chain = chain.then(function () {
          var entry = findEntry(zip, part);
          if (!entry) {
            warnings.push('Không tìm thấy phần "' + part + '" trong file.');
            return;
          }
          return entry.async('string').then(function (originalXml) {
            var next = originalXml;
            byPart[part].forEach(function (element) {
              var result = stripElement(next, element);
              next = result.xml;
              if (result.removed > 0) {
                removed.push({ part: entry.name, element: element, count: result.removed });
              }
            });
            if (next === originalXml) return;
            if (!isWellFormedXml(next)) {
              warnings.push('Bỏ qua "' + entry.name + '": XML sau khi sửa không hợp lệ.');
              return;
            }
            zip.file(entry.name, next);
          });
        });
      });

      return chain.then(function () {
        if (!removed.length) throw makeError('UNLOCK_FAILED', MSG.UNLOCK_FAILED);
        return zip.generateAsync({
          type: 'arraybuffer',
          compression: 'DEFLATE',
          compressionOptions: { level: 6 },
          platform: 'DOS'
        }).then(function (buffer) {
          return { buffer: buffer, removed: removed, warnings: warnings };
        });
      });
    });
  }

  return {
    analyze: analyze,
    unlock: unlock,
    sniff: sniff,
    configure: configure,
    stripElement: stripElement,
    findElements: findElements,
    isWellFormedXml: isWellFormedXml,
    parseSheets: parseSheets,
    extensionOf: extensionOf,
    describeExtension: describeExtension,
    outputFileName: outputFileName,
    MIME_TYPES: MIME_TYPES,
    DOC_TYPES: DOC_TYPES,
    MESSAGES: MSG
  };
});
