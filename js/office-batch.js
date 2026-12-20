/* office-batch.js — Xử lý hàng loạt: Tìm & Thay thế, Quét kiểm toán.
   Module thuần trình duyệt: dùng JSZip, CfbReader, OfficeCrypto, OfficeUnlock,
   OfficeSanitize, OfficeRepair qua biến toàn cục. Không gọi mạng. */
(function (root, factory) {
  'use strict';
  var api = factory(root);
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.OfficeBatch = api;
})(typeof self !== 'undefined' ? self : this, function (root) {
  'use strict';

  var ACCEPTED_EXT = { docx: 1, docm: 1, xlsx: 1, xlsm: 1, pptx: 1, pptm: 1 };
  var OLE2_SIG = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  var LEGACY_STREAMS = ['Workbook', 'Book', 'WordDocument', 'PowerPoint Document'];
  var TYPE_LABEL = { docx: 'Word (.docx)', docm: 'Word macro (.docm)', xlsx: 'Excel (.xlsx)', xlsm: 'Excel macro (.xlsm)', pptx: 'PowerPoint (.pptx)', pptm: 'PowerPoint macro (.pptm)' };

  function getZip(buffer) {
    var JSZipRef = root.JSZip;
    if (!JSZipRef) throw new Error('Thiếu thư viện ZIP cục bộ.');
    return JSZipRef.loadAsync(buffer);
  }
  function names(zip) { return Object.keys(zip.files).filter(function (n) { return !zip.files[n].dir; }); }
  function read(zip, path) { return zip.file(path) ? zip.file(path).async('string') : Promise.resolve(''); }
  function parserErrors(text) {
    if (!root.DOMParser) return [];
    var doc = new root.DOMParser().parseFromString(text, 'application/xml');
    return doc.getElementsByTagName('parsererror').length ? ['XML không hợp lệ'] : [];
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  function decodeXmlEntities(s) {
    return s
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, h) { return String.fromCharCode(parseInt(h, 16)); })
      .replace(/&amp;/g, '&');
  }
  function encodeXmlText(s) { return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function encodeXmlAttr(s) { return encodeXmlText(s).replace(/"/g, '&quot;').replace(/'/g, '&apos;'); }
  var REL_EXTERNAL_TARGET_RE = /^(?:\\\\|https?:\/\/|ftp:\/\/|file:\/\/\/)/i;
  function extOf(name) { var m = /\.([A-Za-z0-9]+)$/.exec(name || ''); return m ? m[1].toLowerCase() : ''; }
  function baseName(name) {
    if (root.OfficeUnlock && root.OfficeUnlock.sanitizeBaseName) return root.OfficeUnlock.sanitizeBaseName(name.replace(/\.[^.]+$/, ''), 'file');
    return (name || 'file').replace(/\.[^.]+$/, '').replace(/[^\w\-]+/g, '-').replace(/^-+|-+$/g, '') || 'file';
  }

  /* ---------------- OLE2 / ZIP sniff ---------------- */

  function sniffKind(buffer) {
    var bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    if (bytes.length >= 2 && bytes[0] === 0x50 && bytes[1] === 0x4b) return 'zip';
    var ole = true;
    for (var i = 0; i < 8 && i < bytes.length; i++) if (bytes[i] !== OLE2_SIG[i]) { ole = false; break; }
    return ole ? 'ole2' : 'unknown';
  }

  function classifyOle2Light(buffer) {
    if (!root.CfbReader) return { kind: 'other', note: 'Thiếu mô-đun đọc OLE2.' };
    var cfb;
    try { cfb = root.CfbReader.open(new Uint8Array(buffer)); }
    catch (e) { return { kind: 'broken', note: 'Không đọc được cấu trúc OLE2 (có thể bị hỏng).' }; }
    try {
      if (cfb.hasStream('EncryptionInfo') && cfb.hasStream('EncryptedPackage')) {
        return { kind: 'encrypted', note: 'File đặt mật khẩu mở file (mã hóa Office).' };
      }
      for (var i = 0; i < LEGACY_STREAMS.length; i++) {
        if (cfb.hasStream(LEGACY_STREAMS[i])) return { kind: 'legacy', note: 'Định dạng Office cũ (.xls/.doc/.ppt).' };
      }
    } catch (e) { return { kind: 'broken', note: 'Không đọc được luồng OLE2.' }; }
    return { kind: 'other', note: 'OLE2 không thuộc định dạng Office hỗ trợ.' };
  }

  /* ---------------- Find & Replace engine ---------------- */

  var WORD_CHAR_RE = null, WORD_CHAR_FALLBACK = /[0-9A-Za-z_À-ɏḀ-ỿ]/;
  function isWordChar(ch) {
    if (!ch) return false;
    if (WORD_CHAR_RE === null) {
      try { WORD_CHAR_RE = new RegExp('[\\p{L}\\p{N}_]', 'u'); } catch (e) { WORD_CHAR_RE = false; }
    }
    return WORD_CHAR_RE ? WORD_CHAR_RE.test(ch) : WORD_CHAR_FALLBACK.test(ch);
  }

  function findElementRanges(xml, tagName) {
    var name = escapeRe(tagName);
    var re = new RegExp('<' + name + '(?:\\s(?:[^>"\']|"[^"]*"|\'[^\']*\')*)?>|</' + name + '\\s*>', 'g');
    var stack = [], ranges = [], m;
    while ((m = re.exec(xml))) {
      var tok = m[0];
      if (tok.slice(0, 2) === '</') {
        if (stack.length) {
          var open = stack.pop();
          if (!stack.length) ranges.push({ start: open.start, openEnd: open.end, closeStart: m.index, end: re.lastIndex, openTag: open.tag });
        }
      } else if (!/\/\s*>$/.test(tok)) {
        stack.push({ start: m.index, end: re.lastIndex, tag: tok });
      }
    }
    return ranges;
  }

  var BREAK_GAP_RE = /<(?:\w+:)?(?:br|cr|tab|txbxContent)\b/i;

  function collectContainerNodes(containerXml, textTagName, skipParentTag) {
    var skipRanges = skipParentTag ? findElementRanges(containerXml, skipParentTag) : [];
    var rawNodes = findElementRanges(containerXml, textTagName);
    var nodes = [], decOffset = 0, prevEnd = -1;
    for (var i = 0; i < rawNodes.length; i++) {
      var n = rawNodes[i], skipped = false;
      for (var s = 0; s < skipRanges.length; s++) {
        if (n.start >= skipRanges[s].start && n.end <= skipRanges[s].end) { skipped = true; break; }
      }
      if (skipped) continue;
      if (prevEnd >= 0 && BREAK_GAP_RE.test(containerXml.slice(prevEnd, n.start))) decOffset += 1; // sentinel ngắt dòng/cột
      var rawInner = containerXml.slice(n.openEnd, n.closeStart);
      var dec = decodeXmlEntities(rawInner);
      nodes.push({
        start: n.start, openEnd: n.openEnd, closeStart: n.closeStart, end: n.end,
        openTag: n.openTag, dec: dec, decStart: decOffset, decEnd: decOffset + dec.length, dirty: false
      });
      decOffset += dec.length;
      prevEnd = n.end;
    }
    return nodes;
  }

  function findPairMatches(fullText, findText, replaceText, pairIndex, opts, out) {
    if (!findText) return;
    var re = new RegExp(escapeRe(findText), 'g' + (opts.caseSensitive ? '' : 'i'));
    var m;
    while ((m = re.exec(fullText))) {
      var s = m.index, e = s + m[0].length;
      if (opts.wholeWord) {
        var prev = s > 0 ? fullText.charAt(s - 1) : '';
        var next = e < fullText.length ? fullText.charAt(e) : '';
        if ((prev && isWordChar(prev)) || (next && isWordChar(next))) continue;
      }
      out.push({ start: s, end: e, rep: replaceText, pair: pairIndex });
      if (m[0] === '') re.lastIndex++;
    }
  }

  function replaceInContainers(xml, containerTag, textTag, skipParentTag, pairs, opts, onReplace) {
    var containers = findElementRanges(xml, containerTag);
    if (!containers.length) return { xml: xml, changed: false, count: 0 };
    var out = xml, total = 0, anyChanged = false;
    for (var i = containers.length - 1; i >= 0; i--) {
      var c = containers[i];
      var slice = out.slice(c.start, c.end);
      var nodes = collectContainerNodes(slice, textTag, skipParentTag);
      if (!nodes.length) continue;
      var fullText = '';
      var cursor = 0;
      for (var ni = 0; ni < nodes.length; ni++) {
        if (nodes[ni].decStart > cursor) { fullText += '\n'; cursor = nodes[ni].decStart; }
        fullText += nodes[ni].dec;
        cursor = nodes[ni].decEnd;
      }
      var matches = [];
      for (var pi = 0; pi < pairs.length; pi++) findPairMatches(fullText, pairs[pi].find, pairs[pi].replace, pi, opts, matches);
      if (!matches.length) continue;
      matches.sort(function (a, b) { return a.start - b.start || a.end - b.end || a.pair - b.pair; });
      var kept = [], lastEnd = -1;
      for (var mi = 0; mi < matches.length; mi++) {
        if (matches[mi].start >= lastEnd) { kept.push(matches[mi]); lastEnd = matches[mi].end; }
      }
      for (var r = kept.length - 1; r >= 0; r--) {
        var m = kept[r], rep = m.rep, firstHit = true;
        for (var nj = 0; nj < nodes.length; nj++) {
          var nd = nodes[nj];
          if (m.end <= nd.decStart || m.start >= nd.decEnd) continue;
          var ls = Math.max(0, m.start - nd.decStart);
          var le = Math.min(nd.dec.length, m.end - nd.decStart);
          if (firstHit) { nd.dec = nd.dec.slice(0, ls) + rep + nd.dec.slice(le); firstHit = false; }
          else { nd.dec = nd.dec.slice(0, ls) + nd.dec.slice(le); }
          nd.dirty = true;
        }
        total++;
        if (onReplace) onReplace(m.pair);
      }
      var sliceOut = slice;
      for (var k = nodes.length - 1; k >= 0; k--) {
        var node = nodes[k];
        if (!node.dirty) continue;
        var encoded = encodeXmlText(node.dec);
        var openTag = node.openTag;
        if (/(?:^\s|\s$|\s{2,})/.test(node.dec) && !/\bxml:space\s*=/.test(openTag)) {
          openTag = openTag.replace(/>$/, ' xml:space="preserve">');
        }
        sliceOut = sliceOut.slice(0, node.start) + openTag + encoded + sliceOut.slice(node.closeStart);
      }
      if (sliceOut !== slice) {
        out = out.slice(0, c.start) + sliceOut + out.slice(c.end);
        anyChanged = true;
      }
    }
    return { xml: out, changed: anyChanged, count: total };
  }

  function applyPairsPlain(text, pairs, opts) {
    var matches = [];
    for (var pi = 0; pi < pairs.length; pi++) findPairMatches(text, pairs[pi].find, pairs[pi].replace, pi, opts, matches);
    if (!matches.length) return { text: text, count: 0 };
    matches.sort(function (a, b) { return a.start - b.start || a.end - b.end || a.pair - b.pair; });
    var kept = [], lastEnd = -1;
    for (var i = 0; i < matches.length; i++) {
      if (matches[i].start >= lastEnd) { kept.push(matches[i]); lastEnd = matches[i].end; }
    }
    var out = text;
    for (var r = kept.length - 1; r >= 0; r--) out = out.slice(0, kept[r].start) + kept[r].rep + out.slice(kept[r].end);
    return { text: out, count: kept.length };
  }

  function isExternalRelationship(tag, decodedTarget) {
    if (/\bTargetMode\s*=\s*(["'])External\1/i.test(tag)) return true;
    return REL_EXTERNAL_TARGET_RE.test(decodedTarget || '');
  }

  async function processRelsTargets(zip, fileNames, pairs, ropts) {
    var relFiles = fileNames.filter(function (n) { return /\.rels$/i.test(n); });
    var links = 0, touched = [];
    for (var ri = 0; ri < relFiles.length; ri++) {
      var path = relFiles[ri], xml = await read(zip, path);
      if (!xml) continue;
      var fileLinks = 0;
      var next = xml.replace(/<Relationship\b[^>]*\/?>/gi, function (tag) {
        var tm = /\bTarget\s*=\s*(["'])([\s\S]*?)\1/i.exec(tag);
        if (!tm) return tag;
        var decoded = decodeXmlEntities(tm[2]);
        if (!isExternalRelationship(tag, decoded)) return tag;
        var res = applyPairsPlain(decoded, pairs, { caseSensitive: !!ropts.caseSensitive, wholeWord: false });
        if (!res.count) return tag;
        fileLinks++;
        return tag.replace(tm[0], 'Target="' + encodeXmlAttr(res.text) + '"');
      });
      if (fileLinks) {
        if (parserErrors(next).length) throw new Error('XML .rels lỗi sau khi thay liên kết: ' + path);
        zip.file(path, next);
        links += fileLinks;
        touched.push(path + ' (' + fileLinks + ')');
      }
    }
    return { changed: links > 0, links: links, touched: touched };
  }

  function processXmlTargets(zip, targets, pairs, opts, onReplace) {
    var changed = [], count = 0, touched = [];
    return Promise.all(targets.map(async function (tg) {
      var xml = await read(zip, tg.path);
      if (!xml) return null;
      var res = replaceInContainers(xml, tg.cTag, tg.tTag, tg.skip, pairs, opts, onReplace);
      if (res.changed) {
        if (parserErrors(res.xml).length) throw new Error('XML lỗi sau khi thay thế: ' + tg.path);
        zip.file(tg.path, res.xml);
        changed.push('Đã thay trong ' + tg.path);
        touched.push(tg.path);
      }
      count += res.count;
      return res.count;
    })).then(function () { return { changed: changed, count: count, touched: touched }; });
  }

  function wordTargets(fileNames, includeExtra) {
    var out = [{ path: 'word/document.xml', cTag: 'w:p', tTag: 'w:t', skip: null, loc: 'document.xml' }];
    if (includeExtra) {
      fileNames.forEach(function (n) {
        if (/^word\/(?:header\d+|footer\d+)\.xml$/i.test(n) || /^word\/(?:footnotes|endnotes)\.xml$/i.test(n)) {
          out.push({ path: n, cTag: 'w:p', tTag: 'w:t', skip: null, loc: n.replace(/^word\//i, '') });
        }
      });
    }
    return out;
  }
  function excelTargets(fileNames) {
    var out = [];
    fileNames.forEach(function (n) {
      if (/^xl\/sharedStrings\.xml$/i.test(n)) out.push({ path: n, cTag: 'si', tTag: 't', skip: 'rPh', loc: 'sharedStrings.xml' });
      else if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(n)) out.push({ path: n, cTag: 'is', tTag: 't', skip: 'rPh', loc: n.replace(/^xl\/worksheets\//i, '') });
    });
    return out;
  }
  function pptTargets(fileNames, includeNotes) {
    var out = [];
    fileNames.forEach(function (n) {
      if (/^ppt\/slides\/slide\d+\.xml$/i.test(n)) out.push({ path: n, cTag: 'a:p', tTag: 'a:t', skip: null, loc: n.replace(/^ppt\//i, '') });
      else if (includeNotes && /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(n)) out.push({ path: n, cTag: 'a:p', tTag: 'a:t', skip: null, loc: n.replace(/^ppt\//i, '') });
    });
    return out;
  }

  async function findReplaceOffice(buffer, ext, options) {
    var opts = options || {};
    var pairs = (opts.pairs || []).filter(function (p) { return p && p.find; });
    if (!pairs.length) throw new Error('Chưa có cặp Tìm/Thay hợp lệ.');
    var ropts = { caseSensitive: !!opts.caseSensitive, wholeWord: !!opts.wholeWord };
    var zip = await getZip(buffer), fileNames = names(zip);
    var targets = [];
    if (ext === 'docx' || ext === 'docm') targets = wordTargets(fileNames, !!opts.includeHeaders);
    else if (ext === 'xlsx' || ext === 'xlsm') targets = excelTargets(fileNames);
    else if (ext === 'pptx' || ext === 'pptm') targets = pptTargets(fileNames, !!opts.includeHeaders);
    else throw new Error('Định dạng không hỗ trợ: ' + ext);
    var perPair = pairs.map(function () { return 0; });
    var res = await processXmlTargets(zip, targets, pairs, ropts, function (pi) { perPair[pi]++; });
    var relsRes = { changed: false, links: 0, touched: [] };
    if (opts.includeRels) relsRes = await processRelsTargets(zip, fileNames, pairs, ropts);
    var warnings = [];
    if (fileNames.some(function (n) { return /^_xmlsignatures\//i.test(n); })) {
      warnings.push('File có chữ ký số — thay thế có thể làm mất hiệu lực chữ ký gốc.');
    }
    if (!res.changed.length && !relsRes.changed) return { changed: false, count: 0, relsCount: 0, blob: null, warnings: warnings, perPair: perPair };
    var xmlErrors = [];
    var allXml = fileNames.filter(function (n) { return /\.(xml|rels)$/i.test(n); });
    for (var xi = 0; xi < allXml.length; xi++) {
      var xp = allXml[xi], errs = parserErrors(await read(zip, xp));
      if (errs.length) xmlErrors.push(xp);
    }
    if (xmlErrors.length) throw new Error('Một số XML bị lỗi sau thay thế: ' + xmlErrors.join(', '));
    var blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { changed: true, count: res.count, relsCount: relsRes.links, blob: blob, warnings: warnings, perPair: perPair, touched: res.touched.concat(relsRes.touched) };
  }

  /* ---------------- Audit ---------------- */

  function stripTags(s) { return String(s || '').replace(/<[^>]+>/g, ''); }
  function coreProps(xml) {
    function grab(tag) {
      var m = new RegExp('<(?:\\w+:)?' + tag + '\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?' + tag + '\\s*>', 'i').exec(xml || '');
      return m ? decodeXmlEntities(stripTags(m[1])).trim() : '';
    }
    return { author: grab('creator'), lastBy: grab('lastModifiedBy'), modified: grab('modified') };
  }

  async function auditOne(buffer, fileName) {
    var ext = extOf(fileName), row = {
      name: fileName, type: TYPE_LABEL[ext] || ext.toUpperCase(), sizeKB: Math.round(buffer.byteLength / 102.4) / 10,
      crypto: '—', macro: '—', activeX: '—', extLinks: '—', extHyper: '—', signature: '—', markFinal: '—',
      sheets: '—', hiddenSheets: '—', cellXfs: '—', formulaErrors: '—', track: '—', comments: '—',
      watermark: '—', hiddenSlides: '—', fontKB: '—', author: '—', lastBy: '—', modified: '—', xmlStatus: '—', note: ''
    };
    var kind = sniffKind(buffer);
    if (kind === 'ole2') {
      var cls = classifyOle2Light(buffer);
      row.crypto = cls.kind === 'encrypted' ? 'Có (mã hóa)' : cls.kind === 'legacy' ? 'OLE2 cũ' : 'OLE2';
      row.note = cls.note;
      row.xmlStatus = 'Bỏ qua';
      return row;
    }
    if (kind !== 'zip') { row.note = 'Không phải file Office/ZIP.'; row.xmlStatus = 'Bỏ qua'; return row; }
    if (!ACCEPTED_EXT[ext]) { row.note = 'Phần mở rộng ngoài phạm vi hỗ trợ.'; }
    var zip;
    try { zip = await getZip(buffer); }
    catch (e) { row.note = 'Lỗi đọc ZIP: ' + (e && e.message || 'hỏng'); row.xmlStatus = 'Lỗi'; return row; }

    var ins = null;
    try { ins = await (root.OfficeSanitize ? root.OfficeSanitize.inspectSanitizeTargets(buffer) : Promise.resolve(null)); }
    catch (e) { row.note = 'Lỗi kiểm tra nội dung.'; }
    if (ins) {
      row.macro = ins.macros.length ? 'Có (' + ins.macros.length + ')' : 'Không';
      row.activeX = (ins.activeX.length + ins.ctrlProps.length) ? (ins.activeX.length + ins.ctrlProps.length) : '0';
      row.extLinks = ins.externalLinks + ins.connections + ins.queryTables || '0';
      row.extHyper = ins.externalTargets.length || '0';
      row.signature = ins.digitalSignature ? 'Có' : 'Không';
      row.markFinal = ins.markAsFinal ? 'Có' : 'Không';
      row.comments = ins.comments || '0';
      row.watermark = ins.watermarks.length || '0';
      row.hiddenSlides = ins.hiddenSlides || '0';
      row.fontKB = ins.embeddedFontBytes ? Math.round(ins.embeddedFontBytes / 102.4) / 10 : '0';
      row.track = (ins.insertions + ins.deletions + ins.trackRevisions) || '0';
    }
    if ((ext === 'xlsx' || ext === 'xlsm') && root.OfficeRepair) {
      try {
        var wbXml = await read(zip, 'xl/workbook.xml'), wbRels = await read(zip, 'xl/_rels/workbook.xml.rels');
        if (root.OfficeUnlock && root.OfficeUnlock.parseSheets) {
          var sheets = root.OfficeUnlock.parseSheets(wbXml, wbRels);
          row.sheets = sheets.length;
          row.hiddenSheets = sheets.filter(function (s) { return s.state && s.state !== 'visible'; }).length;
        }
        var bloat = await root.OfficeRepair.analyzeBloat(buffer);
        row.cellXfs = bloat.cellXfs;
        var errs = await root.OfficeRepair.scanExcelErrors(buffer);
        row.formulaErrors = errs.length;
      } catch (e) { row.note = (row.note ? row.note + '; ' : '') + 'Lỗi phân tích Excel.'; }
    }
    var core = await read(zip, 'docProps/core.xml');
    if (core) { var p = coreProps(core); row.author = p.author || '—'; row.lastBy = p.lastBy || '—'; row.modified = p.modified || '—'; }
    var xmlFiles = names(zip).filter(function (n) { return /\.(xml|rels)$/i.test(n); });
    var bad = 0;
    for (var i = 0; i < xmlFiles.length; i++) if (parserErrors(await read(zip, xmlFiles[i])).length) bad++;
    row.xmlStatus = bad ? 'Lỗi ' + bad + '/' + xmlFiles.length : 'OK (' + xmlFiles.length + ')';
    if (bad) row.note = (row.note ? row.note + '; ' : '') + 'Có XML không hợp lệ.';
    return row;
  }

  /* ---------------- Batch drivers ---------------- */

  function makeHooks(hooks) { return hooks || {}; }

  async function batchFindReplace(files, options, hooks) {
    hooks = makeHooks(hooks);
    var results = [], total = files.length;
    for (var i = 0; i < total; i++) {
      if (hooks.signal && hooks.signal.aborted) {
        results.push({ name: files[i].name, ok: false, skipped: true, error: 'Đã hủy.' });
        continue;
      }
      var f = files[i], ext = extOf(f.name);
      if (!ACCEPTED_EXT[ext]) {
        results.push({ name: f.name, ok: false, error: 'Phần mở rộng không hỗ trợ.' });
      } else {
        try {
          var kind = sniffKind(f.buffer);
          if (kind === 'ole2') {
            var cls = classifyOle2Light(f.buffer);
            results.push({ name: f.name, ok: false, error: cls.note });
          } else {
            var r = await findReplaceOffice(f.buffer, ext, options);
            results.push({ name: f.name, ok: true, changed: r.changed, count: r.count, relsCount: r.relsCount || 0, blob: r.blob, ext: ext, warnings: r.warnings || [], perPair: r.perPair || [] });
          }
        } catch (e) {
          results.push({ name: f.name, ok: false, error: (e && e.message) || 'Lỗi không xác định.' });
        }
      }
      if (hooks.onFile) { try { hooks.onFile(results[results.length - 1], i, total); } catch (_) {} }
      if (hooks.onProgress) { try { hooks.onProgress(i + 1, total); } catch (_) {} }
    }
    return results;
  }

  async function batchAuditOffice(files, hooks) {
    hooks = makeHooks(hooks);
    var rows = [], total = files.length;
    for (var i = 0; i < total; i++) {
      if (hooks.signal && hooks.signal.aborted) { rows.push({ name: files[i].name, note: 'Đã hủy.', xmlStatus: '—' }); continue; }
      var f = files[i];
      try {
        var buf = f.buffer instanceof ArrayBuffer ? f.buffer : await f.buffer.arrayBuffer();
        rows.push(await auditOne(buf, f.name));
      } catch (e) {
        rows.push({ name: f.name, type: extOf(f.name).toUpperCase(), sizeKB: Math.round((f.buffer ? f.buffer.byteLength : 0) / 102.4) / 10, crypto: '—', macro: '—', activeX: '—', extLinks: '—', extHyper: '—', signature: '—', markFinal: '—', sheets: '—', hiddenSheets: '—', cellXfs: '—', formulaErrors: '—', track: '—', comments: '—', watermark: '—', hiddenSlides: '—', fontKB: '—', author: '—', lastBy: '—', modified: '—', xmlStatus: 'Lỗi', note: (e && e.message) || 'Lỗi không xác định.' });
      }
      if (hooks.onFile) { try { hooks.onFile(rows[rows.length - 1], i, total); } catch (_) {} }
      if (hooks.onProgress) { try { hooks.onProgress(i + 1, total); } catch (_) {} }
    }
    return rows;
  }

  var AUDIT_COLUMNS = ['name', 'type', 'sizeKB', 'crypto', 'macro', 'activeX', 'extLinks', 'extHyper', 'signature', 'markFinal', 'sheets', 'hiddenSheets', 'cellXfs', 'formulaErrors', 'track', 'comments', 'watermark', 'hiddenSlides', 'fontKB', 'author', 'lastBy', 'modified', 'xmlStatus', 'note'];
  var AUDIT_HEADER = ['Tên file', 'Loại', 'Dung lượng (KB)', 'Mã hóa/Mật khẩu', 'Macro', 'ActiveX/CtrlProps', 'External Links', 'Hyperlink ngoài', 'Chữ ký số', 'Mark as Final', 'Số sheet', 'Sheet ẩn', 'Số cellXfs', 'Lỗi công thức', 'Track Changes', 'Comments', 'Watermark Word', 'Slide ẩn', 'Font nhúng (KB)', 'Tác giả', 'Người sửa cuối', 'Ngày sửa', 'Trạng thái XML', 'Ghi chú'];

  return {
    batchFindReplace: batchFindReplace,
    batchAuditOffice: batchAuditOffice,
    findReplaceOffice: findReplaceOffice,
    auditOne: auditOne,
    sniffKind: sniffKind,
    ACCEPTED_EXT: ACCEPTED_EXT,
    AUDIT_COLUMNS: AUDIT_COLUMNS,
    AUDIT_HEADER: AUDIT_HEADER
  };
});
