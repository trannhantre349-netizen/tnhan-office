/* Xử lý OOXML thuần chuỗi/JSZip; không phụ thuộc DOM UI và không tuần tự hóa XML. */
(function (root, factory) {
  'use strict';
  var api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  if (root) root.OfficeRepair = api;
}(typeof self !== 'undefined' ? self : (typeof globalThis !== 'undefined' ? globalThis : this), function () {
  'use strict';

  var XML_MIME = 'application/xml';
  var COMMON_DEFAULTS = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', xml: 'application/xml', rels: 'application/vnd.openxmlformats-package.relationships+xml' };
  function extOf(name) { var m = /\.([^.]+)$/.exec(String(name || '')); return m ? m[1].toLowerCase() : ''; }
  function textOf(zip, path) { return zip.file(path) ? zip.file(path).async('string') : Promise.resolve(''); }
  function loadZip(source) {
    if (typeof JSZip === 'undefined') return Promise.reject(new Error('Thiếu JSZip.'));
    return JSZip.loadAsync(source, { checkCRC32: false });
  }
  function decodeEntities(s) { return String(s).replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&').replace(/&#(\d+);/g, function (_, n) { return String.fromCodePoint(Number(n)); }).replace(/&#x([0-9a-f]+);/gi, function (_, n) { return String.fromCodePoint(parseInt(n, 16)); }); }
  function xmlOk(xml) {
    if (typeof DOMParser === 'undefined') return true;
    var doc = new DOMParser().parseFromString(String(xml), 'application/xml');
    return !doc.getElementsByTagName('parsererror').length;
  }
  function cleanAmp(xml) { return xml.replace(/&(?!(?:amp|lt|gt|quot|apos|#\d+|#x[\da-fA-F]+);)/g, '&amp;'); }
  function escapeAttr(s) { return String(s).replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;'); }
  function attr(tag, name) { var re = new RegExp('(?:^|\\s)' + name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*=\\s*(["\'])(.*?)\\1', 'i'), m = re.exec(tag); return m ? decodeEntities(m[2]) : ''; }
  function setAttr(tag, name, value) {
    var re = new RegExp('((?:^|\\s)' + name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*=\\s*)(["\'])(.*?)\\2', 'i');
    if (re.test(tag)) return tag.replace(re, '$1"' + escapeAttr(value) + '"');
    return tag.replace(/\s*\/?\s*>$/, function (tail) { return ' ' + name + '="' + escapeAttr(value) + '"' + tail; });
  }
  function colNumber(value) { var n = 0, s = String(value).toUpperCase(); for (var i = 0; i < s.length; i++) { var c = s.charCodeAt(i) - 64; if (c < 1 || c > 26) return 0; n = n * 26 + c; } return n <= 16384 ? n : 0; }
  function colName(n) { var out = ''; while (n > 0) { var r = (n - 1) % 26; out = String.fromCharCode(65 + r) + out; n = Math.floor((n - 1) / 26); } return out; }
  function cellPos(ref) { var m = /^\$?([A-Z]{1,3})\$?(\d+)$/i.exec(String(ref || '')); return m ? { col: colNumber(m[1]), row: Number(m[2]) } : null; }
  function includeRange(ref, bounds) { String(ref || '').split(/[ ,]+/).forEach(function (part) { var a = part.split(':'); var p = cellPos(a[0]), q = cellPos(a[a.length - 1]); if (p) { bounds.row = Math.max(bounds.row, p.row); bounds.col = Math.max(bounds.col, p.col); } if (q) { bounds.row = Math.max(bounds.row, q.row); bounds.col = Math.max(bounds.col, q.col); } }); }
  function refsIn(xml, element, bounds) { var re = new RegExp('<(?:[\\w.-]+:)?' + element + '\\b[^>]*\\bref\\s*=\\s*(["\'])(.*?)\\1[^>]*>', 'gi'), m; while ((m = re.exec(xml))) includeRange(decodeEntities(m[2]), bounds); }
  function normalizePath(path) { var parts = []; String(path).replace(/\\/g, '/').split('/').forEach(function (p) { if (!p || p === '.') return; if (p === '..') parts.pop(); else parts.push(p); }); return parts.join('/'); }
  function resolveRel(sourcePart, target) { if (!target || target.charAt(0) === '#') return ''; if (target.charAt(0) === '/') return normalizePath(target.slice(1)); var base = sourcePart ? sourcePart.slice(0, sourcePart.lastIndexOf('/') + 1) : ''; return normalizePath(base + target.split('#')[0]); }
  function sourceForRels(path) { if (path === '_rels/.rels') return ''; return path.replace(/(^|\/)\_rels\//, '$1').replace(/\.rels$/i, ''); }
  async function worksheetPaths(zip) {
    var workbook = await textOf(zip, 'xl/workbook.xml'), rels = await textOf(zip, 'xl/_rels/workbook.xml.rels');
    var relationMap = Object.create(null), m, relRe = /<(?:\w+:)?Relationship\b[^>]*>/gi;
    while ((m = relRe.exec(rels))) relationMap[attr(m[0], 'Id')] = resolveRel('xl/workbook.xml', attr(m[0], 'Target'));
    var out = [], sheetRe = /<(?:\w+:)?sheet\b[^>]*>/gi;
    while ((m = sheetRe.exec(workbook))) { var rid = attr(m[0], 'r:id') || attr(m[0], 'id'), path = relationMap[rid]; if (path && zip.file(path)) out.push({ name: attr(m[0], 'name') || path, path: path }); }
    return out;
  }
  async function protectedBounds(zip, sheetPath, xml) {
    var b = { row: 0, col: 0 };
    ['mergeCell', 'autoFilter', 'dataValidation', 'conditionalFormatting', 'hyperlink'].forEach(function (tag) { refsIn(xml, tag, b); });
    var dir = sheetPath.slice(0, sheetPath.lastIndexOf('/') + 1), base = sheetPath.slice(sheetPath.lastIndexOf('/') + 1), relPath = dir + '_rels/' + base + '.rels';
    var sheetRels = await textOf(zip, relPath), ids = Object.create(null), m, rr = /<(?:\w+:)?Relationship\b[^>]*>/gi;
    while ((m = rr.exec(sheetRels))) ids[attr(m[0], 'Id')] = resolveRel(sheetPath, attr(m[0], 'Target'));
    var partRe = /<(?:\w+:)?tablePart\b[^>]*>/gi;
    while ((m = partRe.exec(xml))) { var tablePath = ids[attr(m[0], 'r:id') || attr(m[0], 'id')]; if (tablePath) refsIn(await textOf(zip, tablePath), 'table', b); }
    return b;
  }
  function scanSheet(xml) {
    var cells = [], rowCount = 0, re = /<(?:\w+:)?row\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?row\s*>)/gi, m;
    while ((m = re.exec(xml))) {
      rowCount++;
      var tagEnd = m[0].indexOf('>'), rowTag = m[0].slice(0, tagEnd + 1), rowNum = Number(attr(rowTag, 'r')) || 0;
      var cRe = /<(?:\w+:)?c\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?c\s*>)/gi, c;
      while ((c = cRe.exec(m[0]))) {
        var cEnd = c[0].indexOf('>'), cTag = c[0].slice(0, cEnd + 1), pos = cellPos(attr(cTag, 'r'));
        if (!pos && rowNum) { var sequential = cRe.lastIndex; pos = { row: rowNum, col: cells.filter(function (x) { return x.row === rowNum; }).length + 1 }; cRe.lastIndex = sequential; }
        if (pos) cells.push({ row: pos.row, col: pos.col, ref: attr(cTag, 'r'), xml: c[0], meaningful: /<(?:\w+:)?(?:v|f|is)\b[^>]*>[\s\S]*?\S[\s\S]*?<\/(?:\w+:)?(?:v|f|is)\s*>|<(?:\w+:)?f\b[^>]*\/?\s*>/i.test(c[0]) });
      }
    }
    return { cells: cells, rowCount: rowCount };
  }
  function dimension(xml) { var m = /<(?:\w+:)?dimension\b[^>]*\bref\s*=\s*(["'])(.*?)\1[^>]*\/?\s*>/i.exec(xml); return m ? m[2] : ''; }
  function replaceDimension(xml, ref) {
    var re = /<(?:\w+:)?dimension\b[^>]*\bref\s*=\s*(["'])(.*?)\1[^>]*\/?\s*>/i;
    if (re.test(xml)) return xml.replace(re, function (tag) { return setAttr(tag, 'ref', ref); });
    return xml.replace(/<(?:\w+:)?worksheet\b[^>]*>/i, function (tag) { return tag + '<dimension ref="' + ref + '"/>'; });
  }
  async function analyzeBloat(source, options) {
    var zip = source && source.file ? source : await loadZip(source), sheets = await worksheetPaths(zip), reports = [];
    for (var i = 0; i < sheets.length; i++) {
      var xml = await textOf(zip, sheets[i].path), scan = scanSheet(xml), bounds = await protectedBounds(zip, sheets[i].path, xml), lastRow = 0, lastCol = 0;
      scan.cells.forEach(function (cell) { if (cell.meaningful) { lastRow = Math.max(lastRow, cell.row); lastCol = Math.max(lastCol, cell.col); } });
      lastRow = Math.max(lastRow, bounds.row); lastCol = Math.max(lastCol, bounds.col);
      reports.push({ name: sheets[i].name, path: sheets[i].path, oldDimension: dimension(xml), newDimension: 'A1:' + colName(lastCol || 1) + (lastRow || 1), oldLastRow: scan.cells.reduce(function (n, c) { return Math.max(n, c.row); }, 0), newLastRow: lastRow, oldLastCol: colName(scan.cells.reduce(function (n, c) { return Math.max(n, c.col); }, 0)), newLastCol: colName(lastCol || 1), rowsBefore: scan.rowCount, rowsRemoved: 0, cellsRemoved: 0, bounds: bounds });
    }
    var styles = await textOf(zip, 'xl/styles.xml'), xfsBlock = /<(?:\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs\s*>/i.exec(styles), fontsBlock = /<(?:\w+:)?fonts\b[^>]*>([\s\S]*?)<\/(?:\w+:)?fonts\s*>/i.exec(styles), xfs = xfsBlock ? (xfsBlock[1].match(/<(?:\w+:)?xf\b/g) || []).length : 0, fonts = fontsBlock ? (fontsBlock[1].match(/<(?:\w+:)?font\b/g) || []).length : 0;
    return { zip: zip, sheets: reports, cellXfs: xfs, fonts: fonts, styleWarning: xfs > 5000 };
  }
  async function trimExcelBloat(source, options) {
    options = options || {}; var result = await analyzeBloat(source), zip = result.zip;
    for (var i = 0; i < result.sheets.length; i++) {
      var report = result.sheets[i], xml = await textOf(zip, report.path), rowRe = /<(?:\w+:)?row\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?row\s*>)/gi;
      var output = xml.replace(rowRe, function (rowXml) {
        var tagEnd = rowXml.indexOf('>'), rowTag = rowXml.slice(0, tagEnd + 1), rowNum = Number(attr(rowTag, 'r')) || 0;
        var cleaned = rowXml.replace(/<(?:\w+:)?c\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?c\s*>)/gi, function (cellXml) {
          var cTag = cellXml.slice(0, cellXml.indexOf('>')), pos = cellPos(attr(cTag, 'r'));
          var meaningful = /<(?:\w+:)?(?:v|f|is)\b[^>]*>[\s\S]*?\S[\s\S]*?<\/(?:\w+:)?(?:v|f|is)\s*>|<(?:\w+:)?f\b[^>]*\/?\s*>/i.test(cellXml);
          if (pos && !meaningful && (pos.row > report.newLastRow || pos.col > colNumber(report.newLastCol))) { report.cellsRemoved++; return ''; }
          return cellXml;
        });
        var cellsLeft = /<(?:\w+:)?c\b/i.test(cleaned);
        if (rowNum > report.newLastRow && !cellsLeft && !/<(?:\w+:)?(?:extLst|phoneticPr)\b/i.test(cleaned)) { report.rowsRemoved++; return ''; }
        return cleaned;
      });
      output = replaceDimension(output, report.newDimension); report.rowsAfter = report.rowsBefore - report.rowsRemoved;
      if (!xmlOk(output)) throw new Error('XML lỗi sau khi dọn sheet ' + report.name + '.'); zip.file(report.path, output);
    }
    if (options.removeCalcChain !== false) await removeCalcChain(zip);
    if (options.removeRefNames || options.removePrintArea) await removeRefNames(zip, !!options.removePrintArea);
    result.blob = await zip.generateAsync({ type: 'blob', mimeType: XML_MIME }); result.report = result.sheets;
    if (options.dedupeStyles) { var deduped = await dedupeExcelStyles(result.blob); result.blob = deduped.blob; result.styleCounts = deduped; }
    if (options.unhide) { var unhidden = await unhideExcelRowsCols(result.blob); result.blob = unhidden.blob; result.unhidden = unhidden; }
    return result;
  }
  function block(xml, name) { var re = new RegExp('<(?:\\w+:)?' + name + '\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?' + name + '\\s*>', 'i'), m = re.exec(xml); return m ? { all: m[0], inner: m[1], start: m.index } : null; }
  function items(inner, name) { return inner.match(new RegExp('<(?:\\w+:)?' + name + '\\b[^>]*(?:\\/>|>[\\s\\S]*?</(?:\\w+:)?' + name + '\\s*>)', 'gi')) || []; }
  function canonical(xml) { return xml.replace(/>\s+</g, '><').replace(/\s+/g, ' ').trim(); }
  function replaceBlock(xml, name, values) { var b = block(xml, name); if (!b) return xml; var count = values.length, replacement = b.all.replace(/^(<[^>]+\bcount\s*=\s*["'])\d+(["'][^>]*>)[\s\S]*?(<\/(?:\w+:)?[^>]+>)$/i, '$1' + count + '$2' + values.join('') + '$3'); return xml.slice(0, b.start) + replacement + xml.slice(b.start + b.all.length); }
  async function dedupeExcelStyles(source) {
    var zip = await loadZip(source), path = 'xl/styles.xml', xml = await textOf(zip, path); if (!xml) throw new Error('Không tìm thấy xl/styles.xml.');
    var before = {}, maps = {}, names = ['numFmts','fonts','fills','borders','cellXfs'];
    names.forEach(function (name) { var b = block(xml, name); before[name] = b ? items(b.inner, name === 'numFmts' ? 'numFmt' : name === 'fonts' ? 'font' : name === 'fills' ? 'fill' : name === 'borders' ? 'border' : 'xf').length : 0; });
    function dedupe(name, itemName, keyFn, start) {
      var b = block(xml, name); if (!b) { maps[name] = {}; return; }
      var list = items(b.inner, itemName), kept = [], map = {}, seen = Object.create(null);
      list.forEach(function (item, ix) { var id = name === 'numFmts' ? Number(attr(item,'numFmtId')) : ix, key = keyFn(item, ix); if (ix < start) { map[id] = id; kept.push(item); seen[key] = kept.length - 1; } else if (Object.prototype.hasOwnProperty.call(seen, key)) map[id] = Number(attr(kept[seen[key]],'numFmtId')); else { map[id] = name === 'numFmts' ? id : kept.length; seen[key] = kept.length; kept.push(item); } });
      xml = replaceBlock(xml, name, kept); maps[name] = map;
    }
    dedupe('numFmts','numFmt',function (x, i) { var id = Number(attr(x, 'numFmtId')); return id >= 164 ? attr(x,'formatCode') : 'builtin:' + id + ':' + i; },0);
    dedupe('fonts','font',canonical,1); dedupe('fills','fill',canonical,2); dedupe('borders','border',canonical,1);
    ['cellStyleXfs','cellXfs'].forEach(function (name) { var b = block(xml,name); if (!b) return; var mapped = items(b.inner,'xf').map(function (item) { return item.replace(/\b(numFmtId|fontId|fillId|borderId)="(\d+)"/g,function (all,key,id) { var kind={numFmtId:'numFmts',fontId:'fonts',fillId:'fills',borderId:'borders'}[key], map=maps[kind]; return key+'="'+(map && map[id] !== undefined ? map[id] : id)+'"'; }); }); if (name==='cellXfs') { var seen=Object.create(null), out=[], remap={}; mapped.forEach(function(item,ix){var key=canonical(item); if(ix===0||seen[key]===undefined){seen[key]=out.length;remap[ix]=out.length;out.push(item);}else remap[ix]=seen[key];}); maps.cellXfs=remap; mapped=out; } xml=replaceBlock(xml,name,mapped); });
    var sheetPaths = Object.keys(zip.files).filter(function (n) { return /^xl\/worksheets\/sheet[^/]+\.xml$/i.test(n); }), changed=[];
    for (var i=0;i<sheetPaths.length;i++) { var sx=await textOf(zip,sheetPaths[i]), next=sx.replace(/<(?:\w+:)?(?:c|row)\b[^>]*>/gi,function(tag){ return tag.replace(/\bs="(\d+)"/g,function(a,id){return 's="'+(maps.cellXfs[id]===undefined?id:maps.cellXfs[id])+'"';}); }).replace(/<(?:\w+:)?col\b[^>]*>/gi,function(tag){return tag.replace(/\bstyle="(\d+)"/g,function(a,id){return 'style="'+(maps.cellXfs[id]===undefined?id:maps.cellXfs[id])+'"';});}); if(!xmlOk(next)) throw new Error('XML sheet không hợp lệ: '+sheetPaths[i]); zip.file(sheetPaths[i],next); changed.push(sheetPaths[i]); }
    if(!xmlOk(xml)) throw new Error('styles.xml không hợp lệ sau khi gộp.'); zip.file(path,xml);
    var after={}; names.forEach(function(name){var b=block(xml,name);after[name]=b?items(b.inner,name==='numFmts'?'numFmt':name==='fonts'?'font':name==='fills'?'fill':name==='borders'?'border':'xf').length:0;});
    return {blob:await zip.generateAsync({type:'blob',mimeType:XML_MIME}),before:before,after:after,stylesXml:xml,sheets:changed};
  }
  async function unhideExcelRowsCols(source) {
    var zip=await loadZip(source), rows=0, cols=0, filters=0, paths=Object.keys(zip.files).filter(function(n){return /^xl\/worksheets\/sheet[^/]+\.xml$/i.test(n);});
    for(var i=0;i<paths.length;i++){var xml=await textOf(zip,paths[i]);xml=xml.replace(/<(?:\w+:)?row\b[^>]*>/gi,function(tag){if(/\bhidden\s*=\s*(["'])(?:1|true)\1/i.test(tag)){rows++;return tag.replace(/\s+hidden\s*=\s*(["'])(?:1|true)\1/i,'');}return tag;}).replace(/<(?:\w+:)?col\b[^>]*>/gi,function(tag){if(/\bhidden\s*=\s*(["'])(?:1|true)\1/i.test(tag)){cols++;return tag.replace(/\s+hidden\s*=\s*(["'])(?:1|true)\1/i,'');}return tag;}).replace(/<(?:\w+:)?autoFilter\b[^>]*>[\s\S]*?<\/(?:\w+:)?autoFilter\s*>/gi,function(tag){return tag.replace(/<(?:\w+:)?filterColumn\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?filterColumn\s*>)/gi,function(){filters++;return '';});});if(!xmlOk(xml))throw new Error('XML sheet không hợp lệ: '+paths[i]);zip.file(paths[i],xml);}
    return {blob:await zip.generateAsync({type:'blob',mimeType:XML_MIME}),rows:rows,columns:cols,filters:filters};
  }
  async function deleteHiddenExcelParts(source, options) {
    options = options || {};
    var zip = await loadZip(source), changed = [], report = { sheetsRemoved: 0, sheetsSkipped: 0, rowsRemoved: 0, rowsSkipped: 0, note: '' };
    var wbPath = 'xl/workbook.xml', relsPath = 'xl/_rels/workbook.xml.rels';
    var wbXml = await textOf(zip, wbPath), relsXml = await textOf(zip, relsPath);
    if (!wbXml || !relsXml) {
      report.note = 'Không phải workbook Excel — bỏ qua xóa phần ẩn.';
      return { blob: await zip.generateAsync({ type: 'blob', mimeType: XML_MIME }), changed: changed, report: report };
    }
    var sheetTags = [], sm, sheetRe = /<(?:\w+:)?sheet\b[^>]*\/?>/gi;
    while ((sm = sheetRe.exec(wbXml))) {
      sheetTags.push({ tag: sm[0], pos: sm.index, ordinal: sheetTags.length, name: attr(sm[0], 'name') || '', state: (attr(sm[0], 'state') || 'visible').toLowerCase(), rid: attr(sm[0], 'r:id') || attr(sm[0], 'id') || '' });
    }
    var removedOrdinals = {}, removedCountBelow = function (idx) { var n = 0; for (var k in removedOrdinals) if (Number(k) < idx) n++; return n; };
    if (options.deleteHiddenSheets) {
      var hidden = sheetTags.filter(function (s) { return s.state !== 'visible'; });
      var visibleLeft = sheetTags.length - hidden.length;
      if (hidden.length && visibleLeft < 1) {
        report.sheetsSkipped = hidden.length;
        report.note = 'Bỏ qua xóa sheet ẩn: workbook cần còn ít nhất 1 sheet hiển thị.';
      } else if (hidden.length) {
        var relMap = Object.create(null), rmm, relRe = /<(?:\w+:)?Relationship\b[^>]*\/?>/gi;
        while ((rmm = relRe.exec(relsXml))) relMap[attr(rmm[0], 'Id')] = rmm[0];
        var relsOut = relsXml;
        hidden.forEach(function (s) {
          removedOrdinals[s.ordinal] = true;
          var relTag = relMap[s.rid];
          var target = relTag ? attr(relTag, 'Target') : '';
          var sheetPath = target ? resolveRel('xl/workbook.xml', target) : '';
          if (relTag) relsOut = relsOut.replace(relTag, '');
          if (sheetPath && zip.file(sheetPath)) {
            zip.remove(sheetPath);
            var sRels = sheetPath.replace(/^(.*)\/([^/]+)$/, '$1/_rels/$2.rels');
            if (zip.file(sRels)) zip.remove(sRels);
            var types = '[Content_Types].xml', tXml = null;
            report.sheetsRemoved++;
            changed.push('Đã xóa sheet ẩn: ' + (s.name || sheetPath));
            removedOrdinals['path:' + sheetPath] = true;
          } else if (sheetPath) {
            report.sheetsRemoved++;
            changed.push('Đã gỡ tham chiếu sheet ẩn: ' + (s.name || s.rid));
          } else {
            report.sheetsSkipped++;
          }
        });
        // gỡ thẻ <sheet> khỏi workbook.xml (duyệt ngược theo vị trí)
        var wbOut = wbXml;
        var toRemove = sheetTags.filter(function (s) { return removedOrdinals[s.ordinal]; }).sort(function (a, b) { return b.pos - a.pos; });
        toRemove.forEach(function (s) { wbOut = wbOut.slice(0, s.pos) + wbOut.slice(s.pos + s.tag.length); });
        // definedName: xóa mục localSheetId trỏ sheet bị xóa, dịch lại chỉ số các sheet sau
        wbOut = wbOut.replace(/<(?:\w+:)?definedName\b[^>]*>[\s\S]*?<\/(?:\w+:)?definedName\s*>/gi, function (tag) {
          var lm = /\blocalSheetId\s*=\s*(["'])(\d+)\1/i.exec(tag);
          if (!lm) return tag;
          var idx = Number(lm[2]);
          if (removedOrdinals[idx]) return '';
          var ni = idx - removedCountBelow(idx);
          return ni === idx ? tag : tag.replace(lm[0], 'localSheetId="' + ni + '"');
        });
        if (!xmlOk(wbOut)) throw new Error('workbook.xml không hợp lệ sau khi xóa sheet ẩn.');
        wbXml = wbOut;
        if (relsOut !== relsXml) { relsXml = relsOut; if (!xmlOk(relsXml)) throw new Error('workbook.xml.rels không hợp lệ sau khi xóa sheet ẩn.'); }
        zip.file(wbPath, wbXml); zip.file(relsPath, relsXml);
        // gỡ Override Content Types cho sheet đã xóa
        var typesXml = await textOf(zip, '[Content_Types].xml');
        if (typesXml) {
          var nextTypes = typesXml;
          Object.keys(removedOrdinals).forEach(function (k) {
            if (k.indexOf('path:') !== 0) return;
            var p = k.slice(5);
            nextTypes = nextTypes.replace(new RegExp('<(?:\\w+:)?Override\\b(?=[^>]*\\bPartName\\s*=\\s*(["\'])\\/' + p.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\1)[^>]*\\/?\\s*>', 'gi'), '');
          });
          if (nextTypes !== typesXml) { zip.file('[Content_Types].xml', nextTypes); changed.push('Đã cập nhật [Content_Types].xml'); }
        }
        if (zip.file('xl/calcChain.xml')) { await removeCalcChain(zip); changed.push('Đã gỡ xl/calcChain.xml do thay đổi sheet'); }
      }
    }
    if (options.deleteHiddenRows) {
      var sheets = await worksheetPaths(zip);
      for (var si = 0; si < sheets.length; si++) {
        var sp = sheets[si].path, sx = await textOf(zip, sp);
        if (!sx) continue;
        var mergeRows = [];
        sx.replace(/<(?:\w+:)?mergeCell\b[^>]*\bref\s*=\s*(["'])(.*?)\1[^>]*>/gi, function (m, _q, ref) {
          var parts = String(ref).split(':');
          var nums = [];
          parts.forEach(function (p) { var r = /\d+/.exec(p); if (r) nums.push(Number(r[0])); });
          if (nums.length >= 2) mergeRows.push({ r1: Math.min(nums[0], nums[1]), r2: Math.max(nums[0], nums[1]) });
          return m;
        });
        var before = report.rowsRemoved + report.rowsSkipped;
        var nextSx = sx.replace(/<(?:\w+:)?row\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?row\s*>)/gi, function (rowXml) {
          var tagEnd = rowXml.indexOf('>'), rowTag = rowXml.slice(0, tagEnd + 1);
          if (!/\bhidden\s*=\s*(["'])(?:1|true)\1/i.test(rowTag)) return rowXml;
          var rowNum = Number(attr(rowTag, 'r')) || 0;
          var inMerge = mergeRows.some(function (mr) { return rowNum >= mr.r1 && rowNum <= mr.r2; });
          if (inMerge) { report.rowsSkipped++; return rowXml; }
          report.rowsRemoved++;
          return '';
        });
        if (report.rowsRemoved + report.rowsSkipped > before) {
          if (!xmlOk(nextSx)) throw new Error('XML sheet không hợp lệ sau khi xóa dòng ẩn: ' + sp);
          zip.file(sp, nextSx);
          changed.push('Đã xử lý dòng ẩn trong ' + sheets[si].name);
        }
      }
      if (report.rowsRemoved) changed.push('Đã xóa ' + report.rowsRemoved + ' dòng ẩn' + (report.rowsSkipped ? ', bỏ qua ' + report.rowsSkipped + ' dòng trong vùng gộp ô' : ''));
    }
    var blob = await zip.generateAsync({ type: 'blob', mimeType: XML_MIME });
    return { blob: blob, changed: changed, report: report };
  }
  async function scanExcelErrors(source) {
    var zip=await loadZip(source), sheets=await worksheetPaths(zip), errors=[], tokens=['#REF!','#DIV/0!','#VALUE!','#NAME?','#N/A','#NUM!','#NULL!'];
    for(var i=0;i<sheets.length;i++){var xml=await textOf(zip,sheets[i].path), re=/<(?:\w+:)?c\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?c\s*>)/gi,m;while((m=re.exec(xml))){var tag=m[0], head=tag.slice(0,tag.indexOf('>')), ref=attr(head,'r'), formula=((/<(?:\w+:)?f\b[^>]*>([\s\S]*?)<\/(?:\w+:)?f\s*>/i.exec(tag)||[])[1]||''), val=((/<(?:\w+:)?v\b[^>]*>([\s\S]*?)<\/(?:\w+:)?v\s*>/i.exec(tag)||[])[1]||''), kind=attr(head,'t')==='e'?tokens.find(function(t){return val.indexOf(t)>=0;})||'Lỗi ô':tokens.find(function(t){return val.indexOf(t)>=0||formula.indexOf(t)>=0;});if(kind)errors.push({sheet:sheets[i].name,cell:ref,type:kind,formula:decodeEntities(formula)});}}
    return errors;
  }
  async function cleanExcelRules(source, options) {
    options=options||{};var zip=await loadZip(source),paths=await worksheetPaths(zip),report=[];
    for(var i=0;i<paths.length;i++){var xml=await textOf(zip,paths[i].path),cfRemoved=0,dvRemoved=0;
      if(options.cleanConditionalFormatting||options.deleteAllConditionalFormatting){xml=xml.replace(/<(?:\w+:)?conditionalFormatting\b[^>]*>[\s\S]*?<\/(?:\w+:)?conditionalFormatting\s*>/gi,function(tag){if(options.deleteAllConditionalFormatting||/#REF!/i.test(tag)){cfRemoved++;return '';}return tag;});if(!options.deleteAllConditionalFormatting){var seen=Object.create(null);xml=xml.replace(/<(?:\w+:)?conditionalFormatting\b[^>]*>[\s\S]*?<\/(?:\w+:)?conditionalFormatting\s*>/gi,function(tag){var key=canonical(tag);if(seen[key]){cfRemoved++;return '';}seen[key]=true;return tag;});}}
      if(options.cleanDataValidation)xml=xml.replace(/<(?:\w+:)?dataValidations\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?dataValidations\s*>/gi,function(all,attrs,inner){var rules=inner.match(/<(?:\w+:)?dataValidation\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?dataValidation\s*>)/gi)||[],keep=[],seen=Object.create(null);rules.forEach(function(rule){if(/#REF!/i.test(rule)){dvRemoved++;return;}var key=canonical(rule);if(seen[key]){dvRemoved++;return;}seen[key]=true;keep.push(rule);});if(!keep.length)return '';var tag=all.slice(0,all.indexOf('>')+1).replace(/\bcount\s*=\s*(["'])\d+\1/i,'count="'+keep.length+'"');if(!/\bcount\s*=/.test(tag))tag=tag.replace(/>$/,' count="'+keep.length+'">');return tag+keep.join('')+'</dataValidations>';});
      if(!xmlOk(xml))throw new Error('XML sheet không hợp lệ: '+paths[i].path);zip.file(paths[i].path,xml);report.push({sheet:paths[i].name,conditionalFormatting:cfRemoved,dataValidation:dvRemoved});
    }return {blob:await zip.generateAsync({type:'blob',mimeType:XML_MIME}),report:report};
  }
  async function freezeExcelValues(source, options) {
    options=options||{};var zip=await loadZip(source),paths=await worksheetPaths(zip),frozen=0,skipped=[],skippedNoCache=[],sharedGroups=Object.create(null),sheetData=[];
    for(var i=0;i<paths.length;i++){var xml=await textOf(zip,paths[i].path),cells=[],re=/<(?:\w+:)?c\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?c\s*>/gi,m;while((m=re.exec(xml))){var f=/<(?:\w+:)?f\b([^>]*)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?f\s*>)/i.exec(m[2]);if(!f)continue;var ref=attr(m[1],'r')||'?',si=attr(f[1],'si'),shared=attr(f[1],'t')==='shared';cells.push({start:m.index,end:re.lastIndex,all:m[0],head:m[1],body:m[2],formula:f,ref:ref,si:si,shared:shared,cache:/<(?:\w+:)?v\b[^>]*>[\s\S]*?<\/(?:\w+:)?v\s*>/i.test(m[2]),error:attr(m[1],'t')==='e'});if(shared&&si!==null)(sharedGroups[paths[i].path+':'+si]||(sharedGroups[paths[i].path+':'+si]=[])).push(cells[cells.length-1]);}sheetData.push({path:paths[i].path,name:paths[i].name,xml:xml,cells:cells});}
    Object.keys(sharedGroups).forEach(function(k){var group=sharedGroups[k];if(group.some(function(c){return !c.cache;}))group.forEach(function(c){c.groupMissing=true;});});
    sheetData.forEach(function(s){for(var j=s.cells.length-1;j>=0;j--){var c=s.cells[j],label=s.name+'!'+c.ref;if(c.groupMissing){if(!skippedNoCache.some(function(x){return x===label;}))skippedNoCache.push(label);continue;}if(!c.cache||c.error&&!options.freezeErrors){skipped.push(label);continue;}s.xml=s.xml.slice(0,c.start)+s.xml.slice(c.start,c.end).replace(c.formula[0],'')+s.xml.slice(c.end);frozen++;}if(!xmlOk(s.xml))throw new Error('XML sheet không hợp lệ: '+s.path);zip.file(s.path,s.xml);});
    if(frozen)await removeCalcChain(zip);return {blob:await zip.generateAsync({type:'blob',mimeType:XML_MIME}),frozen:frozen,skipped:skipped,skippedNoCache:skippedNoCache};
  }
  async function removeCalcChain(zip) {
    zip.remove('xl/calcChain.xml');
    var types = await textOf(zip, '[Content_Types].xml');
    if (types) zip.file('[Content_Types].xml', types.replace(/<(?:\w+:)?Override\b(?=[^>]*\bPartName\s*=\s*(["'])\/xl\/calcChain\.xml\1)[^>]*\/?\s*>/gi, ''));
    var rels = await textOf(zip, 'xl/_rels/workbook.xml.rels');
    if (rels) zip.file('xl/_rels/workbook.xml.rels', rels.replace(/<(?:\w+:)?Relationship\b(?=[^>]*\bTarget\s*=\s*(["'])calcChain\.xml\1)[^>]*\/?\s*>/gi, ''));
  }
  async function removeRefNames(zip, removePrintArea) {
    var path = 'xl/workbook.xml', xml = await textOf(zip, path); if (!xml) return;
    xml = xml.replace(/<(?:\w+:)?definedName\b[^>]*>[\s\S]*?<\/(?:\w+:)?definedName\s*>/gi, function (tag) {
      var name = attr(tag.slice(0, tag.indexOf('>')), 'name');
      if (removePrintArea && /^_xlnm\.Print_Area$/i.test(name)) return '';
      if (/#REF!/i.test(tag) && !/^_xlnm\.Print_Area$/i.test(name)) return '';
      return tag;
    }); zip.file(path, xml);
  }
  async function listSheets(source) { var zip = source && source.file ? source : await loadZip(source); return worksheetPaths(zip); }
  function editTag(xml, tagName, fn) {
    var re = new RegExp('<((?:[\\w.-]+:)?' + tagName + ')\\b([^>]*?)(?:\\s*\\/\\s*>|>([\\s\\S]*?)<\\/\\1\\s*>)', 'gi');
    return xml.replace(re, function (whole, full, attrs, body) { var changed = fn(whole, full, attrs, body || ''); return changed === null ? '' : changed; });
  }
  function marginsFor(choice) { if (choice === 'narrow') return { left: '0.25', right: '0.25', top: '0.5', bottom: '0.5', header: '0.2', footer: '0.2' }; if (choice === 'normal') return { left: '0.75', right: '0.75', top: '1', bottom: '1', header: '0.5', footer: '0.5' }; return null; }
  function normalizeWorksheet(xml, options) {
    var rootMatch = /<((?:[\w.-]+:)?worksheet)\b[^>]*>/i.exec(xml), prefix = rootMatch ? (rootMatch[1].indexOf(':') >= 0 ? rootMatch[1].split(':')[0] + ':' : '') : '';
    var pageSetupTag = prefix + 'pageSetup', pageMarginsTag = prefix + 'pageMargins', sheetPrTag = prefix + 'sheetPr', pageSetUpPrTag = prefix + 'pageSetUpPr';
    if (options.fitWidth) {
      if (new RegExp('<' + sheetPrTag + '\\b', 'i').test(xml)) {
        xml = editTag(xml, sheetPrTag, function (whole, full, attrs, body) {
          if (new RegExp('<' + pageSetUpPrTag + '\\b', 'i').test(body)) body = editTag(body, pageSetUpPrTag, function (tag) { return setAttr(setAttr(tag, 'fitToPage', '1'), 'autoPageBreaks', '0'); });
          else body += '<' + pageSetUpPrTag + ' fitToPage="1" autoPageBreaks="0"/>';
          return '<' + full + attrs + '>' + body + '</' + full + '>';
        });
      } else xml = xml.replace(rootMatch[0], rootMatch[0] + '<' + sheetPrTag + '><' + pageSetUpPrTag + ' fitToPage="1" autoPageBreaks="0"/></' + sheetPrTag + '>');
    }
    if (new RegExp('<' + pageSetupTag + '\\b', 'i').test(xml)) {
      xml = editTag(xml, pageSetupTag, function (whole) { var x = setAttr(whole, 'paperSize', '9'); if (options.orientation === 'portrait') x = setAttr(x, 'orientation', 'portrait'); if (options.orientation === 'landscape') x = setAttr(x, 'orientation', 'landscape'); if (options.fitWidth) x = setAttr(setAttr(x, 'fitToWidth', '1'), 'fitToHeight', '0'); return x; });
    } else {
      var setup = '<' + pageSetupTag + ' paperSize="9"' + (options.orientation ? ' orientation="' + options.orientation + '"' : '') + (options.fitWidth ? ' fitToWidth="1" fitToHeight="0"' : '') + '/>';
      var order = [prefix + 'headerFooter', prefix + 'drawing', prefix + 'legacyDrawing', prefix + 'picture', prefix + 'oleObjects', prefix + 'controls', prefix + 'webPublishItems', prefix + 'extLst'];
      var rootClose = xml.search(new RegExp('</' + (rootMatch ? rootMatch[1] : prefix + 'worksheet') + '\\s*>', 'i'));
      var insertAt = rootClose >= 0 ? rootClose : xml.length; order.forEach(function (tag) { var idx = xml.search(new RegExp('<' + tag + '\\b', 'i')); if (idx >= 0) insertAt = Math.min(insertAt, idx); });
      var marginsMatch = new RegExp('<' + pageMarginsTag + '\\b[^>]*(?:\\/\\s*>|>[\\s\\S]*?<\\/' + pageMarginsTag + '\\s*>)', 'i').exec(xml);
      if (marginsMatch) insertAt = marginsMatch.index + marginsMatch[0].length;
      xml = xml.slice(0, insertAt) + setup + xml.slice(insertAt);
    }
    var margins = marginsFor(options.margins);
    if (margins) {
      if (new RegExp('<' + pageMarginsTag + '\\b', 'i').test(xml)) xml = editTag(xml, pageMarginsTag, function (whole) { Object.keys(margins).forEach(function (k) { whole = setAttr(whole, k, margins[k]); }); return whole; });
      else xml = xml.replace(new RegExp('<' + pageSetupTag + '\\b', 'i'), '<' + pageMarginsTag + ' left="' + margins.left + '" right="' + margins.right + '" top="' + margins.top + '" bottom="' + margins.bottom + '" header="' + margins.header + '" footer="' + margins.footer + '"/>');
    }
    if (options.removeBreaks) xml = xml.replace(/<(?:\w+:)?(?:rowBreaks|colBreaks)\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?(?:rowBreaks|colBreaks)\s*>)/gi, '');
    return xml;
  }
  function normalizeWord(xml, options) {
    var prefix = ((/<([\w.-]+:)?sectPr\b/i.exec(xml) || [])[1] || 'w:');
    var pgTag = prefix + 'pgSz', sectionTag = prefix + 'sectPr';
    xml = editTag(xml, sectionTag, function (whole, full, attrs, body) {
      if (new RegExp('<' + pgTag + '\\b', 'i').test(body)) return whole;
      var landscape = options.orientation === 'landscape';
      var size = '<' + pgTag + ' ' + prefix + 'w="' + (landscape ? '16838' : '11906') + '" ' + prefix + 'h="' + (landscape ? '11906' : '16838') + '"' + (options.orientation ? ' ' + prefix + 'orient="' + options.orientation + '"' : '') + '/>';
      return '<' + full + attrs + '>' + size + body + '</' + full + '>';
    });
    xml = editTag(xml, pgTag, function (whole) {
      var isLandscape = options.orientation === 'landscape' || (!options.orientation && (attr(whole, prefix + 'orient') === 'landscape' || Number(attr(whole, prefix + 'w')) > Number(attr(whole, prefix + 'h'))));
      whole = setAttr(setAttr(whole, prefix + 'w', isLandscape ? '16838' : '11906'), prefix + 'h', isLandscape ? '11906' : '16838');
      if (options.orientation === 'portrait') whole = setAttr(whole, prefix + 'orient', 'portrait');
      if (options.orientation === 'landscape') whole = setAttr(whole, prefix + 'orient', 'landscape');
      return whole;
    });
    if (options.removeTrailingParagraphs) {
      var bodyRe = /<(?:\w+:)?body\b[^>]*>([\s\S]*?)<\/(?:\w+:)?body\s*>/i;
      xml = xml.replace(bodyRe, function (whole, body) {
        var sect = /<(?:\w+:)?sectPr\b[\s\S]*?<\/(?:\w+:)?sectPr\s*>\s*$/i.exec(body), suffix = sect ? sect[0] : '', content = sect ? body.slice(0, sect.index) : body;
        var trailing = /(?:<(?:\w+:)?p\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?p\s*>\s*))+$/i.exec(content);
        if (trailing) {
          var tail = trailing[0].replace(/<(?:\w+:)?p\b[^>]*(?:\/>|>([\s\S]*?)<\/(?:\w+:)?p\s*>)/gi, function (p) {
            var hasContent = /<(?:\w+:)?(?:t|instrText|drawing|pict|object|tbl|fldChar)\b[^>]*>\s*\S|<(?:\w+:)?(?:drawing|pict|object|tbl|fldChar)\b/i.test(p);
            var remainder = p.replace(/<\/?(?:\w+:)?(?:p|pPr|r|rPr|br|proofErr|bookmarkStart|bookmarkEnd)\b[^>]*\/?>/gi, '').trim();
            return hasContent || remainder ? p : '';
          });
          content = content.slice(0, trailing.index) + tail;
        }
        return whole.replace(body, function () { return content + suffix; });
      });
    }
    return xml;
  }
  async function normalizePrint(source, options) {
    options = options || {}; var zip = await loadZip(source), ext = String(options.ext || '').toLowerCase(), sheets = [];
    if (/^(xlsx|xlsm)$/.test(ext)) {
      sheets = await worksheetPaths(zip); var selected = options.sheetNames && options.sheetNames.length ? options.sheetNames : sheets.map(function (s) { return s.name; });
      for (var i = 0; i < sheets.length; i++) if (selected.indexOf(sheets[i].name) >= 0) { var xml = await textOf(zip, sheets[i].path), out = normalizeWorksheet(xml, options); if (!xmlOk(out)) throw new Error('XML in sau chuẩn hóa: ' + sheets[i].name); zip.file(sheets[i].path, out); }
      if (options.removePrintArea) await removeRefNames(zip, true);
    } else if (/^(docx|docm)$/.test(ext)) {
      var doc = await textOf(zip, 'word/document.xml'), changed = normalizeWord(doc, options); if (!doc || !xmlOk(changed)) throw new Error('Không chuẩn hóa được Word/document.xml.'); zip.file('word/document.xml', changed);
    } else throw new Error('Chuẩn hóa in ấn hỗ trợ .xlsx/.xlsm/.docx/.docm.');
    return { blob: await zip.generateAsync({ type: 'blob', mimeType: XML_MIME }), sheets: sheets };
  }
  function partFromRels(path) { return sourceForRels(path); }
  async function diagnoseOffice(source) {
    return diagnoseZip(await loadZip(source));
  }
  async function diagnoseZip(zip) {
    var errors = [], brokenRels = [], files = Object.keys(zip.files).filter(function (p) { return !zip.files[p].dir && /\.(?:xml|rels)$/i.test(p); });
    for (var i = 0; i < files.length; i++) { var xml = await textOf(zip, files[i]); if (!xmlOk(xml)) errors.push({ path: files[i], reason: 'XML không hợp lệ' }); }
    for (var j = 0; j < files.length; j++) if (/\.rels$/i.test(files[j])) {
      var relXml = await textOf(zip, files[j]), source = partFromRels(files[j]), re = /<(?:\w+:)?Relationship\b[^>]*>/gi, m;
      while ((m = re.exec(relXml))) {
        if (/^external$/i.test(attr(m[0], 'TargetMode'))) continue;
        var target = attr(m[0], 'Target'), resolved = resolveRel(source, target);
        if (!resolved || target.charAt(0) === '#' || resolved.charAt(0) === '#') continue;
        if (!zip.file(resolved)) brokenRels.push({ rels: files[j], source: source, target: target, resolved: resolved, id: attr(m[0], 'Id'), type: attr(m[0], 'Type') });
      }
    }
    return { zip: zip, errors: errors, brokenRels: brokenRels, fileCount: files.length, parseOk: errors.length === 0 };
  }
  async function repairOffice(source, options) {
    options = options || {}; var zip = await loadZip(source), changed = [], initial = await diagnoseOffice(source);
    var files = Object.keys(zip.files).filter(function (p) { return !zip.files[p].dir && /\.(?:xml|rels)$/i.test(p); });
    for (var i = 0; i < files.length; i++) {
      var path = files[i], xml = await textOf(zip, path), next = xml;
      if (options.removeControlChars !== false) next = next.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
      if (options.escapeAmpersands !== false) next = cleanAmp(next);
      if (next !== xml) { zip.file(path, next); changed.push(path + ': lọc ký tự điều khiển/escape & trần'); }
    }
    if (options.removeBrokenRels) {
      await Promise.all(initial.brokenRels.map(function (r) {
        if (/(?:document|workbook|presentation)\.xml$/i.test(r.resolved) || /(?:document|workbook|presentation)$/i.test(r.type)) return Promise.resolve();
        return zip.file(r.rels) ? zip.file(r.rels).async('string').then(function (xml) {
          var id = r.id.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
          var re = new RegExp('<(?:\\w+:)?Relationship\\b(?=[^>]*\\bId\\s*=\\s*(?:"' + id + '"|\\x27' + id + '\\x27))[^>]*\\/?\\s*>', 'i');
          zip.file(r.rels, xml.replace(re, '')); changed.push(r.rels + ': gỡ Relationship hỏng ' + r.id);
        }) : Promise.resolve();
      }));
    }
    if (options.removeExternalLinks) await removeExternalLinks(zip, changed);
    if (options.removeBrokenCalcChain) {
      var calcRel = (await textOf(zip, 'xl/_rels/workbook.xml.rels'));
      if (/calcChain\.xml/i.test(calcRel) && !zip.file('xl/calcChain.xml')) { await removeCalcChain(zip); changed.push('xl/calcChain.xml: gỡ tham chiếu gãy'); }
    }
    if (options.addDefaults) await addMissingDefaults(zip, changed);
    var after = await diagnoseZip(zip), blob = await zip.generateAsync({ type: 'blob', mimeType: XML_MIME });
    return { blob: blob, changed: changed, errorsBefore: initial.errors, errorsAfter: after.errors, brokenRelsBefore: initial.brokenRels, brokenRelsAfter: after.brokenRels };
  }
  async function removeExternalLinks(zip, changed) {
    Object.keys(zip.files).forEach(function (p) { if (/^xl\/externalLinks\//i.test(p)) { zip.remove(p); changed.push(p + ': gỡ liên kết ngoài'); } });
    var wb = await textOf(zip, 'xl/workbook.xml'); if (wb) zip.file('xl/workbook.xml', wb.replace(/<(?:\w+:)?externalReferences\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?externalReferences\s*>)/gi, ''));
    var relPath = 'xl/_rels/workbook.xml.rels', rels = await textOf(zip, relPath); if (rels) zip.file(relPath, rels.replace(/<(?:\w+:)?Relationship\b(?=[^>]*\bTarget\s*=\s*(["'])externalLinks\/[^"']+\1)[^>]*\/?\s*>/gi, ''));
    var types = await textOf(zip, '[Content_Types].xml'); if (types) zip.file('[Content_Types].xml', types.replace(/<(?:\w+:)?Override\b(?=[^>]*\bPartName\s*=\s*(["'])\/xl\/externalLinks\/[^"']+\1)[^>]*\/?\s*>/gi, ''));
    changed.push('workbook.xml / rels / Content_Types.xml: dọn khai báo externalReferences');
  }
  async function addMissingDefaults(zip, changed) {
    var path = '[Content_Types].xml', xml = await textOf(zip, path); if (!xml) return;
    Object.keys(COMMON_DEFAULTS).forEach(function (ext) {
      var present = new RegExp('<(?:\\w+:)?Default\\b(?=[^>]*\\bExtension\\s*=\\s*(?:"' + ext + '"|\\x27' + ext + '\\x27))', 'i').test(xml);
      if (!present && Object.keys(zip.files).some(function (p) { return !zip.files[p].dir && extOf(p) === ext; })) { xml = xml.replace(/<\/(?:\w+:)?Types\s*>/i, '<Default Extension="' + ext + '" ContentType="' + COMMON_DEFAULTS[ext] + '"/></Types>'); changed.push(path + ': thêm Default ' + ext); }
    }); zip.file(path, xml);
  }
  async function salvageCorruptZip(input) {
    var bytes = input instanceof Uint8Array ? input : new Uint8Array(input), entries = [], decoder = new TextDecoder('utf-8');
    for (var i = 0; i + 30 <= bytes.length; i++) {
      if (bytes[i] !== 0x50 || bytes[i + 1] !== 0x4b || bytes[i + 2] !== 0x03 || bytes[i + 3] !== 0x04) continue;
      var view = new DataView(bytes.buffer, bytes.byteOffset + i, bytes.length - i), flags = view.getUint16(6, true), method = view.getUint16(8, true), size = view.getUint32(18, true), nameLen = view.getUint16(26, true), extraLen = view.getUint16(28, true), start = i + 30 + nameLen + extraLen;
      if (!nameLen || start > bytes.length) continue;
      var name = decoder.decode(bytes.subarray(i + 30, i + 30 + nameLen));
      if (flags & 8 || size > bytes.length - start) { var nextHeader = bytes.indexOf ? bytes.indexOf(0x50, start) : -1; if (nextHeader >= 0) { while (nextHeader < bytes.length - 4 && !(bytes[nextHeader] === 0x50 && bytes[nextHeader + 1] === 0x4b && bytes[nextHeader + 2] === 3 && bytes[nextHeader + 3] === 4)) nextHeader++; size = Math.max(0, nextHeader - start); } else size = bytes.length - start; }
      var compressed = bytes.slice(start, start + size), data = null;
      try { if (method === 0) data = compressed; else if (method === 8 && typeof DecompressionStream !== 'undefined') { var stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream('deflate-raw')); data = new Uint8Array(await new Response(stream).arrayBuffer()); } } catch (e) { data = null; }
      if (data) entries.push({ name: name, data: data });
      i = Math.max(i, start + size - 1);
    }
    var textEntries = entries.filter(function (e) { return /(?:document|sharedStrings|sheet\d*|slide\d*)\.xml$/i.test(e.name); }).map(function (e) { var xml = decoder.decode(e.data).replace(/<[^>]*>/g, ' '); return decodeEntities(xml).replace(/\s+/g, ' ').trim(); }).filter(Boolean);
    var zipBlob = null, hasCore = entries.some(function (e) { return /\[Content_Types\]\.xml$/i.test(e.name); }) && entries.some(function (e) { return /(?:word\/document|xl\/workbook|ppt\/presentation)\.xml$/i.test(e.name); });
    if (hasCore && typeof JSZip !== 'undefined') { var zip = new JSZip(); entries.forEach(function (e) { zip.file(e.name, e.data); }); zipBlob = await zip.generateAsync({ type: 'blob', mimeType: XML_MIME }); }
    return { entries: entries, textEntries: textEntries, text: textEntries.join('\n\n'), zipBlob: zipBlob, recoverablePackage: !!zipBlob };
  }
  return { analyzeBloat: analyzeBloat, trimExcelBloat: trimExcelBloat, dedupeExcelStyles: dedupeExcelStyles, unhideExcelRowsCols: unhideExcelRowsCols, deleteHiddenExcelParts: deleteHiddenExcelParts, scanExcelErrors: scanExcelErrors, cleanExcelRules:cleanExcelRules,freezeExcelValues:freezeExcelValues, normalizePrint: normalizePrint, diagnoseOffice: diagnoseOffice, repairOffice: repairOffice, salvageCorruptZip: salvageCorruptZip, listSheets: listSheets, xmlOk: xmlOk, colNumber: colNumber, colName: colName };
}));
