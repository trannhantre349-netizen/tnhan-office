/* Pure OOXML spreadsheet reader, merger, and text exporters. */
(function (root) {
  'use strict';

  function parseXml(text) {
    var doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('Không đọc được cấu trúc XML của bảng tính.');
    return doc;
  }
  function local(node) { return node.localName || node.nodeName.split(':').pop(); }
  function children(node, name) { return Array.prototype.filter.call(node.childNodes, function (n) { return n.nodeType === 1 && (!name || local(n) === name); }); }
  function textContent(node) { return node ? node.textContent : ''; }
  function columnIndex(ref) {
    var letters = String(ref || '').match(/^[A-Za-z]+/);
    if (!letters) return 0;
    var n = 0;
    for (var i = 0; i < letters[0].length; i++) n = n * 26 + letters[0].toUpperCase().charCodeAt(i) - 64;
    return n - 1;
  }
  function columnName(index) {
    var n = index + 1, out = '';
    while (n > 0) { var rem = (n - 1) % 26; out = String.fromCharCode(65 + rem) + out; n = Math.floor((n - 1) / 26); }
    return out;
  }
  function normalizeTarget(target) {
    var value = String(target || '').replace(/\\/g, '/');
    if (value.charAt(0) === '/') return value.replace(/^\/+/, '');
    if (value.indexOf('xl/') === 0) return value;
    return 'xl/' + value.replace(/^\.\//, '').replace(/^\/+/, '');
  }
  async function loadText(zip, path, optional) {
    var entry = zip.file(path);
    if (!entry) { if (optional) return null; throw new Error('Thiếu thành phần ' + path + ' trong bảng tính.'); }
    return entry.async('string');
  }
  async function readWorkbookData(buffer) {
    if (!root.JSZip) throw new Error('Thiếu thư viện đọc bảng tính cục bộ.');
    var zip = await root.JSZip.loadAsync(buffer);
    var wb = parseXml(await loadText(zip, 'xl/workbook.xml'));
    var relDoc = parseXml(await loadText(zip, 'xl/_rels/workbook.xml.rels'));
    var rels = {};
    children(relDoc.documentElement, 'Relationship').forEach(function (rel) { rels[rel.getAttribute('Id')] = normalizeTarget(rel.getAttribute('Target')); });
    var shared = [], sharedText = await loadText(zip, 'xl/sharedStrings.xml', true);
    if (sharedText !== null) {
      var sharedDoc = parseXml(sharedText);
      children(sharedDoc.documentElement, 'si').forEach(function (si) { shared.push(children(si).filter(function (n) { return local(n) === 't' || local(n) === 'r'; }).map(function (n) { return local(n) === 't' ? textContent(n) : children(n, 't').map(textContent).join(''); }).join('')); });
    }
    var sheetsNode = children(wb.documentElement, 'sheets')[0];
    var sheets = children(sheetsNode, 'sheet').map(function (sheet) { return { name: sheet.getAttribute('name') || 'Sheet', path: rels[sheet.getAttribute('r:id')] }; });
    for (var s = 0; s < sheets.length; s++) {
      if (!sheets[s].path) throw new Error('Không tìm thấy đường dẫn sheet trong workbook.');
      var doc = parseXml(await loadText(zip, sheets[s].path));
      var rowNodes = Array.prototype.slice.call(doc.getElementsByTagNameNS('*', 'row'));
      var rows = [], maxColumn = 0, maxRow = 0;
      rowNodes.forEach(function (rowNode, rowPosition) {
        var rowNumber = parseInt(rowNode.getAttribute('r'), 10) || rowPosition + 1;
        var row = [];
        children(rowNode, 'c').forEach(function (cell) {
          var ref = cell.getAttribute('r') || '', idx = columnIndex(ref);
          if (idx < 0 || idx > 16383) return;
          var type = cell.getAttribute('t'), v = children(cell, 'v')[0], value = '';
          if (type === 'inlineStr') {
            var inlineNode = children(cell, 'is')[0] || cell;
            value = Array.prototype.map.call(inlineNode.getElementsByTagNameNS('*', 't'), textContent).join('');
          }
          else if (v) { value = textContent(v); if (type === 's') value = shared[Number(value)] === undefined ? '' : shared[Number(value)]; else if (type === 'b') value = value === '1' ? 'TRUE' : 'FALSE'; }
          row[idx] = value;
          maxColumn = Math.max(maxColumn, idx + 1);
        });
        rows[rowNumber - 1] = row; maxRow = Math.max(maxRow, rowNumber);
      });
      sheets[s].rows = rows; sheets[s].rowCount = maxRow; sheets[s].columnCount = maxColumn;
    }
    return { sheets: sheets };
  }
  function xmlEscape(value) {
    return String(value === null || value === undefined ? '' : value).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }
  function isNumeric(value) {
    var v = String(value);
    if (!/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(v)) return false;
    return !(/^0\d+$/.test(v) && v.length > 1) && !(/^-0\d+$/.test(v) && v.length > 2);
  }
  function sheetXml(rows) {
    var body = rows.map(function (row, ri) {
      var cells = [];
      row.forEach(function (value, ci) {
        if (value === null || value === undefined || String(value) === '') return;
        var ref = columnName(ci) + (ri + 1), style = ri === 0 ? ' s="1"' : '';
        if (isNumeric(value)) cells.push('<c r="' + ref + '"' + style + '><v>' + xmlEscape(value) + '</v></c>');
        else cells.push('<c r="' + ref + '" t="inlineStr"' + style + '><is><t xml:space="preserve">' + xmlEscape(value) + '</t></is></c>');
      });
      return '<row r="' + (ri + 1) + '">' + cells.join('') + '</row>';
    }).join('');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + body + '</sheetData></worksheet>';
  }
  async function mergeExcel(files, options, signal, onProgress) {
    options = options || {};
    var tables = [], warnings = [], headerIndex = Math.max(0, (Number(options.headerRow) || 1) - 1);
    for (var i = 0; i < files.length; i++) {
      if (signal && signal.aborted) throw new DOMException('Đã hủy thao tác.', 'AbortError');
      try {
        var book = await readWorkbookData(files[i].buffer), sheet = options.sheetMode === 'name' ? book.sheets.find(function (x) { return x.name === options.sheetName; }) : book.sheets[0];
        if (!sheet) throw new Error('Không có sheet phù hợp.');
        var header = sheet.rows[headerIndex] || [];
        tables.push({ file: files[i], sheet: sheet, header: header });
      } catch (err) { warnings.push(files[i].name + ': ' + (err.message || 'Không đọc được file.')); }
      if (onProgress) onProgress(i + 1, files.length);
    }
    if (!tables.length) throw new Error('Không có file Excel đọc được để gộp.');
    var reference = tables[0].header.map(function (v) { return String(v || ''); });
    tables.slice(1).forEach(function (table) {
      var candidate = table.header.map(function (v) { return String(v || ''); });
      if (candidate.length !== reference.length || candidate.some(function (v, ix) { return v !== reference[ix]; })) warnings.push('Tiêu đề của ' + table.file.name + ' lệch tên hoặc số cột so với file đầu tiên.');
    });
    var outputHeader = reference.slice();
    if (options.sourceColumn) outputHeader.push('Nguồn file');
    var rows = [outputHeader], rowErrors = [];
    tables.forEach(function (table) {
      try {
        for (var ri = headerIndex + 1; ri < table.sheet.rows.length; ri++) {
          if (signal && signal.aborted) throw new DOMException('Đã hủy thao tác.', 'AbortError');
          var row = table.sheet.rows[ri] || [], values = reference.map(function (_, ci) { return row[ci] === undefined ? '' : row[ci]; });
          if (options.skipEmpty && values.every(function (v) { return String(v || '').trim() === ''; })) continue;
          if (options.sourceColumn) values.push(table.file.name);
          rows.push(values);
        }
      } catch (err) { if (err.name === 'AbortError') throw err; rowErrors.push(table.file.name + ': ' + err.message); }
    });
    warnings = warnings.concat(rowErrors);
    var xml = sheetXml(rows);
    [xml,
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Gop du lieu" sheetId="1" r:id="rId1"/></sheets></workbook>',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>'
    ].forEach(parseXml);
    var zip = new root.JSZip();
    zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
    zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Gop du lieu" sheetId="1" r:id="rId1"/></sheets></workbook>');
    zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    zip.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>');
    zip.file('xl/worksheets/sheet1.xml', xml);
    var blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    return { blob: blob, rows: rows.length - 1, warnings: warnings };
  }
  function csv(rows, delimiter) {
    return '\uFEFF' + rows.map(function (row) { return row.map(function (value) { var s = String(value === undefined || value === null ? '' : value); return /["\r\n]/.test(s) || s.indexOf(delimiter) !== -1 ? '"' + s.replace(/"/g, '""') + '"' : s; }).join(delimiter); }).join('\r\n');
  }
  function json(rows, headerRow) {
    var index = Math.max(0, (Number(headerRow) || 1) - 1), headers = (rows[index] || []).map(function (v, i) { var name = String(v || '').trim() || 'cot_' + (i + 1); return name; });
    var frequencies = Object.create(null), used = Object.create(null);
    headers = headers.map(function (name) {
      var base = name, count = (frequencies[base] || 0) + 1, candidate = count === 1 ? base : base + '_' + count;
      frequencies[base] = count;
      while (used[candidate]) { count++; candidate = base + '_' + count; }
      used[candidate] = true;
      return candidate;
    });
    return rows.slice(index + 1).filter(function (row) { return row.some(function (v) { return String(v || '').trim() !== ''; }); }).map(function (row) { var item = {}; headers.forEach(function (name, i) { item[name] = row[i] === undefined ? '' : row[i]; }); return item; });
  }
  root.OfficeMerge = { readWorkbookData: readWorkbookData, mergeExcel: mergeExcel, toCsv: csv, toJson: json, columnIndex: columnIndex };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.OfficeMerge;
})(typeof self !== 'undefined' ? self : globalThis);
