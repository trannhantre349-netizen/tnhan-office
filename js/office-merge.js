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
  async function splitExcel(buffer, indexes, signal, onProgress) { var book=await readWorkbookData(buffer), out=[]; for(var i=0;i<indexes.length;i++){if(signal&&signal.aborted)throw new DOMException('Đã hủy thao tác.','AbortError');var sheet=book.sheets[indexes[i]];if(!sheet)continue;var generated=await mergeExcel([{name:sheet.name,buffer:buffer}],{headerRow:1,sheetMode:'name',sheetName:sheet.name,sourceColumn:false,skipEmpty:false},signal);out.push({name:sheet.name,blob:generated.blob});if(onProgress)onProgress(i+1,indexes.length);}return out; }
  function xmlDecode(s){return String(s||'').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');}
  async function extractText(buffer, extension, options) { options=options||{};var zip=await root.JSZip.loadAsync(buffer),files=Object.keys(zip.files).filter(function(n){return !zip.files[n].dir;}),ext=String(extension||'').toLowerCase(),out=[];
    if(/^(docx|docm)$/.test(ext)){var de=zip.file('word/document.xml');if(!de)throw new Error('Không có nội dung Word.');var doc=await de.async('string'),pars=doc.match(/<w:p\b[\s\S]*?<\/w:p>/gi)||[];pars.forEach(function(p){var text=(p.match(/<w:t\b[^>]*>[\s\S]*?<\/w:t>/gi)||[]).map(function(t){return xmlDecode(t.replace(/^<w:t\b[^>]*>|<\/w:t>$/gi,''));}).join('');if(text){var st=(/<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(p)||[])[1]||'',h=/^Heading([1-6])$/i.exec(st);out.push(options.markdown&&h?'#'.repeat(Number(h[1]))+' '+text:options.markdown&&/^Title$/i.test(st)?'# '+text:text);}});}
    else if(/^(pptx|pptm)$/.test(ext)){var slides=files.filter(function(n){return /^ppt\/slides\/slide\d+\.xml$/i.test(n);}).sort(function(a,b){return Number(a.match(/slide(\d+)/i)[1])-Number(b.match(/slide(\d+)/i)[1]);});for(var si=0;si<slides.length;si++){var no=Number(slides[si].match(/slide(\d+)/i)[1]),sx=await zip.file(slides[si]).async('string'),txt=(sx.match(/<a:t\b[^>]*>[\s\S]*?<\/a:t>/gi)||[]).map(function(t){return xmlDecode(t.replace(/^<a:t\b[^>]*>|<\/a:t>$/gi,''));}).join(' ');out.push('## Slide '+no+'\n'+txt);if(options.notes&&zip.file('ppt/notesSlides/notesSlide'+no+'.xml')){var nx=await zip.file('ppt/notesSlides/notesSlide'+no+'.xml').async('string');out.push('Ghi chú: '+(nx.match(/<a:t\b[^>]*>[\s\S]*?<\/a:t>/gi)||[]).map(function(t){return xmlDecode(t.replace(/^<a:t\b[^>]*>|<\/a:t>$/gi,''));}).join(' '));}}}
    else throw new Error('Định dạng trích chữ không được hỗ trợ.');return out.join('\n\n'); }
  function workbookText(book, indexes, markdown) { return indexes.map(function(i){var s=book.sheets[i];if(!s)return '';var lines=[markdown?'## '+s.name:s.name];s.rows.forEach(function(row){var vals=(row||[]).map(function(v){var text=String(v===undefined?'':v);return markdown?text.replace(/\|/g,'\\|'):text;});lines.push(markdown?'| '+vals.join(' | ')+' |':vals.join('\t'));});return lines.join('\n');}).join('\n\n'); }
  function parseDelimited(text, delimiter) { var rows=[],row=[],field='',quoted=false,s=String(text).replace(/^\uFEFF/, '');for(var i=0;i<s.length;i++){var c=s.charAt(i);if(quoted){if(c==='"'&&s.charAt(i+1)==='"'){field+='"';i++;}else if(c==='"')quoted=false;else field+=c;}else if(c==='"'&&field==='')quoted=true;else if(c===delimiter){row.push(field);field='';}else if(c==='\n'||c==='\r'){if(c==='\r'&&s.charAt(i+1)==='\n')i++;row.push(field);rows.push(row);row=[];field='';}else field+=c;}if(field!==''||row.length){row.push(field);rows.push(row);}return rows; }
  function detectDelimiter(text) { var candidates=[',',';','\t','|'],lines=String(text).split(/\r?\n/).slice(0,20),scores=candidates.map(function(d){var counts=lines.map(function(line){var q=false,n=0;for(var i=0;i<line.length;i++){if(line[i]==='"'){if(q&&line[i+1]==='"'){i++;continue;}q=!q;}else if(!q&&line[i]===d)n++;}return n;}).filter(function(n){return n>0;});return {d:d,score:counts.length?(counts.reduce(function(a,b){return a+b;},0)/counts.length):0,consistency:counts.length};});scores.sort(function(a,b){return b.consistency-a.consistency||b.score-a.score;});return scores[0].d; }
  async function decodeDelimited(buffer, encoding) {
    var bytes=new Uint8Array(buffer),enc=encoding||'auto',bom='';
    if(enc==='auto'){
      if(bytes[0]===0xef&&bytes[1]===0xbb&&bytes[2]===0xbf){enc='utf-8';bom='utf-8';}
      else if(bytes[0]===0xff&&bytes[1]===0xfe){enc='utf-16le';bom='utf-16le';}
      else if(bytes[0]===0xfe&&bytes[1]===0xff){enc='utf-16be';bom='utf-16be';}
      else{
        try{return {text:new TextDecoder('utf-8',{fatal:true}).decode(bytes),encoding:'utf-8'};}
        catch(_){
          try{return {text:new TextDecoder('windows-1258').decode(bytes),encoding:'windows-1258'};}
          catch(_){return {text:new TextDecoder('windows-1252').decode(bytes),encoding:'windows-1252'};}
        }
      }
    }
    var data=bom?bytes.subarray(bom==='utf-8'?3:2):bytes;
    try{return {text:new TextDecoder(enc).decode(data),encoding:enc};}
    catch(err){
      if(enc==='windows-1258')return {text:new TextDecoder('windows-1252').decode(data),encoding:'windows-1252'};
      throw new Error('Trình duyệt không hỗ trợ bảng mã đã chọn: '+enc);
    }
  }
  async function rowsToWorkbook(rows) { var xml=sheetXml(rows),zip=new root.JSZip(),types='<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',rels='<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',wb='<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Du lieu" sheetId="1" r:id="rId1"/></sheets></workbook>',wr='<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',styles='<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>';[types,rels,wb,wr,styles,xml].forEach(parseXml);zip.file('[Content_Types].xml',types);zip.file('_rels/.rels',rels);zip.file('xl/workbook.xml',wb);zip.file('xl/_rels/workbook.xml.rels',wr);zip.file('xl/styles.xml',styles);zip.file('xl/worksheets/sheet1.xml',xml);return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}); }
  function flattenJsonValue(value, prefix, out, depth) {
    if (value === null || value === undefined) { out[prefix] = ''; return; }
    if (depth > 4 || typeof value !== 'object') { out[prefix] = value; return; }
    if (Array.isArray(value)) { out[prefix] = value.map(function (v) { return v && typeof v === 'object' ? JSON.stringify(v) : v; }).join('; '); return; }
    var keys = Object.keys(value);
    if (!keys.length) { out[prefix] = ''; return; }
    keys.forEach(function (k) { flattenJsonValue(value[k], prefix ? prefix + '.' + k : k, out, depth + 1); });
  }
  function jsonToRows(data) {
    var arr = null;
    if (Array.isArray(data)) arr = data;
    else if (data && typeof data === 'object') {
      var keys = Object.keys(data);
      for (var i = 0; i < keys.length; i++) if (Array.isArray(data[keys[i]])) { arr = data[keys[i]]; break; }
      if (!arr) arr = [data];
    }
    if (!arr || !arr.length) throw new Error('JSON không chứa mảng dữ liệu để chuyển.');
    var items = arr.map(function (it) { return it && typeof it === 'object' && !Array.isArray(it) ? it : { value: it }; });
    var headers = [], seen = Object.create(null);
    items.forEach(function (it) {
      var flat = {}; flattenJsonValue(it, '', flat, 0);
      Object.keys(flat).forEach(function (k) { if (!seen[k]) { seen[k] = 1; headers.push(k); } });
    });
    var rows = [headers];
    items.forEach(function (it) {
      var flat = {}; flattenJsonValue(it, '', flat, 0);
      rows.push(headers.map(function (h) { return flat[h] === undefined ? '' : flat[h]; }));
    });
    return rows;
  }
  function docxSlug(text, used) {
    var s = String(text || '').toLowerCase().replace(/đ/g, 'd').normalize('NFD').replace(/[̀-ͯ]/g, '')
      .replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 48);
    if (!s) s = 'phan';
    var base = s, n = 2;
    while (used[s]) { s = base + '-' + n; n++; }
    used[s] = true;
    return s;
  }

  async function splitDocxSections(buffer, options) {
    options = options || {};
    var mode = options.mode === 'page' ? 'page' : (options.mode === 'h12' ? 'h12' : 'h1');
    var maxLevel = mode === 'h12' ? 2 : 1;
    var includeRendered = !!options.includeRendered;
    var format = options.format === 'html' ? 'html' : 'md';
    var zip = await root.JSZip.loadAsync(buffer);
    var de = zip.file('word/document.xml');
    if (!de) throw new Error('Không có nội dung Word.');
    var doc = await de.async('string');
    var pars = doc.match(/<w:p\b[\s\S]*?<\/w:p>/gi) || [];

    function paraInfo(pxml) {
      var style = (/<w:pStyle\b[^>]*w:val="([^"]+)"/i.exec(pxml) || [])[1] || '';
      var level = 0;
      var hm = /^Heading([1-6])$/i.exec(style);
      if (hm) level = Number(hm[1]);
      else if (/^Title$/i.test(style)) level = 1;
      else {
        var ol = /<w:outlineLvl\b[^>]*w:val="(\d)"/i.exec(pxml);
        if (ol) level = Number(ol[1]) + 1;
      }
      var hasPageBreak = /<w:br\b[^>]*w:type="page"/i.test(pxml) ||
        (includeRendered && /<w:lastRenderedPageBreak\b/i.test(pxml));
      var isList = /<w:numPr\b/i.test(pxml);
      var text = (pxml.match(/<w:t\b[^>]*>[\s\S]*?<\/w:t>/gi) || []).map(function (t) {
        return xmlDecode(t.replace(/^<w:t\b[^>]*>|<\/w:t>$/gi, ''));
      }).join('');
      return { level: level, hasPageBreak: hasPageBreak, isList: isList, text: text };
    }

    var sections = [], current = null;
    function ensureSection(title, level) {
      if (!current) { current = { title: title || 'Mo dau', level: level || 1, blocks: [] }; sections.push(current); }
      return current;
    }
    function flush() { current = null; }

    for (var i = 0; i < pars.length; i++) {
      var info = paraInfo(pars[i]);
      var isHeading = info.level > 0 && info.level <= maxLevel && info.text.trim() !== '';
      if (mode === 'page' && info.hasPageBreak) {
        if (info.text.trim() !== '') ensureSection(current ? current.title : 'Mo dau', current ? current.level : 1).blocks.push({ level: 0, list: info.isList, text: info.text });
        flush();
        continue;
      }
      if (mode !== 'page' && isHeading) {
        flush();
        current = { title: info.text.trim(), level: info.level, blocks: [] };
        sections.push(current);
        continue;
      }
      var sec = ensureSection(current ? current.title : 'Mo dau', current ? current.level : 1);
      if (info.text.trim() === '' && !info.isList) continue;
      var blockLevel = info.level > 0 ? info.level : 0;
      if (mode !== 'page' && info.level > maxLevel && info.level <= 6 && info.text.trim() !== '') blockLevel = info.level;
      sec.blocks.push({ level: blockLevel, list: info.isList, text: info.text });
    }
    if (!sections.length) sections.push({ title: 'Noi dung', level: 1, blocks: [] });
    // trang có ngắt trang nhưng không heading: đặt tên theo thứ tự
    if (mode === 'page') sections.forEach(function (s, ix) { if (!s.title || s.title === 'Mo dau') s.title = 'Trang ' + (ix + 1); });

    var used = {}, out = new root.JSZip();
    var tocRows = [];
    var fileExt = format;
    function escHtml(s) { return xmlEscape(s); }
    function renderBlocksMd(sec) {
      var lines = ['# ' + sec.title, ''];
      sec.blocks.forEach(function (b) {
        var t = String(b.text || '').trim();
        if (!t && !b.list) return;
        if (b.level > 0) lines.push(new Array(Math.min(b.level, 6) + 1).join('#') + ' ' + t);
        else if (b.list) lines.push('- ' + t);
        else lines.push(t);
        lines.push('');
      });
      return lines.join('\n');
    }
    function renderBlocksHtml(sec) {
      var parts = [];
      sec.blocks.forEach(function (b) {
        var t = escHtml(String(b.text || '').trim());
        if (!t && !b.list) return;
        if (b.level > 0) parts.push('<h' + Math.min(b.level, 6) + '>' + t + '</h' + Math.min(b.level, 6) + '>');
        else if (b.list) parts.push('<p class="li">- ' + t + '</p>');
        else parts.push('<p>' + t + '</p>');
      });
      return parts.join('\n');
    }
    function renderFile(sec) {
      if (format === 'html') {
        return '<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8">' +
          '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\';">' +
          '<title>' + escHtml(sec.title) + '</title><style>' +
          'body{font-family:system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;max-width:760px;margin:2rem auto;padding:0 1rem;line-height:1.6;color:#1f2937}' +
          'h1,h2,h3{line-height:1.3}p.li{margin:.2rem 0 .2rem 1.2rem}hr{border:none;border-top:1px solid #d1d5db;margin:1.5rem 0}' +
          '@media print{body{margin:0;max-width:none}}</style></head><body>\n' +
          '<h1>' + escHtml(sec.title) + '</h1>\n' + renderBlocksHtml(sec) + '\n</body></html>';
      }
      return renderBlocksMd(sec);
    }

    sections.forEach(function (sec, ix) {
      var slug = docxSlug(sec.title, used);
      var fname = String(ix + 1).padStart(2, '0') + '-' + slug + '.' + fileExt;
      out.file(fname, renderFile(sec));
      tocRows.push({ n: ix + 1, title: sec.title, file: fname });
    });
    var tocName = '00-muc-luc.' + fileExt;
    if (format === 'html') {
      var tocItems = tocRows.map(function (r) { return '<li><a href="' + escHtml(r.file) + '">' + escHtml(r.title) + '</a></li>'; }).join('\n');
      out.file(tocName, '<!DOCTYPE html><html lang="vi"><head><meta charset="utf-8">' +
        '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\';">' +
        '<title>Muc luc</title><style>body{font-family:system-ui,sans-serif;max-width:760px;margin:2rem auto;padding:0 1rem;line-height:1.6}@media print{body{margin:0}}</style></head><body>\n<h1>Mục lục</h1>\n<ul>\n' + tocItems + '\n</ul>\n</body></html>');
    } else {
      out.file(tocName, '# Mục lục\n\n' + tocRows.map(function (r) { return '- [' + r.title + '](' + r.file + ')'; }).join('\n') + '\n');
    }
    var blob = await out.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { blob: blob, count: sections.length, names: tocRows.map(function (r) { return r.file; }).concat([tocName]), format: format };
  }

  root.OfficeMerge = { readWorkbookData: readWorkbookData, mergeExcel: mergeExcel, splitExcel: splitExcel, extractText: extractText, workbookText: workbookText, toCsv: csv, toJson: json, columnIndex: columnIndex,parseDelimited:parseDelimited,detectDelimiter:detectDelimiter,decodeDelimited:decodeDelimited,rowsToWorkbook:rowsToWorkbook, jsonToRows: jsonToRows, splitDocxSections: splitDocxSections };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.OfficeMerge;
})(typeof self !== 'undefined' ? self : globalThis);
