/* Local DOCX/XLSX comparison helpers. No DOM access or XML serialization. */
(function (root) {
  'use strict';

  var ZIP = root.JSZip;
  function fail(message) { throw new Error(message); }
  function loadZip(buffer) {
    if (!ZIP) return Promise.reject(new Error('Thiếu thư viện ZIP cục bộ.'));
    return ZIP.loadAsync(buffer);
  }
  function read(zip, path) { return zip.file(path) ? zip.file(path).async('string') : Promise.resolve(''); }
  function unescapeXml(text) {
    return String(text).replace(/&#x([0-9a-f]+);/gi, function (_, n) { return String.fromCodePoint(parseInt(n, 16)); })
      .replace(/&#([0-9]+);/g, function (_, n) { return String.fromCodePoint(parseInt(n, 10)); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function attr(xml, name) {
    var re = new RegExp('(?:^|\\s)' + name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*=\\s*(["\'])(.*?)\\1', 'i');
    var match = xml.match(re); return match ? unescapeXml(match[2]) : '';
  }
  function textElements(xml, tag) {
    var values = [], re = new RegExp('<(?:[\\w.-]+:)?' + tag + '\\b[^>]*>([\\s\\S]*?)</(?:[\\w.-]+:)?' + tag + '\\s*>', 'gi'), m;
    while ((m = re.exec(xml))) values.push(unescapeXml(m[1].replace(/<[^>]*>/g, '')));
    return values;
  }
  function paragraphs(xml) {
    var out = [], re = /<w:p\b[^>]*>([\s\S]*?)<\/w:p\s*>/gi, m;
    while ((m = re.exec(xml))) {
      var body = m[1].replace(/<w:tab\b[^>]*\/?\s*>/gi, '\t').replace(/<w:br\b[^>]*\/?\s*>/gi, '\n').replace(/<w:cr\b[^>]*\/?\s*>/gi, '\n');
      var value = '', tr = /<w:t\b[^>]*>([\s\S]*?)<\/w:t\s*>/gi, t;
      while ((t = tr.exec(body))) value += unescapeXml(t[1]);
      // Tabs and line breaks split runs; preserve them in their document order.
      var parts = [], token = /<w:t\b[^>]*>([\s\S]*?)<\/w:t\s*>|\t|\n/gi, p;
      while ((p = token.exec(body))) parts.push(p[0] === '\t' ? '\t' : p[0] === '\n' ? '\n' : unescapeXml(p[1]));
      if (parts.length) value = parts.join('');
      out.push(value);
    }
    return out;
  }
  function lcsOps(a, b) {
    var rows = a.length + 1, cols = b.length + 1, dp = new Uint32Array(rows * cols);
    for (var i = a.length - 1; i >= 0; i--) for (var j = b.length - 1; j >= 0; j--) {
      dp[i * cols + j] = a[i] === b[j] ? dp[(i + 1) * cols + j + 1] + 1 : Math.max(dp[(i + 1) * cols + j], dp[i * cols + j + 1]);
    }
    var ops = [], x = 0, y = 0;
    while (x < a.length && y < b.length) {
      if (a[x] === b[y]) { ops.push({ type: 'same', oldText: a[x], newText: b[y] }); x++; y++; }
      else if (dp[(x + 1) * cols + y] >= dp[x * cols + y + 1]) { ops.push({ type: 'removed', oldText: a[x++] }); }
      else { ops.push({ type: 'added', newText: b[y++] }); }
    }
    while (x < a.length) ops.push({ type: 'removed', oldText: a[x++] });
    while (y < b.length) ops.push({ type: 'added', newText: b[y++] });
    return ops;
  }
  function blockOps(a, b) {
    var positions = new Map();
    b.forEach(function (value, index) { if (!positions.has(value)) positions.set(value, []); positions.get(value).push(index); });
    var used = new Map(), ops = [], cursor = 0;
    a.forEach(function (value) {
      var list = positions.get(value) || [], pos = used.get(value) || 0;
      while (pos < list.length && list[pos] < cursor) pos++;
      if (pos < list.length) {
        while (cursor < list[pos]) ops.push({ type: 'added', newText: b[cursor++] });
        ops.push({ type: 'same', oldText: value, newText: value }); cursor++; used.set(value, pos + 1);
      } else ops.push({ type: 'removed', oldText: value });
    });
    while (cursor < b.length) ops.push({ type: 'added', newText: b[cursor++] });
    return ops;
  }
  function tokenDiff(oldText, newText) {
    var a = String(oldText).match(/\s+|[^\s]+/g) || [], b = String(newText).match(/\s+|[^\s]+/g) || [];
    if (a.length * b.length > 1000000) {
      var prefix = 0, suffix = 0;
      while (prefix < a.length && prefix < b.length && a[prefix] === b[prefix]) prefix++;
      while (suffix < a.length - prefix && suffix < b.length - prefix && a[a.length - 1 - suffix] === b[b.length - 1 - suffix]) suffix++;
      return a.slice(0, prefix).map(function (text) { return { text: text, changed: false, side: 'same' }; })
        .concat(a.slice(prefix, a.length - suffix).map(function (text) { return { text: text, changed: true, side: 'removed' }; }))
        .concat(b.slice(prefix, b.length - suffix).map(function (text) { return { text: text, changed: true, side: 'added' }; }))
        .concat(suffix ? a.slice(a.length - suffix).map(function (text) { return { text: text, changed: false, side: 'same' }; }) : []);
    }
    var ops = lcsOps(a, b);
    return ops.map(function (op) { return { text: op.type === 'removed' ? op.oldText : op.newText, changed: op.type !== 'same', side: op.type }; });
  }
  function paragraphSimilarity(a, b) {
    var left = String(a).toLocaleLowerCase().match(/[\p{L}\p{N}]+/gu) || [];
    var right = String(b).toLocaleLowerCase().match(/[\p{L}\p{N}]+/gu) || [];
    if (!left.length || !right.length) return 0;
    var set = new Set(left), other = new Set(right), shared = 0;
    set.forEach(function (word) { if (other.has(word)) shared++; });
    return shared / (set.size + other.size - shared);
  }
  function foldWordOps(ops) {
    var rows = [];
    for (var i = 0; i < ops.length;) {
      if (ops[i].type === 'same') { rows.push({ type: 'unchanged', oldText: ops[i].oldText, newText: ops[i].newText }); i++; continue; }
      var removed = [], added = [];
      while (i < ops.length && ops[i].type !== 'same') { if (ops[i].type === 'removed') removed.push(ops[i++].oldText); else added.push(ops[i++].newText); }
      var candidates = [];
      removed.forEach(function (oldText, ri) { added.forEach(function (newText, ai) { var score = paragraphSimilarity(oldText, newText); if (score >= 0.3) candidates.push({ ri: ri, ai: ai, score: score }); }); });
      candidates.sort(function (a, b) { return b.score - a.score; });
      var usedRemoved = new Set(), usedAdded = new Set(), pairs = [];
      candidates.forEach(function (candidate) { if (!usedRemoved.has(candidate.ri) && !usedAdded.has(candidate.ai)) { usedRemoved.add(candidate.ri); usedAdded.add(candidate.ai); pairs.push(candidate); } });
      if (removed.length === 1 && added.length === 1 && !pairs.length) { usedRemoved.add(0); usedAdded.add(0); pairs.push({ ri: 0, ai: 0, score: 0 }); }
      pairs.sort(function (a, b) { return a.ri - b.ri; });
      pairs.forEach(function (pair) { rows.push({ type: 'changed', oldText: removed[pair.ri], newText: added[pair.ai], tokens: tokenDiff(removed[pair.ri], added[pair.ai]) }); });
      removed.forEach(function (text, index) { if (!usedRemoved.has(index)) rows.push({ type: 'removed', oldText: text, newText: '' }); });
      added.forEach(function (text, index) { if (!usedAdded.has(index)) rows.push({ type: 'added', oldText: '', newText: text }); });
    }
    return rows;
  }
  function summary(rows) {
    var s = { added: 0, removed: 0, changed: 0, unchanged: 0 };
    rows.forEach(function (r) { if (r.type === 'added') s.added++; else if (r.type === 'removed') s.removed++; else if (r.type === 'changed' || r.type === 'value-changed' || r.type === 'formula-changed') s.changed++; else if (r.type === 'unchanged') s.unchanged++; });
    return s;
  }
  async function diffDocx(buf1, buf2) {
    var z1 = await loadZip(buf1), z2 = await loadZip(buf2), x = await read(z1, 'word/document.xml'), y = await read(z2, 'word/document.xml');
    if (!x || !y) fail('Không tìm thấy word/document.xml trong một trong hai file.');
    var a = paragraphs(x), b = paragraphs(y), fallback = a.length > 2500 || b.length > 2500;
    var ops = fallback ? blockOps(a, b) : lcsOps(a, b), rows = foldWordOps(ops);
    return { kind: 'word', rows: rows, summary: summary(rows), note: fallback ? 'Số đoạn vượt 2.500; đã dùng so khớp theo block để giữ giao diện phản hồi.' : '', compareFormulas: false };
  }

  function normalizePart(path) {
    var stack = [];
    String(path).replace(/\\/g, '/').replace(/^\//, '').split('/').forEach(function (part) { if (!part || part === '.') return; if (part === '..') stack.pop(); else stack.push(part); });
    return stack.join('/');
  }
  function resolveSheetTarget(target) {
    if (!target) return '';
    if (target.charAt(0) === '/') return normalizePart(target);
    if (/^xl\//i.test(target)) return normalizePart(target);
    return normalizePart('xl/' + target);
  }
  async function readWorkbook(zip) {
    var workbook = await read(zip, 'xl/workbook.xml'), relXml = await read(zip, 'xl/_rels/workbook.xml.rels');
    if (!workbook) fail('Không tìm thấy xl/workbook.xml.');
    var rels = Object.create(null), rr = /<Relationship\b[^>]*\/?\s*>/gi, rm;
    while ((rm = rr.exec(relXml))) rels[attr(rm[0], 'Id')] = attr(rm[0], 'Target');
    var sheets = [], sr = /<sheet\b[^>]*\/?\s*>/gi, sm;
    while ((sm = sr.exec(workbook))) {
      var tag = sm[0], rid = attr(tag, 'r:id') || attr(tag, 'id'), name = attr(tag, 'name'), target = rels[rid];
      if (name && target) sheets.push({ name: name, path: resolveSheetTarget(target) });
    }
    return sheets;
  }
  async function sharedStrings(zip) {
    var xml = await read(zip, 'xl/sharedStrings.xml'); if (!xml) return [];
    var out = [], re = /<si\b[^>]*>([\s\S]*?)<\/si\s*>/gi, m;
    while ((m = re.exec(xml))) out.push(textElements(m[1], 't').join(''));
    return out;
  }
  async function readCells(zip, sheetPath, strings) {
    var xml = await read(zip, sheetPath); if (!xml) return new Map();
    var cells = new Map(), re = /<c\b([^>]*?)(?:\s*\/\s*>|>([\s\S]*?)<\/c\s*>)/gi, m;
    while ((m = re.exec(xml))) {
      var address = attr(m[1], 'r'); if (!address) continue;
      var type = attr(m[1], 't'), body = m[2] || '', value = textElements(body, 'v')[0] || '', formula = textElements(body, 'f')[0] || '';
      if (type === 's') value = strings[Number(value)] === undefined ? value : strings[Number(value)];
      else if (type === 'inlineStr') value = textElements(body, 't').join('');
      else if (type === 'b') value = value === '1' ? 'TRUE' : 'FALSE';
      else value = unescapeXml(value);
      cells.set(address, { value: value, formula: formula });
    }
    return cells;
  }
  function compareCellMaps(before, after, sheetName, compareFormulas) {
    var addresses = new Set(); before.forEach(function (_, k) { addresses.add(k); }); after.forEach(function (_, k) { addresses.add(k); });
    var sorted = Array.from(addresses).sort(function (a, b) { return a.localeCompare(b, undefined, { numeric: true }); }), rows = [];
    sorted.forEach(function (address) {
      var oldCell = before.get(address), newCell = after.get(address);
      if (!oldCell) { rows.push({ type: 'added', sheet: sheetName, cell: address, oldValue: '', newValue: newCell.value, oldFormula: '', newFormula: newCell.formula }); return; }
      if (!newCell) { rows.push({ type: 'removed', sheet: sheetName, cell: address, oldValue: oldCell.value, newValue: '', oldFormula: oldCell.formula, newFormula: '' }); return; }
      if (oldCell.value !== newCell.value) rows.push({ type: 'value-changed', sheet: sheetName, cell: address, oldValue: oldCell.value, newValue: newCell.value, oldFormula: oldCell.formula, newFormula: newCell.formula });
      else if (compareFormulas && oldCell.formula !== newCell.formula) rows.push({ type: 'formula-changed', sheet: sheetName, cell: address, oldValue: oldCell.value, newValue: newCell.value, oldFormula: oldCell.formula, newFormula: newCell.formula });
      else rows.push({ type: 'unchanged', sheet: sheetName, cell: address, oldValue: oldCell.value, newValue: newCell.value, oldFormula: oldCell.formula, newFormula: newCell.formula });
    });
    return rows;
  }
  async function diffXlsx(buf1, buf2, options) {
    var opts = options || {}, compareFormulas = opts.compareFormulas !== false, z1 = await loadZip(buf1), z2 = await loadZip(buf2);
    var sheets1 = await readWorkbook(z1), sheets2 = await readWorkbook(z2), map1 = new Map(), map2 = new Map();
    sheets1.forEach(function (s) { map1.set(s.name, s); }); sheets2.forEach(function (s) { map2.set(s.name, s); });
    var strings1 = await sharedStrings(z1), strings2 = await sharedStrings(z2), rows = [];
    for (var i = 0; i < sheets1.length; i++) if (!map2.has(sheets1[i].name)) rows.push({ type: 'removed', sheet: sheets1[i].name, cell: '', oldValue: 'Sheet đã xóa', newValue: '', oldFormula: '', newFormula: '' });
    for (var j = 0; j < sheets2.length; j++) if (!map1.has(sheets2[j].name)) rows.push({ type: 'added', sheet: sheets2[j].name, cell: '', oldValue: '', newValue: 'Sheet mới', oldFormula: '', newFormula: '' });
    for (var k = 0; k < sheets1.length; k++) {
      var oldSheet = sheets1[k], newSheet = map2.get(oldSheet.name); if (!newSheet) continue;
      var cells1 = await readCells(z1, oldSheet.path, strings1), cells2 = await readCells(z2, newSheet.path, strings2);
      rows = rows.concat(compareCellMaps(cells1, cells2, oldSheet.name, compareFormulas));
    }
    var out = { kind: 'excel', rows: rows, summary: summary(rows), note: '', compareFormulas: compareFormulas };
    out.sheets = { before: sheets1.map(function (s) { return s.name; }), after: sheets2.map(function (s) { return s.name; }) };
    return out;
  }
  function csvField(value) { return '"' + String(value === undefined || value === null ? '' : value).replace(/"/g, '""') + '"'; }
  function exportDiffCsv(result) {
    var columns = result.kind === 'word' ? ['type','oldText','newText'] : ['type','sheet','cell','oldValue','newValue','oldFormula','newFormula'];
    var lines = [columns.map(csvField).join(',')];
    result.rows.forEach(function (row) { lines.push(columns.map(function (key) { return csvField(row[key]); }).join(',')); });
    return '\uFEFF' + lines.join('\r\n') + '\r\n';
  }
  function exportDiffTxt(result) {
    var s = result.summary, lines = ['Tóm tắt so sánh', '+Thêm: ' + s.added, '-Xóa: ' + s.removed, '~Sửa: ' + s.changed];
    if (result.note) lines.push('Ghi chú: ' + result.note);
    result.rows.forEach(function (row) {
      if (row.type === 'unchanged') return;
      if (result.kind === 'word') lines.push((row.type === 'added' ? '+ ' : row.type === 'removed' ? '- ' : '~ ') + (row.type === 'removed' ? row.oldText : row.newText));
      else lines.push((row.type === 'added' ? '+ ' : row.type === 'removed' ? '- ' : '~ ') + (row.sheet || '') + (row.cell ? '!' + row.cell : '') + ': ' + (row.oldValue || '') + (row.oldFormula ? ' [' + row.oldFormula + ']' : '') + ' → ' + (row.newValue || '') + (row.newFormula ? ' [' + row.newFormula + ']' : ''));
    });
    return lines.join('\n');
  }
  function getDiffPage(result, offset, limit, filter) {
    var rows = result.rows;
    if (filter === 'changed') rows = rows.filter(function (r) { return r.type !== 'unchanged'; });
    else if (filter === 'added') rows = rows.filter(function (r) { return r.type === 'added'; });
    else if (filter === 'removed') rows = rows.filter(function (r) { return r.type === 'removed'; });
    var start = Math.max(0, offset || 0), size = Math.max(1, limit || 300);
    return { rows: rows.slice(start, start + size), total: rows.length, next: Math.min(start + size, rows.length) };
  }
  var api = { diffDocx: diffDocx, diffXlsx: diffXlsx, exportDiffCsv: exportDiffCsv, exportDiffTxt: exportDiffTxt, getDiffPage: getDiffPage, paragraphs: paragraphs };
  root.OfficeDiff = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
}(typeof self !== 'undefined' ? self : globalThis));
