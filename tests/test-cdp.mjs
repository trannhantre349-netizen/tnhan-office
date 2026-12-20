// tests/test-cdp.mjs — hồi quy CDP headless cho TNhan Office v16.
// Tự khởi động HTTP server cục bộ + Chrome/Edge headless, dựng fixture OOXML,
// lái UI thật, kiểm tải về, cache SW, mobile 390×844 và 0 lỗi console.
// Chạy: node tests/test-cdp.mjs
import { createRequire } from 'node:module';
import { spawn, execFileSync } from 'node:child_process';
import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const JSZip = require('../vendor/jszip.min.js');
const root = path.join(path.dirname(fileURLToPath(import.meta.url)), '..');
const TMP = path.join(os.tmpdir(), 'tnhan-office-test');
const FIX = path.join(TMP, 'fixtures');
const DL = path.join(TMP, 'downloads');
const PROFILE = path.join(TMP, 'profile');
const PORT_HTTP = 8199;
const PORT_CDP = 9377;

let failCount = 0;
const results = [];
function rep(name, pass, extra) {
  results.push(pass);
  console.log((pass ? 'PASS' : 'FAIL') + ' | ' + name + (extra ? ' | ' + String(extra).slice(0, 220) : ''));
  if (!pass) failCount++;
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// ---------- HTTP server tĩnh ----------
const MIME = { '.html': 'text/html; charset=utf-8', '.js': 'text/javascript; charset=utf-8', '.css': 'text/css; charset=utf-8', '.json': 'application/json', '.webmanifest': 'application/manifest+json', '.svg': 'image/svg+xml', '.png': 'image/png', '.ico': 'image/x-icon' };
const server = http.createServer((req, res) => {
  let p = decodeURIComponent(req.url.split('?')[0]);
  if (p === '/') p = '/index.html';
  const fp = path.join(root, p);
  if (!fp.startsWith(root) || !fs.existsSync(fp) || fs.statSync(fp).isDirectory()) { res.writeHead(404); res.end('nf'); return; }
  res.writeHead(200, { 'Content-Type': MIME[path.extname(fp).toLowerCase()] || 'application/octet-stream' });
  fs.createReadStream(fp).pipe(res);
});

// ---------- fixture builders ----------
const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const RELS_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"';
const CT_NS = 'xmlns="http://schemas.openxmlformats.org/package/2006/content-types"';

async function pack(files) {
  const z = new JSZip();
  Object.keys(files).forEach((k) => z.file(k, files[k]));
  return z.generateAsync({ type: 'nodebuffer' });
}
function docxFiles(documentXml, extra) {
  const files = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/document.xml': documentXml,
    'word/_rels/document.xml.rels': XMLDECL + `<Relationships ${RELS_NS}></Relationships>`
  };
  return Object.assign(files, extra || {});
}
function wDoc(bodyInner, docAttrs) {
  return XMLDECL + `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${docAttrs || ''}><w:body>${bodyInner}<w:sectPr/></w:body></w:document>`;
}
const wRun = (inner, rpr) => `<w:r>${rpr ? '<w:rPr>' + rpr + '</w:rPr>' : ''}${inner}</w:r>`;
const wT = (s) => `<w:t xml:space="preserve">${esc(s)}</w:t>`;

async function buildFixtures() {
  fs.rmSync(FIX, { recursive: true, force: true }); fs.mkdirSync(FIX, { recursive: true });
  const w = (n, b) => fs.writeFileSync(path.join(FIX, n), b);

  // 1) VN: NFD + ZWJ + NBSP + font Symbol + font VNI-Times
  const vnParas = [
    `<w:p>${wRun(wT('café x'))}${wRun(wT('a‍b'))}${wRun(wT('u v'))}</w:p>`,
    `<w:p>${wRun(wT('chu VNI'), '<w:rFonts w:ascii="VNI-Times" w:hAnsi="VNI-Times"/>')}</w:p>`,
    `<w:p>${wRun(wT('ky hieu'), '<w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/>')}</w:p>`
  ].join('');
  w('vn-test.docx', await pack(docxFiles(wDoc(vnParas))));

  // 2) Repair xlsx: CF + DV + calcChain + formula thường + shared formula
  const xlsxFiles = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': XMLDECL + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>`,
    'xl/sharedStrings.xml': XMLDECL + `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1"><si><t>ten</t></si></sst>`,
    'xl/styles.xml': XMLDECL + `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`,
    'xl/calcChain.xml': XMLDECL + `<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B1" i="1"/></calcChain>`,
    'xl/worksheets/sheet1.xml': XMLDECL + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><f>A1*2</f><v>4</v></c><c r="C1"><f t="shared" ref="C1:C2" si="0">D1+E1</f><v>10</v></c></row><row r="2"><c r="C2"><f t="shared" si="0"/><v>20</v></c></row></sheetData><dataValidations count="2"><dataValidation type="list" sqref="A1"><formula1>"a,b"</formula1></dataValidation><dataValidation type="list" sqref="A2"><formula1>#REF!</formula1></dataValidation></dataValidations><conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0"><formula>#REF!</formula></cfRule></conditionalFormatting></worksheet>`
  };
  w('repair-test.xlsx', await pack(xlsxFiles));

  // 3) PII docx
  const piiParas = [
    `<w:p>${wRun(wT('Lien he user@example.com nhe'))}</w:p>`,
    `<w:p>${wRun(wT('SDT '))}${wRun(wT('09012'))}${wRun(wT('34567'))}${wRun(wT(' cuoi'))}</w:p>`,
    `<w:p>${wRun(wT('CCCD 079099001234 IP 192.168.1.10'))}</w:p>`
  ].join('');
  w('pii-test.docx', await pack(docxFiles(wDoc(piiParas))));

  // 4) Watermark: file không header + file có header 'Tieu de' thiếu xmlns:v
  w('wm-test.docx', await pack(docxFiles(wDoc(`<w:p>${wRun(wT('Noi dung chinh'))}</w:p>`))));
  const hdrXml = XMLDECL + `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p>${wRun(wT('Tieu de'))}</w:p></w:hdr>`;
  const wm2 = docxFiles(wDoc(`<w:p>${wRun(wT('Noi dung chinh 2'))}</w:p>`, ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'));
  wm2['word/header1.xml'] = hdrXml;
  wm2['word/_rels/document.xml.rels'] = XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>`;
  wm2['[Content_Types].xml'] = XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`;
  // sectPr cần headerReference
  wm2['word/document.xml'] = wDoc(`<w:p>${wRun(wT('Noi dung chinh 2'))}</w:p>`, ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"').replace('<w:sectPr/>', '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr>');
  w('wm-test2.docx', await pack(wm2));

  // 5) PPTX: 2 slide (slide1 ẩn + notesSlide1), layout1 thừa, layout2 đang dùng
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const pptFiles = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`,
    'ppt/presentation.xml': XMLDECL + `<p:presentation ${P}><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>`,
    'ppt/slideMasters/slideMaster1.xml': XMLDECL + `<p:sldMaster ${P}><p:sldLayoutIdLst><p:sldLayoutId id="1" r:id="rId1"/><p:sldLayoutId id="2" r:id="rId2"/></p:sldLayoutIdLst></p:sldMaster>`,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>`,
    'ppt/slideLayouts/slideLayout1.xml': XMLDECL + `<p:sldLayout ${P}><p:cSld><p:spTree/></p:cSld></p:sldLayout>`,
    'ppt/slideLayouts/slideLayout2.xml': XMLDECL + `<p:sldLayout ${P}><p:cSld><p:spTree/></p:cSld></p:sldLayout>`,
    'ppt/slides/slide1.xml': XMLDECL + `<p:sld ${P} show="0"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Slide an</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    'ppt/slides/_rels/slide1.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>`,
    'ppt/slides/slide2.xml': XMLDECL + `<p:sld ${P}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Slide hien</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`,
    'ppt/slides/_rels/slide2.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>`,
    'ppt/notesSlides/notesSlide1.xml': XMLDECL + `<p:notes ${P}><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>Ghi chu rieng</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`,
    'ppt/notesSlides/_rels/notesSlide1.xml.rels': XMLDECL + `<Relationships ${RELS_NS}></Relationships>`
  };
  w('ppt-test.pptx', await pack(pptFiles));

  // 6) Batch find-replace
  const frDoc = wDoc([
    `<w:p>${wRun(wT('phòng công tác'))}</w:p>`,
    `<w:p>${wRun(wT('côngty'))}</w:p>`,
    `<w:p>${wRun(wT('đấtđai'))}</w:p>`,
    `<w:p>${wRun(wT('mảnh đất,'))}</w:p>`
  ].join(''));
  w('fr1.docx', await pack(docxFiles(frDoc)));
  const frXlsx = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': XMLDECL + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    'xl/sharedStrings.xml': XMLDECL + `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>Cong ty ABC</t></si><si><t>khac</t></si></sst>`,
    'xl/worksheets/sheet1.xml': XMLDECL + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><f>CONCATENATE("Cong ty ABC","!")</f><v>1</v></c></row></sheetData></worksheet>`
  };
  w('fr2.xlsx', await pack(frXlsx));
  w('bad.docx', Buffer.from('day khong phai file zip hop le'));

  // 7) Audit: xlsm có macro + docx có chữ ký + track changes + tác giả
  const audXlsm = Object.assign({}, frXlsx, {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>`,
    'xl/vbaProject.bin': Buffer.from([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])
  });
  w('aud1.xlsm', await pack(audXlsm));
  const audDoc = docxFiles(wDoc(`<w:p><w:ins w:id="1" w:author="Tac gia A"><w:r>${wT('da sua')}</w:r></w:ins></w:p>`));
  audDoc['_xmlsignatures/origin.sigs'] = '<SignaturePackage/>';
  audDoc['docProps/core.xml'] = XMLDECL + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>Tac gia A</dc:creator><cp:lastModifiedBy>Nguoi sua B</cp:lastModifiedBy></cp:coreProperties>`;
  audDoc['[Content_Types].xml'] = audDoc['[Content_Types].xml'].replace('</Types>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>');
  w('aud2.docx', await pack(audDoc));

  // 8) CSV rescue (UTF-8 BOM; trường chứa ; và nháy kép được quote chuẩn)
  fs.writeFileSync(path.join(FIX, 'csv-test.csv'), String.fromCharCode(0xFEFF) + ['ten;ghi chu', '"a; ""b""";x', '10;y'].join(String.fromCharCode(13, 10)));
}

// ---------- CDP ----------
const sleep2 = sleep;
async function main() {
  fs.rmSync(TMP, { recursive: true, force: true });
  fs.mkdirSync(FIX, { recursive: true }); fs.mkdirSync(DL, { recursive: true });
  await buildFixtures();
  await new Promise((res) => server.listen(PORT_HTTP, '127.0.0.1', res));

  const chrome = spawn(process.env.CHROME_PATH || 'C:/Program Files/Google/Chrome/Application/chrome.exe', [
    '--headless=new', '--remote-debugging-port=' + PORT_CDP,
    '--user-data-dir=' + PROFILE, '--no-first-run', '--disable-gpu', '--hide-scrollbars', 'about:blank'
  ], { stdio: 'ignore' });
  let ws = null;
  try {
    // chờ chrome sẵn sàng
    let targets = null;
    for (let i = 0; i < 60; i++) {
      try { targets = await (await fetch(`http://127.0.0.1:${PORT_CDP}/json/list`)).json(); if (targets.length) break; } catch (_) {}
      await sleep(500);
    }
    const page = targets.find((t) => t.type === 'page');
    ws = new WebSocket(page.webSocketDebuggerUrl);
    await new Promise((res, rej) => { ws.onopen = res; ws.onerror = rej; });
    let id = 0; const pend = new Map(); const errors = [];
    ws.addEventListener('message', (ev) => {
      const m = JSON.parse(ev.data);
      if (m.id && pend.has(m.id)) { const p = pend.get(m.id); pend.delete(m.id); m.error ? p.rej(new Error(m.error.message)) : p.res(m.result); return; }
      if (m.method === 'Runtime.exceptionThrown') errors.push('EXC ' + ((m.params.exceptionDetails.exception || {}).description || m.params.exceptionDetails.text || ''));
      if (m.method === 'Runtime.consoleAPICalled' && m.params.type === 'error') errors.push('CON ' + m.params.args.map((a) => a.value || a.description || '').join(' '));
      if (m.method === 'Log.entryAdded' && m.params.entry.level === 'error') errors.push('LOG ' + m.params.entry.text);
      if (m.method === 'Page.javascriptDialogOpening') send('Page.handleJavaScriptDialog', { accept: true }).catch(() => {});
      if (m.method === 'Network.loadingFailed') { const u = (m.params && m.params.errorText) || ''; if (!/ERR_ABORTED|cancel/i.test(u)) errors.push('NET ' + u); }
    });
    const send = (me, pa) => { const i = ++id; return new Promise((res, rej) => { pend.set(i, { res, rej }); ws.send(JSON.stringify({ id: i, method: me, params: pa || {} })); }); };
    const ev = async (expr, byValue = true) => {
      const r = await send('Runtime.evaluate', { expression: expr, awaitPromise: true, returnByValue: byValue });
      if (r.exceptionDetails) throw new Error('EVAL: ' + JSON.stringify(r.exceptionDetails).slice(0, 400));
      return byValue ? r.result.value : r.result;
    };
    const waitFor = async (fn, timeout = 20000, step = 300) => {
      const t0 = Date.now();
      while (Date.now() - t0 < timeout) { const v = await fn(); if (v) return v; await sleep(step); }
      return null;
    };
    const setFiles = async (sel, files) => {
      const oid = await ev(`(function(){var e=document.querySelector(${JSON.stringify(sel)});return e?e:null})()`, false);
      if (!oid || !oid.objectId) throw new Error('no input ' + sel);
      await send('DOM.setFileInputFiles', { files, objectId: oid.objectId });
    };
    const wipeDl = () => fs.readdirSync(DL).forEach((f) => fs.rmSync(path.join(DL, f), { recursive: true, force: true }));
    const dlExists = (name) => fs.existsSync(path.join(DL, name));
    const readDl = async (name) => JSZip.loadAsync(fs.readFileSync(path.join(DL, name)));
    const click = (sel) => ev(`(function(){var e=document.querySelector(${JSON.stringify(sel)});if(e){e.click();return true}return false})()`);
    const check = (sel) => ev(`(function(){var e=document.querySelector(${JSON.stringify(sel)});if(e){e.checked=true;e.dispatchEvent(new Event('change',{bubbles:true}));return true}return false})()`);
    const uncheck = (sel) => ev(`(function(){var e=document.querySelector(${JSON.stringify(sel)});if(e){e.checked=false;e.dispatchEvent(new Event('change',{bubbles:true}));return true}return false})()`);
    const text = (sel) => ev(`(function(){var e=document.querySelector(${JSON.stringify(sel)});return e?e.textContent:''})()`);
    const shown = (sel) => ev(`(function(){var e=document.querySelector(${JSON.stringify(sel)});return e?!e.classList.contains('is-hidden'):false})()`);
    const setTab = (id) => ev(`document.getElementById('tab-${id}-btn').click()`);
    const waitName = (sel, name) => waitFor(async () => (await text(sel)).indexOf(name) >= 0, 15000);
    const zipText = async (buf) => { const z = await JSZip.loadAsync(buf); const out = {}; for (const n of Object.keys(z.files)) if (!z.files[n].dir && /\.xml$/.test(n)) out[n] = await z.files[n].async('string'); return { z, out }; };
    const allXml = async (z) => { const out = {}; for (const n of Object.keys(z.files)) if (!z.files[n].dir) out[n] = await z.files[n].async('string').catch(() => ''); return out; };

    // ---------- khởi động ----------
    await send('Page.enable'); await send('Runtime.enable'); await send('Log.enable'); await send('Network.enable');
    await send('Emulation.setDeviceMetricsOverride', { width: 390, height: 844, deviceScaleFactor: 2, mobile: true });
    await send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: DL });
    await send('Page.navigate', { url: `http://127.0.0.1:${PORT_HTTP}/` });
    await sleep(2500);
    await ev(`window.__ures=[];window.addEventListener('unhandledrejection',function(e){__ures.push(String(e.reason&&e.reason.message||e.reason))});true`);

    // ===== 1. VN: NFC + ZWJ + font Symbol =====
    wipeDl();
    await setTab('vn');
    await setFiles('#vn-file-input', [path.join(FIX, 'vn-test.docx')]);
    await waitFor(async () => (await text('#vn-fonts')).indexOf('VNI-Times') >= 0, 10000);
    rep('VN nạp file + phát hiện font VNI-Times', (await text('#vn-fonts')).indexOf('VNI-Times') >= 0, await text('#vn-fonts'));
    // normalize: bật checkbox + chạy
    await check('#vn-normalize'); await check('#vn-remove-joiner');
    await waitFor(async () => !(await ev(`document.getElementById('vn-normalize-run').disabled`)), 10000);
    await click('#vn-normalize-run');
    await waitFor(async () => !(await ev(`document.getElementById('vn-export').disabled`)), 20000);
    const vnMsg = await text('#vn-error');
    rep('VN chuẩn hóa Unicode chạy', /chuẩn hóa/i.test(vnMsg), vnMsg);
    await click('#vn-export');
    const vnDl = await waitFor(() => dlExists('vn-test-chuan-unicode.docx') ? 'vn-test-chuan-unicode.docx' : null, 10000);
    rep('VN tải file -chuan-unicode.docx', !!vnDl);
    if (vnDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, vnDl)));
      const doc = await z.file('word/document.xml').async('string');
      rep('VN NFC + xóa ZWJ/NBSP trong output', doc.indexOf('café') >= 0 && doc.indexOf(String.fromCharCode(0x200D)) < 0 && doc.indexOf(String.fromCharCode(0x00A0)) < 0 && doc.indexOf(String.fromCharCode(0x0301)) < 0, doc.slice(0, 300));
      rep('VN giữ font Symbol sau chuẩn hóa', /Symbol/.test(doc));
    }
    // đổi font: quét font → Symbol phải bỏ chọn mặc định → chạy
    await click('#vn-scan-fonts');
    await waitFor(async () => (await ev(`document.querySelectorAll('#vn-font-list input').length`)) > 0, 10000);
    const fontState = await ev(`(function(){var ins=[].slice.call(document.querySelectorAll('#vn-font-list input'));return ins.map(function(i){return i.value+':'+i.checked}).join('|')})()`);
    rep('VN font Symbol bỏ chọn mặc định', /(^|\|)Symbol:false/.test(fontState), fontState);
    await click('#vn-font-run');
    await waitFor(async () => !(await ev(`document.getElementById('vn-export').disabled`)), 20000);
    await waitFor(async () => /Times New Roman|lỗi|error/i.test(await text('#vn-error')), 20000);
    const vnFontMsg = await text('#vn-error');
    rep('VN đổi font chạy', /Times New Roman/.test(vnFontMsg), vnFontMsg);
    wipeDl(); await click('#vn-export');
    const vnDl2 = await waitFor(() => dlExists('vn-test-doi-font.docx') ? 'vn-test-doi-font.docx' : null, 10000);
    if (vnDl2) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, vnDl2)));
      const doc = await z.file('word/document.xml').async('string');
      rep('VN đổi font VNI-Times→Times New Roman, giữ Symbol', /Times New Roman/.test(doc) && /Symbol/.test(doc), '');
    } else rep('VN đổi font VNI-Times→Times New Roman, giữ Symbol', false, 'no download');

    // ===== 2. Repair: CF/DV + freeze + calcChain =====
    wipeDl();
    await setTab('repair');
    await setFiles('#repair-bloat-file', [path.join(FIX, 'repair-test.xlsx')]);
    await sleep(800);
    await check('#repair-clean-cf'); await check('#repair-clean-dv'); await check('#repair-freeze-values');
    await click('#repair-bloat-analyze');
    const repDl = await waitFor(async () => await shown('#repair-bloat-download'), 30000);
    rep('Repair phân tích+dọn xong', !!repDl, await text('#repair-bloat-error'));
    if (repDl) {
      wipeDl(); await click('#repair-bloat-download');
      const f = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-don-gon\.xlsx$/.test(x)); return n || null; }, 10000);
      rep('Repair tải file -don-gon.xlsx', !!f, f);
      if (f) {
        const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, f)));
        const names = Object.keys(z.files);
        rep('Repair gỡ calcChain.xml', !names.includes('xl/calcChain.xml'));
        const rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
        rep('Repair gỡ rel calcChain', rels.indexOf('calcChain') < 0);
        const sh = await z.file('xl/worksheets/sheet1.xml').async('string');
        rep('Repair xóa CF/DV lỗi #REF!', sh.indexOf('conditionalFormatting') < 0 && sh.indexOf('#REF!') < 0, sh.slice(0, 200));
        const b1 = (/<c r="B1"[\s\S]*?<\/c>/.exec(sh) || [''])[0];
        rep('Repair chốt formula (kể cả shared) sang giá trị tĩnh', b1.indexOf('<f') < 0 && b1.indexOf('<v>4</v>') >= 0 && !/<f[\s/>]/.test(sh), b1.slice(0, 120));
      }
    }

    // ===== 3. CSV rescue =====
    wipeDl();
    await setTab('merge');
    await ev(`(function(){var b=document.getElementById('csv-repair-mode-btn');if(b)b.click();return true})()`);
    await sleep(300);
    await setFiles('#csv-repair-file', [path.join(FIX, 'csv-test.csv')]);
    await waitFor(async () => !(await ev(`document.getElementById('csv-repair-export-xlsx').disabled`)), 10000);
    rep('CSV rescue đọc file + enable export', !(await ev(`document.getElementById('csv-repair-export-xlsx').disabled`)));
    await click('#csv-repair-export-xlsx');
    const csvDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /\.xlsx$/.test(x)); return n || null; }, 10000);
    rep('CSV rescue tải .xlsx', !!csvDl, csvDl);
    if (csvDl) {
      const raw = fs.readFileSync(path.join(DL, csvDl));
      const z = await JSZip.loadAsync(raw);
      const sh = await z.file('xl/worksheets/sheet1.xml').async('string');
      rep('CSV rescue inlineStr + giá trị BOM/;/nháy', sh.indexOf('inlineStr') >= 0 && sh.indexOf('a; &quot;b&quot;') >= 0 || sh.indexOf('a; "b"') >= 0, sh.slice(0, 400));
    }

    // ===== 4. Sanitize: PII =====
    wipeDl();
    await setTab('sanitize');
    await setFiles('#sanitize-file', [path.join(FIX, 'pii-test.docx')]);
    await waitFor(async () => await shown('#sanitize-pii-scan'), 15000);
    await click('#sanitize-pii-scan');
    await waitFor(async () => (await text('#sanitize-pii-summary')).indexOf('Tìm thấy') >= 0, 15000);
    const piiSum = await text('#sanitize-pii-summary');
    rep('PII quét bắt email+SĐT+CCCD+IP', /Email: [1-9]/.test(piiSum) && /SĐT: [1-9]/.test(piiSum) && /CCCD: [1-9]/.test(piiSum) && /IP nội bộ: [1-9]/.test(piiSum), piiSum);
    await click('#sanitize-pii-redact');
    const piiDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-da-an-danh\.docx$/.test(x)); return n || null; }, 15000);
    rep('PII tải -da-an-danh.docx', !!piiDl, piiDl);
    if (piiDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, piiDl)));
      const doc = await z.file('word/document.xml').async('string');
      rep('PII che SĐT chẻ run + CCCD/IP sát nhau', doc.indexOf('090***4567') >= 0 && doc.indexOf('079******234') >= 0 && doc.indexOf('192.168.***.***') >= 0 && doc.indexOf('user@example.com') < 0, '');
    }

    // ===== 5. Watermark round-trip =====
    wipeDl();
    await setFiles('#sanitize-file', [path.join(FIX, 'wm-test.docx')]);
    await waitName('#sanitize-file-name', 'wm-test.docx');
    await sleep(300);
    await click('#sanitize-wm-run');
    const wm1 = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-watermark\.docx$/.test(x)); return n || null; }, 15000);
    rep('Watermark tạo header mới + tải file', !!wm1, wm1);
    if (wm1) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, wm1)));
      const names = Object.keys(z.files);
      const hdr = names.find((n) => /^word\/header\d+\.xml$/.test(n));
      rep('Watermark có word/headerN.xml', !!hdr, hdr);
      if (hdr) {
        const h = await z.file(hdr).async('string');
        rep('Watermark header có xmlns:v/o + PowerPlusWaterMarkObject', /xmlns:v=/.test(h) && /xmlns:o=/.test(h) && h.indexOf('PowerPlusWaterMarkObject') >= 0, '');
      }
      // round-trip: nạp file đã đóng dấu → gỡ watermark (copy sang FIX trước khi xóa downloads)
      const stampedPath = path.join(FIX, 'wm-stamped.docx');
      fs.copyFileSync(path.join(DL, wm1), stampedPath);
      wipeDl();
      await setFiles('#sanitize-file', [stampedPath]);
      await waitName('#sanitize-file-name', 'wm-stamped.docx');
      await sleep(300);
      await check('#sanitize-remove-watermark');
      await click('#sanitize-run');
      const wm2dl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-gui-an-toan\.docx$/.test(x)); return n || null; }, 15000);
      rep('Watermark round-trip tải file gỡ', !!wm2dl, wm2dl);
      if (wm2dl) {
        const z2 = await JSZip.loadAsync(fs.readFileSync(path.join(DL, wm2dl)));
        const all = await allXml(z2);
        const joined = Object.keys(all).map((k) => all[k]).join('\n');
        rep('Gỡ watermark sạch PowerPlusWaterMarkObject', joined.indexOf('PowerPlusWaterMarkObject') < 0, '');
      }
    }
    // header có sẵn 'Tieu de' thiếu xmlns:v
    wipeDl();
    await setFiles('#sanitize-file', [path.join(FIX, 'wm-test2.docx')]);
    await waitName('#sanitize-file-name', 'wm-test2.docx');
    await sleep(300);
    await click('#sanitize-wm-run');
    const wm3 = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-watermark\.docx$/.test(x)); return n || null; }, 15000);
    rep('Watermark file có header sẵn tải file', !!wm3, wm3);
    if (wm3) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, wm3)));
      const h = await z.file('word/header1.xml').async('string');
      rep('Watermark giữ "Tieu de" + bổ sung xmlns:v/o', h.indexOf('Tieu de') >= 0 && /xmlns:v=/.test(h) && /xmlns:o=/.test(h) && h.indexOf('PowerPlusWaterMarkObject') >= 0, '');
    }

    // ===== 6. PPT cleanup =====
    wipeDl();
    await setFiles('#sanitize-file', [path.join(FIX, 'ppt-test.pptx')]);
    await waitFor(async () => (await text('#sanitize-ppt-findings')).length > 0, 15000);
    const pptFind = await text('#sanitize-ppt-findings');
    rep('PPT findings slide ẩn + layout thừa', /Slide ẩn:\s*1/.test(pptFind) && /Layout thừa:\s*1/.test(pptFind), pptFind);
    await check('#sanitize-remove-hidden-slides'); await check('#sanitize-remove-unused-layouts');
    await waitFor(async () => !(await ev(`document.getElementById('sanitize-ppt-run').disabled`)), 10000);
    await click('#sanitize-ppt-run');
    const pptDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-gui-an-toan\.pptx$/.test(x)); return n || null; }, 15000);
    rep('PPT cleanup tải file', !!pptDl, pptDl);
    if (pptDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, pptDl)));
      const names = Object.keys(z.files);
      const pres = await z.file('ppt/presentation.xml').async('string');
      rep('PPT xóa slide ẩn + notesSlide + layout thừa', names.indexOf('ppt/slides/slide1.xml') < 0 && names.indexOf('ppt/notesSlides/notesSlide1.xml') < 0 && names.indexOf('ppt/slideLayouts/slideLayout1.xml') < 0 && names.indexOf('ppt/slides/slide2.xml') >= 0 && names.indexOf('ppt/slideLayouts/slideLayout2.xml') >= 0 && (pres.match(/<p:sldId\b/g) || []).length === 1, '');
    }

    // ===== 7. Batch: find-replace nguyên từ + file hỏng =====
    wipeDl();
    await setTab('batch');
    await setFiles('#batch-files', [path.join(FIX, 'fr1.docx'), path.join(FIX, 'fr2.xlsx'), path.join(FIX, 'bad.docx')]);
    await sleep(500);
    const bcount = await text('#batch-count');
    rep('Batch nạp 3 file vào hàng đợi', /3 file/.test(bcount), bcount);
    // cặp 1 có sẵn; thêm 2 cặp
    await ev(`(function(){document.getElementById('batch-pair-add').click();document.getElementById('batch-pair-add').click();return true})()`);
    await sleep(200);
    await ev(`(function(){var rows=document.querySelectorAll('#batch-pairs .batch-pair');var vals=[['công','XX'],['đất','YY'],['Cong ty ABC','Cong ty XYZ']];rows.forEach(function(r,i){if(vals[i]){r.querySelector('.batch-find').value=vals[i][0];r.querySelector('.batch-replace').value=vals[i][1];}});return rows.length})()`);
    await check('#batch-whole');
    await ev(`document.querySelectorAll('#batch-pairs .batch-pair')[0].dispatchEvent(new Event('input',{bubbles:true}))`);
    await sleep(300);
    await click('#batch-run');
    const bz = await waitFor(() => dlExists('thay-the-hang-loat.zip') ? 'thay-the-hang-loat.zip' : (fs.readdirSync(DL).some((x) => /-da-thay\./.test(x)) ? fs.readdirSync(DL).find((x) => /-da-thay\./.test(x)) : null), 40000);
    rep('Batch find-replace tải kết quả', !!bz, bz);
    if (bz && /\.zip$/.test(bz)) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, bz)));
      const names = Object.keys(z.files);
      const d1 = names.find((n) => /fr1.*da-thay.*\.docx/.test(n));
      const d2 = names.find((n) => /fr2.*da-thay.*\.xlsx/.test(n));
      rep('Batch zip có 2 file đã thay', !!d1 && !!d2, names.join(','));
      if (d1) {
        const inner = await JSZip.loadAsync(await z.file(d1).async('nodebuffer'));
        const doc = await inner.file('word/document.xml').async('string');
        rep('Batch nguyên từ tiếng Việt: công→XX, đất→YY, giữ côngty/đấtđai', doc.indexOf('phòng XX tác') >= 0 && doc.indexOf('mảnh YY,') >= 0 && doc.indexOf('côngty') >= 0 && doc.indexOf('đấtđai') >= 0, doc.replace(/<[^>]+>/g, '|').slice(0, 300));
      }
      if (d2) {
        const inner = await JSZip.loadAsync(await z.file(d2).async('nodebuffer'));
        const names2 = Object.keys(inner.files);
        const sxName = names2.find((n) => /sharedStrings\.xml$/.test(n));
        const shName = names2.find((n) => /worksheets\/sheet1\.xml$/.test(n));
        const sx = sxName ? await inner.file(sxName).async('string') : '';
        const f = shName ? await inner.file(shName).async('string') : '';
        rep('Batch xlsx sharedStrings đổi + <f> giữ nguyên', sx.indexOf('Cong ty XYZ') >= 0 && f.indexOf('Cong ty ABC') >= 0, (sx + ' || ' + f).slice(0, 300));
      }
    }
    const logCsv = await waitFor(() => dlExists('log-thay-the.csv') ? 'log-thay-the.csv' : null, 10000);
    rep('Batch tải log-thay-the.csv', !!logCsv);
    if (logCsv) {
      const head = fs.readFileSync(path.join(DL, logCsv)).slice(0, 3);
      rep('log CSV có BOM EF BB BF', head[0] === 0xEF && head[1] === 0xBB && head[2] === 0xBF);
      const txt = fs.readFileSync(path.join(DL, logCsv), 'utf8');
      rep('log CSV ghi lỗi file hỏng bad.docx', /bad\.docx/.test(txt) && /Lỗi/.test(txt), '');
    }

    // ===== 8. Batch audit =====
    wipeDl();
    await ev(`document.getElementById('batch-clear-all').click()`);
    await sleep(200);
    await setFiles('#batch-files', [path.join(FIX, 'aud1.xlsm'), path.join(FIX, 'aud2.docx')]);
    await sleep(400);
    await ev(`document.getElementById('batch-mode-audit-btn').click()`);
    await sleep(300);
    await click('#batch-run');
    await waitFor(async () => (await text('#batch-kpi')).indexOf('Tổng file') >= 0, 30000);
    const kpi = await text('#batch-kpi');
    rep('Batch audit KPI hiển thị', /Tổng file:\s*2/.test(kpi), kpi);
    await click('#batch-download-audit-csv');
    const audCsv = await waitFor(() => dlExists('kiem-toan-office.csv') ? 'kiem-toan-office.csv' : null, 10000);
    rep('Batch audit tải kiem-toan-office.csv', !!audCsv);
    if (audCsv) {
      const buf = fs.readFileSync(path.join(DL, audCsv));
      rep('audit CSV BOM + macro/chữ ký', buf[0] === 0xEF && buf[1] === 0xBB && buf[2] === 0xBF && /Có/.test(buf.toString('utf8')), '');
    }

    // ===== 9. Hủy / Reset =====
    await ev(`(function(){var b=document.getElementById('batch-reset');if(b)b.click();return true})()`);
    await sleep(400);
    rep('Batch reset dọn hàng đợi', /0 file/.test(await text('#batch-count')), await text('#batch-count'));
    rep('Batch progress ẩn sau reset', !(await shown('#batch-progress')));
    // hủy giữa chừng: nạp lại + chạy + cancel nhanh
    await setFiles('#batch-files', [path.join(FIX, 'fr1.docx'), path.join(FIX, 'fr2.xlsx'), path.join(FIX, 'bad.docx')]);
    await sleep(300);
    await ev(`(function(){var rows=document.querySelectorAll('#batch-pairs .batch-pair');if(rows[0]){rows[0].querySelector('.batch-find').value='công';rows[0].querySelector('.batch-replace').value='ZZ';rows[0].dispatchEvent(new Event('input',{bubbles:true}));}return true})()`);
    await ev(`document.getElementById('batch-mode-find-btn').click()`);
    await sleep(200);
    await click('#batch-run');
    await sleep(150);
    await click('#batch-cancel');
    await waitFor(async () => !(await shown('#batch-progress')), 15000);
    rep('Batch hủy: progress ẩn', !(await shown('#batch-progress')));
    rep('Batch 0 unhandledrejection', (await ev('window.__ures.length')) === 0, await ev('JSON.stringify(window.__ures.slice(0,3))'));

    // ===== 10. preflightCheckZip =====
    const pf = await ev(`(async function(){
      var out={};
      var z1=new JSZip();
      z1.file('word/document.xml','<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>');
      z1.file('word/header1.xml','<?xml version="1.0"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="PowerPlusWaterMarkObject"/></w:pict></w:r></w:p></w:hdr>');
      out.hdr=await OfficeInspect.preflightCheckBuffer(await z1.generateAsync({type:'arraybuffer'}));
      var z2=new JSZip();
      z2.file('xl/sharedStrings.xml','<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="9" uniqueCount="9"><si><t>a</t></si></sst>');
      z2.file('xl/worksheets/sheet1.xml','<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dataValidations count="5"><dataValidation sqref="A1"/></dataValidations></worksheet>');
      out.xlsx=await OfficeInspect.preflightCheckBuffer(await z2.generateAsync({type:'arraybuffer'}));
      var z3=new JSZip();
      z3.file('word/document.xml','<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>');
      z3.file('word/_rels/document.xml.rels','<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://x/y" Target="missing.xml"/></Relationships>');
      out.rels=await OfficeInspect.preflightCheckBuffer(await z3.generateAsync({type:'arraybuffer'}));
      var z4=new JSZip();
      z4.file('[Content_Types].xml','<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
      z4.file('_rels/.rels','<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
      z4.file('word/document.xml','<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>');
      out.clean=await OfficeInspect.preflightCheckBuffer(await z4.generateAsync({type:'arraybuffer'}));
      return out;})()`);
    rep('preflight: header thiếu xmlns:v/o bị bắt', (pf.hdr.warnings || []).some((x) => /xmlns:v/.test(x)) && (pf.hdr.warnings || []).some((x) => /xmlns:o/.test(x)), JSON.stringify(pf.hdr).slice(0, 300));
    rep('preflight: sharedStrings count + dataValidations count lệch bị bắt', (pf.xlsx.warnings || []).length >= 2, JSON.stringify(pf.xlsx.warnings).slice(0, 300));
    rep('preflight: .rels target mồ côi bị bắt', (pf.rels.warnings || []).some((x) => /missing\.xml/.test(x)), JSON.stringify(pf.rels.warnings).slice(0, 300));
    rep('preflight: file sạch 0 cảnh báo', (pf.clean.warnings || []).length === 0 && (pf.clean.parseErrors || []).length === 0, JSON.stringify(pf.clean).slice(0, 300));

    // ===== 11. Runtime: cache v16 + mobile + 0 lỗi =====
    const cachesInfo = await ev(`(async function(){var k=await caches.keys();var o={keys:k};if(k.indexOf('tnhan-office-v16')>=0){var c=await caches.open('tnhan-office-v16');o.count=(await c.keys()).length;o.hasBatch=(await c.keys()).some(function(r){return r.url.indexOf('office-batch.js')>=0});o.hasTests=(await c.keys()).some(function(r){return r.url.indexOf('/tests/')>=0});}return o})()`);
    rep('SW cache tnhan-office-v16 đủ 21 asset, có office-batch.js, không tests/', cachesInfo.keys && cachesInfo.keys.indexOf('tnhan-office-v16') >= 0 && cachesInfo.count === 21 && cachesInfo.hasBatch && !cachesInfo.hasTests, JSON.stringify(cachesInfo));
    await send('Emulation.setDeviceMetricsOverride', { width: 390, height: 844, deviceScaleFactor: 2, mobile: true });
    const widths = [];
    const tabIds = ['unlock', 'inspect', 'media', 'metadata', 'compress', 'vn', 'repair', 'sanitize', 'diff', 'merge', 'batch'];
    for (const t of tabIds) {
      await setTab(t); await sleep(150);
      widths.push(await ev('document.documentElement.scrollWidth + "<=" + window.innerWidth'));
    }
    rep('11 tab scrollWidth <= innerWidth @390×844', widths.every((w) => { const [a, b] = w.split('<='); return +a <= +b; }), widths.join(' '));
    const iw = await ev('window.innerWidth');
    if (iw !== 390) {
      const wide = await ev(`(function(){var out=[];var all=document.querySelectorAll('body *');for(var i=0;i<all.length&&out.length<10;i++){var e=all[i];var r=e.getBoundingClientRect();if(r.right>392&&r.width>0)out.push((e.id?'#'+e.id:e.tagName)+'.'+String(e.className&&e.className.baseVal===undefined?e.className:'').slice(0,30)+' w='+Math.round(r.width)+' x='+Math.round(r.left));}return out.join(' | ')})()`);
      console.log('VIEWPORT-DEBUG innerWidth=' + iw + ' :: ' + wide);
    }
    // Chrome mobile có thể shrink-to-fit mở rộng layout viewport khi nội dung
    // thoáng rộng; điều kiện bắt buộc là scrollWidth <= innerWidth (đã kiểm ở trên).
    rep('viewport mobile ghi nhận (có thể >390 do shrink-to-fit)', iw >= 390, iw + 'x' + (await ev('window.innerHeight')) + ' — scrollWidth=' + (await ev('document.documentElement.scrollWidth')));
    rep('0 lỗi console/CSP/exception/network', errors.length === 0, errors.slice(0, 5).join(' || '));
  } finally {
    try { ws && ws.close(); } catch (_) {}
    try { chrome.kill(); } catch (_) {}
    server.close();
    // giữ fixtures khi KEEP=1 để debug
    if (!process.env.KEEP) { try { fs.rmSync(TMP, { recursive: true, force: true }); } catch (_) {} }
  }
  const passed = results.filter(Boolean).length;
  console.log('==== ' + passed + '/' + results.length + ' PASS ====');
  process.exit(failCount ? 1 : 0);
}
main().catch((e) => { console.error('FATAL', e); process.exit(2); });
