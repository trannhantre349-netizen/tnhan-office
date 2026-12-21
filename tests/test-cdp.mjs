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
  audDoc['docProps/core.xml'] = XMLDECL + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>&lt;script&gt;alert(1)&lt;/script&gt;</dc:creator><cp:lastModifiedBy>A&amp;B'Co</cp:lastModifiedBy></cp:coreProperties>`;
  audDoc['[Content_Types].xml'] = audDoc['[Content_Types].xml'].replace('</Types>', '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>');
  w('aud2.docx', await pack(audDoc));

  // 8) CSV rescue (UTF-8 BOM; trường chứa ; và nháy kép được quote chuẩn)
  fs.writeFileSync(path.join(FIX, 'csv-test.csv'), String.fromCharCode(0xFEFF) + ['ten;ghi chu', '"a; ""b""";x', '10;y'].join(String.fromCharCode(13, 10)));

  // 9) .rels external targets: UNC + http (TargetMode External / prefix) + internal + &amp;
  const relsDoc = docxFiles(wDoc(`<w:p>${wRun(wT('Noi dung thuong'))}</w:p>`));
  relsDoc['word/_rels/document.xml.rels'] = XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="\\\\192.168.1.10\\share\\bao-cao.xlsx?a=1&amp;b=2" TargetMode="External"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="http://192.168.1.10/share/tai-lieu" TargetMode="External"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>`;
  w('rels-test.docx', await pack(relsDoc));

  // 10) Comments + Track Changes: docx (comments.xml + w:ins/w:del) và xlsx (comments1.xml)
  const cmDoc = docxFiles(wDoc(
    `<w:p><w:ins w:id="1" w:author="Tac gia A" w:date="2024-05-01T08:00:00Z"><w:r>${wT('doan da them')}</w:r></w:ins><w:del w:id="2" w:author="Tac gia B" w:date="2024-05-01T09:00:00Z"><w:r><w:delText>doan da xoa</w:delText></w:r></w:del></w:p>`
  ));
  cmDoc['word/comments.xml'] = XMLDECL + `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="0" w:author="Nguyen Van A" w:date="2024-05-02T10:00:00Z"><w:p><w:r><w:t>Binh luan mau</w:t></w:r></w:p></w:comment></w:comments>`;
  cmDoc['[Content_Types].xml'] = cmDoc['[Content_Types].xml'].replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>');
  w('cm-test.docx', await pack(cmDoc));
  const cmXlsx = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': XMLDECL + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/comments1.xml': XMLDECL + `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Alice</author></authors><commentList><comment ref="A1" author="Alice"><text><r><t>Chu thich o A1</t></r></text></comment></commentList></comments>`
  };
  w('cm-test.xlsx', await pack(cmXlsx));

  // 11) Excel 2 sheet (1 hidden) + definedName localSheetId + calcChain + dòng ẩn (1 trong vùng merge)
  const hidXlsx = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': XMLDECL + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="HienThi" sheetId="1" r:id="rId1"/><sheet name="An" sheetId="2" state="hidden" r:id="rId2"/></sheets><definedNames><definedName name="AnName" localSheetId="1">An!$A$1</definedName><definedName name="GlobalName">HienThi!$A$1</definedName><definedName name="KeepLocal" localSheetId="0">HienThi!$B$2</definedName></definedNames></workbook>`,
    'xl/_rels/workbook.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>`,
    'xl/calcChain.xml': XMLDECL + `<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="A1" i="1"/></calcChain>`,
    'xl/worksheets/sheet1.xml': XMLDECL + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:D4"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3" hidden="1"><c r="A3"><v>3</v></c></row><row r="4"><c r="A4"><v>4</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="B3:D4"/></mergeCells></worksheet>`,
    'xl/worksheets/sheet2.xml': XMLDECL + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>9</v></c></row></sheetData></worksheet>`
  };
  w('hidden-test.xlsx', await pack(hidXlsx));
  // chỉ còn 1 sheet veryHidden → phải từ chối xóa
  const hidOnly = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': XMLDECL + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="An" sheetId="1" state="veryHidden" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': XMLDECL + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`
  };
  w('hidden-only.xlsx', await pack(hidOnly));

  // 12) Excel external links + Power Query + công thức [1]...
  const extXlsx = {
    '[Content_Types].xml': XMLDECL + `<Types ${CT_NS}><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/><Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/><Override PartName="/xl/queryTables/queryTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>`,
    '_rels/.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': XMLDECL + `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><externalReferences><externalReference r:id="rIdExt"/></externalReferences></workbook>`,
    'xl/_rels/workbook.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/><Relationship Id="rIdConn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/></Relationships>`,
    'xl/externalLinks/externalLink1.xml': XMLDECL + `<externalBook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>10</v></cell></row></sheetData></sheetDataSet></externalBook>`,
    'xl/externalLinks/_rels/externalLink1.xml.rels': XMLDECL + `<Relationships ${RELS_NS}><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///D:/Data/Book1.xlsx" TargetMode="External"/></Relationships>`,
    'xl/connections.xml': XMLDECL + `<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" name="Query - Book1" type="5" refreshOnLoad="1"><dbpr:connection xmlns:dbpr="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray" connection="Provider=Microsoft.Mashup.OleDb;Data Source=$Workbook$"/></connection></connections>`,
    'xl/queryTables/queryTable1.xml': XMLDECL + `<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Table1" connectionId="1"/>`,
    'customXml/item1.xml': XMLDECL + `<DataMashup Part="1" xmlns="http://schemas.microsoft.com/office/2006/metadata/customXsd"><Version>1</Version></DataMashup>`,
    'xl/worksheets/sheet1.xml': XMLDECL + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>[1]Sheet1!A1*2</f><v>20</v></c></row></sheetData></worksheet>`
  };
  w('ext-test.xlsx', await pack(extXlsx));

  // 13) docx có 2 ảnh media giả lập
  const mediaDoc = docxFiles(wDoc(`<w:p>${wRun(wT('Tai lieu co anh'))}</w:p>`));
  mediaDoc['word/media/image1.png'] = Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 1, 2, 3, 4, 5]);
  mediaDoc['word/media/image2.jpeg'] = Buffer.from([0xFF, 0xD8, 0xFF, 0xE0, 9, 9, 9, 9, 9, 9]);
  w('media-test.docx', await pack(mediaDoc));

  // 14) docx tách: 2 Heading1 (1 chứa <script>) + Heading2 outlineLvl + ngắt trang
  const splitParas = [
    `<w:p>${wRun(wT('Doan mo dau'))}</w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${wRun(wT('Phan Mot <script>alert(1)</script>'))}</w:p>`,
    `<w:p>${wRun(wT('Noi dung phan mot'))}</w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${wRun(wT('Phan Hai'))}</w:p>`,
    `<w:p>${wRun(wT('Truoc ngat'))}${wRun('<w:br w:type="page"/>')}${wRun(wT('Sau ngat trang'))}</w:p>`,
    `<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr>${wRun(wT('Tieu muc phu'))}</w:p>`
  ].join('');
  w('split-test.docx', await pack(docxFiles(wDoc(splitParas))));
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
        rep('Repair cleanDV: còn 1 dataValidation hợp lệ, count="1" đóng đúng >', /<dataValidations count="1">/.test(sh) && (sh.match(/<dataValidation\b/g) || []).length === 1 && sh.indexOf('#REF!') < 0, (/<dataValidations[^>]*>/.exec(sh) || ['none'])[0]);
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
    // audit HTML report: CSP + escape <script> trong tác giả + @media print
    await click('#batch-download-audit-html');
    const audHtml = await waitFor(() => dlExists('bao-cao-kiem-toan.html') ? 'bao-cao-kiem-toan.html' : null, 10000);
    rep('Batch audit tải bao-cao-kiem-toan.html', !!audHtml, audHtml);
    if (audHtml) {
      const h = fs.readFileSync(path.join(DL, audHtml), 'utf8');
      rep('Audit HTML: CSP meta + escape <script> + @media print', /http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline';"/.test(h) && h.indexOf('&lt;script&gt;alert(1)&lt;/script&gt;') >= 0 && h.indexOf('<script>alert') < 0 && /@media print/.test(h) && h.indexOf('A&amp;B') >= 0, '');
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

    // ===== 9b. Batch .rels: đổi UNC/URL ngoài, giữ nguyên target nội bộ =====
    wipeDl();
    await ev(`document.getElementById('batch-clear-all').click()`);
    await sleep(200);
    await setFiles('#batch-files', [path.join(FIX, 'rels-test.docx')]);
    await sleep(400);
    await ev(`(function(){var rows=document.querySelectorAll('#batch-pairs .batch-pair');if(rows[0]){rows[0].querySelector('.batch-find').value='192.168.1.10';rows[0].querySelector('.batch-replace').value='fileserver';rows[0].dispatchEvent(new Event('input',{bubbles:true}));}return true})()`);
    await uncheck('#batch-whole');
    await check('#batch-include-rels');
    await sleep(200);
    await click('#batch-run');
    const relsDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-da-thay\.docx$/.test(x)); return n || null; }, 30000);
    rep('Batch .rels tải file đã thay', !!relsDl, relsDl);
    if (relsDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, relsDl)));
      const rels = await z.file('word/_rels/document.xml.rels').async('string');
      rep('Batch .rels: UNC+http đổi sang fileserver, &amp; giữ chuẩn, Id + target nội bộ nguyên',
        rels.indexOf('\\\\fileserver\\share') >= 0 && rels.indexOf('http://fileserver/share/tai-lieu') >= 0 &&
        rels.indexOf('a=1&amp;b=2') >= 0 && rels.indexOf('Id="rId1"') >= 0 && rels.indexOf('Target="media/image1.png"') >= 0 &&
        rels.indexOf('192.168.1.10') < 0, rels.slice(0, 400));
    }
    const relsLog = await waitFor(() => dlExists('log-thay-the.csv') ? 'log-thay-the.csv' : null, 10000);
    if (relsLog) {
      const t = fs.readFileSync(path.join(DL, relsLog), 'utf8');
      rep('Batch log CSV cột Liên kết .rels đổi = 2', /rels-test\.docx,Đã thay,0,2/.test(t), t.split('\n').slice(0, 3).join(' | '));
    }
    await uncheck('#batch-include-rels');

    // ===== 9c. Sanitize: trích Comments + Track Changes (docx + xlsx) =====
    wipeDl();
    await setTab('sanitize');
    await setFiles('#sanitize-file', [path.join(FIX, 'cm-test.docx')]);
    await waitName('#sanitize-file-name', 'cm-test.docx');
    await sleep(400);
    await click('#sanitize-extract-comments');
    await waitFor(async () => (await text('#sanitize-comments-summary')).indexOf('Tìm thấy') >= 0, 15000);
    const cmSum = await text('#sanitize-comments-summary');
    rep('Comments docx: tìm thấy >=3 mục (comment+ins+del)', /Tìm thấy [3-9]/.test(cmSum), cmSum);
    const cmBody = await ev(`document.getElementById('sanitize-comments-tbody').textContent`);
    rep('Comments docx bảng có Bình luận/Thêm/Xóa + nội dung', cmBody.indexOf('Bình luận') >= 0 && cmBody.indexOf('Track: Thêm') >= 0 && cmBody.indexOf('Track: Xóa') >= 0 && cmBody.indexOf('Binh luan mau') >= 0 && cmBody.indexOf('doan da them') >= 0 && cmBody.indexOf('doan da xoa') >= 0, cmBody.slice(0, 200));
    await click('#sanitize-comments-csv');
    const cmCsv = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-binh-luan\.csv$/.test(x)); return n || null; }, 10000);
    rep('Comments tải .csv BOM', !!cmCsv, cmCsv);
    if (cmCsv) {
      const b = fs.readFileSync(path.join(DL, cmCsv));
      rep('Comments CSV BOM EF BB BF + đủ cột', b[0] === 0xEF && b[1] === 0xBB && b[2] === 0xBF && b.toString('utf8').indexOf('Binh luan mau') >= 0 && b.toString('utf8').indexOf('Track: Xóa') >= 0, '');
    }
    await click('#sanitize-comments-md');
    const cmMd = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-binh-luan\.md$/.test(x)); return n || null; }, 10000);
    rep('Comments tải .md', !!cmMd, cmMd);
    if (cmMd) {
      const m = fs.readFileSync(path.join(DL, cmMd), 'utf8');
      rep('Comments MD bảng markdown + escape |', m.indexOf('| Bình luận |') >= 0 && m.indexOf('doan da xoa') >= 0, m.slice(0, 200));
    }
    // xlsx comments
    wipeDl();
    await setFiles('#sanitize-file', [path.join(FIX, 'cm-test.xlsx')]);
    await waitName('#sanitize-file-name', 'cm-test.xlsx');
    await sleep(400);
    await click('#sanitize-extract-comments');
    await waitFor(async () => (await text('#sanitize-comments-summary')).indexOf('Tìm thấy') >= 0, 15000);
    const cmXSum = await text('#sanitize-comments-summary');
    const cmXBody = await ev(`document.getElementById('sanitize-comments-tbody').textContent`);
    rep('Comments xlsx: comment A1 Alice', /Tìm thấy [1-9]/.test(cmXSum) && cmXBody.indexOf('Chu thich o A1') >= 0 && cmXBody.indexOf('Alice') >= 0, cmXSum + ' || ' + cmXBody.slice(0, 150));

    // ===== 9d. Repair: xóa sheet ẩn + dòng ẩn =====
    wipeDl();
    await setTab('repair');
    await ev(`document.getElementById('repair-sub-bloat-btn').click()`);
    await sleep(300);
    await ev(`document.getElementById('repair-bloat-reset').click()`);
    await sleep(300);
    await setFiles('#repair-bloat-file', [path.join(FIX, 'hidden-test.xlsx')]);
    await waitName('#repair-bloat-file-name', 'hidden-test.xlsx');
    await sleep(600);
    await check('#repair-del-hidden-sheets'); await check('#repair-del-hidden-rows');
    await click('#repair-bloat-analyze');
    await waitFor(async () => (await ev(`document.getElementById('repair-bloat-report').textContent`)).indexOf('Xóa phần ẩn') >= 0, 30000);
    rep('Repair xóa ẩn: pipeline xong', await shown('#repair-bloat-download'), await text('#repair-bloat-error'));
    {
      const repNote = await ev(`document.getElementById('repair-bloat-report').textContent`);
      rep('Repair báo số sheet/dòng đã xóa', /Xóa phần ẩn: 1 sheet, 1 dòng/.test(repNote) && /bỏ qua 1/.test(repNote), repNote.slice(0, 300));
      wipeDl(); await click('#repair-bloat-download');
      const hdDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-xoa-an\.xlsx$/.test(x)); return n || null; }, 10000);
      rep('Repair tải -xoa-an.xlsx', !!hdDl, hdDl);
      if (hdDl) {
        const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, hdDl)));
        const names = Object.keys(z.files);
        const wb = await z.file('xl/workbook.xml').async('string');
        const rels = await z.file('xl/_rels/workbook.xml.rels').async('string');
        const types = await z.file('[Content_Types].xml').async('string');
        const sh1 = await z.file('xl/worksheets/sheet1.xml').async('string');
        rep('Xóa sheet ẩn: sheet2 + rel + Override + definedName localSheetId=1 đi, sheet1 + localSheetId=0 + GlobalName giữ',
          names.indexOf('xl/worksheets/sheet2.xml') < 0 && wb.indexOf('state="hidden"') < 0 && wb.indexOf('HienThi') >= 0 &&
          rels.indexOf('sheet2.xml') < 0 && types.indexOf('sheet2.xml') < 0 &&
          wb.indexOf('AnName') < 0 && wb.indexOf('GlobalName') >= 0 && wb.indexOf('localSheetId="0"') >= 0 &&
          names.indexOf('xl/calcChain.xml') < 0 && rels.indexOf('calcChain') < 0 && types.indexOf('calcChain') < 0, '');
        rep('Xóa dòng ẩn: row2 mất, row3 trong merge giữ, preflight sạch',
          !/<row r="2"/.test(sh1) && /<row r="3" hidden="1"/.test(sh1) && /<row r="4"/.test(sh1), sh1.slice(0, 300));
        const hdB64 = fs.readFileSync(path.join(DL, hdDl)).toString('base64');
        const pfHd = await ev(`(async function(){var bin=atob(${JSON.stringify(hdB64)});var u=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);return OfficeInspect.preflightCheckBuffer(u.buffer);})()`).catch(() => null);
        rep('preflightCheckZip trên file -xoa-an: 0 lỗi/0 cảnh báo', pfHd && (pfHd.parseErrors || []).length === 0 && (pfHd.warnings || []).length === 0, pfHd ? JSON.stringify(pfHd).slice(0, 250) : 'eval-fail');
      }
    }
    // trường hợp chỉ còn 1 sheet veryHidden → từ chối xóa
    wipeDl();
    await ev(`document.getElementById('repair-bloat-reset').click()`);
    await sleep(300);
    await setFiles('#repair-bloat-file', [path.join(FIX, 'hidden-only.xlsx')]);
    await waitName('#repair-bloat-file-name', 'hidden-only.xlsx');
    await sleep(600);
    await check('#repair-del-hidden-sheets');
    await click('#repair-bloat-analyze');
    await waitFor(async () => (await ev(`document.getElementById('repair-bloat-report').textContent`)).indexOf('Xóa phần ẩn') >= 0, 30000);
    {
      const note2 = await ev(`document.getElementById('repair-bloat-report').textContent`);
      rep('Repair từ chối xóa sheet ẩn cuối (còn 0 sheet hiện)', /Bỏ qua xóa sheet ẩn/.test(note2), note2.slice(0, 300));
      wipeDl(); await click('#repair-bloat-download');
      const hoDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /hidden-only.*\.xlsx$/.test(x)); return n || null; }, 10000);
      if (hoDl) {
        const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, hoDl)));
        const wb = await z.file('xl/workbook.xml').async('string');
        rep('File từ chối vẫn giữ sheet veryHidden', wb.indexOf('veryHidden') >= 0 && !!z.file('xl/worksheets/sheet1.xml'), '');
      } else rep('File từ chối vẫn giữ sheet veryHidden', false, 'no download');
    }
    await uncheck('#repair-del-hidden-sheets'); await uncheck('#repair-del-hidden-rows');

    // ===== 9e. Merge: JSON → XLSX/CSV và XLSX/CSV → JSON =====
    wipeDl();
    await setTab('merge');
    await ev(`document.getElementById('json-mode-btn').click()`);
    await sleep(300);
    await ev(`(function(){var t=document.getElementById('json-input');t.value=JSON.stringify([{sdt:'0901234567',zero:0,ten:'An',addr:{city:'Hanoi',zip:'70000'}}]);t.dispatchEvent(new Event('input',{bubbles:true}));return true})()`);
    await click('#json-to-xlsx');
    const jxDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-json\.xlsx$/.test(x)); return n || null; }, 15000);
    rep('JSON → XLSX tải file', !!jxDl, jxDl);
    if (jxDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, jxDl)));
      const sh = await z.file('xl/worksheets/sheet1.xml').async('string');
      rep('JSON → XLSX: 0901234567 inlineStr + số 0 giữ <v>0</v> + khóa phẳng a.b',
        /0901234567<\/t>/.test(sh) && sh.indexOf('t="inlineStr"') >= 0 && /<c r="B2"><v>0<\/v><\/c>/.test(sh) && sh.indexOf('addr.city') >= 0, sh.slice(0, 500));
    }
    await click('#json-to-csv');
    const jcDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-json\.csv$/.test(x)); return n || null; }, 10000);
    rep('JSON → CSV tải file BOM', !!jcDl, jcDl);
    if (jcDl) {
      const b = fs.readFileSync(path.join(DL, jcDl));
      rep('JSON → CSV BOM + header phẳng', b[0] === 0xEF && b[1] === 0xBB && b[2] === 0xBF && b.toString('utf8').indexOf('addr.city') >= 0, '');
    }
    // CSV → JSON
    wipeDl();
    await ev(`(function(){var s=document.getElementById('json-direction');s.value='to-json';s.dispatchEvent(new Event('change',{bubbles:true}));return true})()`);
    await sleep(300);
    await setFiles('#json-src-file', [path.join(FIX, 'csv-test.csv')]);
    await waitFor(async () => (await text('#json-preview')).indexOf('bản ghi') >= 0, 15000);
    const jPrev = await text('#json-preview');
    rep('CSV → JSON preview bản ghi', /2 bản ghi/.test(jPrev), jPrev.slice(0, 150));
    await click('#json-export');
    const jjDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /\.json$/.test(x) && !/-json\./.test(x)); return n || null; }, 10000);
    rep('CSV → JSON tải .json', !!jjDl, jjDl);
    if (jjDl) {
      const j = JSON.parse(fs.readFileSync(path.join(DL, jjDl), 'utf8'));
      rep('CSV → JSON nội dung khớp dòng', Array.isArray(j) && j.length === 2 && j[0]['ghi chu'] === 'x' && /a; "b"/.test(j[0]['ten'] || ''), JSON.stringify(j).slice(0, 200));
    }

    // ===== 9b. External links & Power Query (tab Inspect) =====
    wipeDl();
    await setTab('inspect');
    await setFiles('#inspect-file-input', [path.join(FIX, 'ext-test.xlsx')]);
    await waitFor(async () => await shown('#inspect-extlinks'), 15000);
    const extList = await ev(`(function(){var e=document.getElementById('inspect-extlinks-list');return e?e.textContent:''})()`);
    rep('Inspect: phát hiện externalLink + target file:///', /Liên kết ngoài/.test(extList) && extList.indexOf('file:///D:/Data/Book1.xlsx') >= 0, extList.slice(0, 300));
    rep('Inspect: phát hiện connections + Power Query + queryTable + công thức [1]', /Kết nối/.test(extList) && /Power Query/.test(extList) && /Bảng truy vấn/.test(extList) && /\[1\]Sheet1!A1/.test(extList), extList.slice(0, 400));
    await click('#inspect-extlinks-csv');
    const extCsv = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /lien-ket-ngoai\.csv$/.test(x)); return n || null; }, 10000);
    rep('Inspect: tải CSV liên kết ngoài', !!extCsv, extCsv);
    if (extCsv) {
      const buf = fs.readFileSync(path.join(DL, extCsv));
      rep('CSV BOM EF BB BF + nội dung', buf[0] === 0xEF && buf[1] === 0xBB && buf[2] === 0xBF && buf.toString('utf8').indexOf('file:///D:/Data/Book1.xlsx') >= 0, '');
    }
    await check('#inspect-strip-extlinks');
    await click('#inspect-extlinks-run');
    const extDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-go-lien-ket-ngoai\.xlsx$/.test(x)); return n || null; }, 20000);
    rep('Inspect: tải file -go-lien-ket-ngoai.xlsx', !!extDl, extDl);
    if (extDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, extDl)));
      const names = Object.keys(z.files).filter((n) => !z.files[n].dir);
      rep('Gỡ sạch: không còn externalLinks/connections/queryTables', !names.some((n) => /externalLinks\/|connections\.xml$|queryTables\//.test(n)), names.filter((n) => /external|connection|query/i.test(n)).join(','));
      const wb = await z.file('xl/workbook.xml').async('string');
      const wrels = await z.file('xl/_rels/workbook.xml.rels').async('string');
      rep('Gỡ sạch: workbook.xml + rels không còn tham chiếu', wb.indexOf('externalReference') < 0 && wrels.indexOf('externalLink') < 0 && wrels.indexOf('connections') < 0, '');
      rep('Gỡ sạch: sheet1.xml công thức [1] còn nguyên (giá trị cache)', (await z.file('xl/worksheets/sheet1.xml').async('string')).indexOf('[1]Sheet1!A1') >= 0, '');
      const pfBuf = fs.readFileSync(path.join(DL, extDl));
      const pfRes = await ev(`(async function(){var bin=atob(${JSON.stringify(pfBuf.toString('base64'))});var u=new Uint8Array(bin.length);for(var i=0;i<bin.length;i++)u[i]=bin.charCodeAt(i);var r=await OfficeInspect.preflightCheckBuffer(u.buffer);return {pe:r.parseErrors,w:r.warnings};})()`);
      rep('Gỡ sạch: preflightCheckZip 0 parse error', pfRes && (pfRes.pe || []).length === 0, JSON.stringify(pfRes).slice(0, 200));
    }

    // ===== 9c. Trích xuất media → zip (tab Media) =====
    wipeDl();
    await setTab('media');
    await setFiles('#media-file-input', [path.join(FIX, 'media-test.docx')]);
    await waitFor(async () => (await ev(`document.querySelectorAll('#media-list .media-item').length`)) === 2, 15000);
    const mediaMeta = await ev(`(function(){var e=document.querySelector('#media-list .media-meta');return e?e.textContent:''})()`);
    rep('Media: liệt kê 2 ảnh kèm ext + dung lượng', /PNG|JPG|JPEG/.test(mediaMeta) && /B|KB/.test(mediaMeta), mediaMeta);
    await click('#media-download-zip-btn');
    const mediaDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-media\.zip$/.test(x)); return n || null; }, 10000);
    rep('Media: tải media-test-media.zip', !!mediaDl, mediaDl);
    if (mediaDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, mediaDl)));
      const n1 = await z.file('image1.png').async('nodebuffer');
      const n2 = await z.file('image2.jpeg').async('nodebuffer');
      rep('Media zip: đủ 2 file khớp byte', n1 && n1.length === 13 && n1[0] === 0x89 && n2 && n2[0] === 0xFF && n2[1] === 0xD8, Object.keys(z.files).join(','));
    }

    // ===== 9d. Tách docx theo Heading → zip HTML (tab Gộp & Xuất dữ liệu) =====
    wipeDl();
    await setTab('merge');
    await click('#extract-mode-btn');
    await setFiles('#extract-file', [path.join(FIX, 'split-test.docx')]);
    await waitFor(async () => await shown('#extract-split-wrap'), 15000);
    await ev(`(function(){var m=document.getElementById('extract-split-mode');m.value='h1';m.dispatchEvent(new Event('change',{bubbles:true}));var f=document.getElementById('extract-split-format');f.value='html';f.dispatchEvent(new Event('change',{bubbles:true}));return true})()`);
    await click('#extract-run');
    const splitDl = await waitFor(() => { const n = fs.readdirSync(DL).find((x) => /-da-tach\.zip$/.test(x)); return n || null; }, 20000);
    rep('Tách docx: tải split-test-da-tach.zip', !!splitDl, splitDl);
    if (splitDl) {
      const z = await JSZip.loadAsync(fs.readFileSync(path.join(DL, splitDl)));
      const names = Object.keys(z.files).filter((n) => !z.files[n].dir).sort();
      rep('Tách docx: 3 phần + mục lục (00-muc-luc.html)', names.length === 4 && names[0] === '00-muc-luc.html' && names.slice(1).every((n) => /^\d{2}-.+\.html$/.test(n)), names.join(','));
      const hName = names.find((n) => n.indexOf('phan-mot') >= 0) || names[1];
      const h1 = await z.file(hName).async('string');
      rep('Tách docx HTML: CSP chặt + escape <script> + @media print', /default-src 'none'; style-src 'unsafe-inline';/.test(h1) && h1.indexOf('&lt;script&gt;alert(1)&lt;/script&gt;') >= 0 && h1.indexOf('<script>alert') < 0 && /@media print/.test(h1), hName);
      const toc = await z.file('00-muc-luc.html').async('string');
      rep('Tách docx: mục lục link tới các phần', (toc.match(/href="\d{2}-/g) || []).length === 3, '');
    }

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

    // ===== 10b. Hướng dẫn nhanh dưới 11 tab + dialog Hướng dẫn =====
    const guideCount = await ev(`(function(){var ds=document.querySelectorAll('details.tool-guide');var inPanel=0,bodies=0;ds.forEach(function(d){if(d.closest('.tab-panel'))inPanel++;if(d.querySelector('summary')&&d.querySelector('.tool-guide-body'))bodies++;});return {total:ds.length,inPanel:inPanel,bodies:bodies}})()`);
    rep('11 details.tool-guide trong đủ 11 panel, đủ summary+body', guideCount.total === 11 && guideCount.inPanel === 11 && guideCount.bodies === 11, JSON.stringify(guideCount));

    await ev(`document.getElementById('guide-open').click()`);
    await sleep(300);
    const dlgState = await ev(`(function(){var d=document.getElementById('guide-dialog');return d?{open:d.open===true||d.hasAttribute('open'),links:document.querySelectorAll('#guide-dialog .guide-link').length,table:!!document.querySelector('#guide-dialog .guide-table'),steps:document.querySelectorAll('#guide-dialog .guide-steps li').length}:null})()`);
    rep('Nút Hướng dẫn mở dialog, danh mục 11 tab + bảng chọn nhanh + 3 bước', dlgState && dlgState.open && dlgState.links === 11 && dlgState.table && dlgState.steps === 3, JSON.stringify(dlgState));

    await ev(`(function(){var b=document.querySelector('#guide-dialog .guide-link[data-goto="sanitize"]');b.click();return true})()`);
    await sleep(250);
    const afterJump = await ev(`(function(){var d=document.getElementById('guide-dialog');var p=document.getElementById('tab-sanitize');return {dlgClosed:!(d.open===true||d.hasAttribute('open')),tabShown:!p.classList.contains('is-hidden')}})()`);
    rep('Bấm mục danh mục → đóng dialog + nhảy đúng tab Sanitize', afterJump.dlgClosed && afterJump.tabShown, JSON.stringify(afterJump));

    await ev(`document.getElementById('guide-open').click()`);
    await sleep(250);
    const escClosed = await ev(`(function(){return document.getElementById('guide-dialog').open===true||document.getElementById('guide-dialog').hasAttribute('open')})()`);
    if (escClosed) {
      await send('Input.dispatchKeyEvent', { type: 'keyDown', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await send('Input.dispatchKeyEvent', { type: 'keyUp', key: 'Escape', code: 'Escape', windowsVirtualKeyCode: 27 });
      await sleep(250);
    }
    rep('Phím Esc đóng dialog Hướng dẫn', !(await ev(`document.getElementById('guide-dialog').open===true||document.getElementById('guide-dialog').hasAttribute('open')`)), '');

    // viewport khi bung details + khi mở dialog
    await setTab('unlock'); await sleep(150);
    await ev(`(function(){var d=document.querySelector('#tab-unlock details.tool-guide');if(d)d.open=true;return true})()`);
    await sleep(150);
    const wDetails = await ev(`window.innerWidth+'/'+document.documentElement.scrollWidth`);
    rep('390px không tràn khi bung tool-guide', /390\/39[0-9]/.test(wDetails) && parseInt(wDetails.split('/')[1], 10) <= 390, wDetails);
    await ev(`document.getElementById('guide-open').click()`);
    await sleep(300);
    const wDlg = await ev(`window.innerWidth+'/'+document.documentElement.scrollWidth`);
    rep('390px không tràn khi mở dialog Hướng dẫn', parseInt(wDlg.split('/')[0], 10) === 390 && parseInt(wDlg.split('/')[1], 10) <= 390, wDlg);
    await ev(`(function(){var d=document.getElementById('guide-dialog');if(d.open)d.close();else d.removeAttribute('open');return true})()`);
    await setTab('unlock'); await sleep(120);

    // ===== 11. Runtime: cache v19 + mobile + 0 lỗi =====
    const cachesInfo = await ev(`(async function(){var k=await caches.keys();var o={keys:k};if(k.indexOf('tnhan-office-v19')>=0){var c=await caches.open('tnhan-office-v19');o.count=(await c.keys()).length;o.hasBatch=(await c.keys()).some(function(r){return r.url.indexOf('office-batch.js')>=0});o.hasTests=(await c.keys()).some(function(r){return r.url.indexOf('/tests/')>=0});}return o})()`);
    rep('SW cache tnhan-office-v19 đủ 21 asset, có office-batch.js, không tests/', cachesInfo.keys && cachesInfo.keys.indexOf('tnhan-office-v19') >= 0 && cachesInfo.count === 21 && cachesInfo.hasBatch && !cachesInfo.hasTests, JSON.stringify(cachesInfo));
    await send('Emulation.setDeviceMetricsOverride', { width: 390, height: 844, deviceScaleFactor: 2, mobile: true });
    const widths = [];
    const tabIds = ['unlock', 'inspect', 'media', 'metadata', 'compress', 'vn', 'repair', 'sanitize', 'diff', 'merge', 'batch'];
    for (const t of tabIds) {
      await setTab(t); await sleep(150);
      widths.push(t + ':' + (await ev('window.innerWidth')) + '/' + (await ev('document.documentElement.scrollWidth')));
      if ((await ev('window.innerWidth')) !== 390) {
        const wide = await ev(`(function(){var out=[];var all=document.querySelectorAll('body *');for(var i=0;i<all.length;i++){var e=all[i];if(e.scrollWidth>391){var cs=getComputedStyle(e);if(cs.overflowX==='visible'||cs.overflowX==='clip'){var r=e.getBoundingClientRect();out.push((e.id?'#'+e.id:e.tagName)+'.'+String(e.className&&e.className.baseVal===undefined?e.className:'').slice(0,26)+' sw='+e.scrollWidth+' cw='+e.clientWidth+' right='+Math.round(r.right));}}}return out.slice(-14).join(' | ')})()`);
        console.log('VIEWPORT-DEBUG tab-' + t + ' :: ' + wide);
      }
    }
    const vpOk = widths.every((w) => { const m = w.match(/:(\d+)\/(\d+)$/); return m && +m[1] === 390 && +m[2] <= 390; });
    rep('11 tab innerWidth===390 && scrollWidth<=390 @390×844 (có dữ liệu)', vpOk, widths.join(' '));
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
