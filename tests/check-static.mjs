// tests/check-static.mjs — kiểm tra tĩnh cho TNhan Office (không cần trình duyệt).
// Chạy: node tests/check-static.mjs
import { execFileSync } from 'node:child_process';
import { readdirSync, readFileSync, existsSync } from 'node:fs';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
let failCount = 0;
function ok(name, pass, extra) {
  console.log((pass ? 'PASS' : 'FAIL') + ' | ' + name + (extra ? ' | ' + extra : ''));
  if (!pass) failCount++;
}

// --- 1. node --check trên 16 file .js tự viết + service-worker.js ---
const jsFiles = readdirSync(join(root, 'js')).filter((f) => f.endsWith('.js')).sort().map((f) => 'js/' + f);
jsFiles.push('service-worker.js');
ok('đủ 16 file .js tự viết (15 trong js/ + service-worker.js)', jsFiles.length === 16, jsFiles.length + ' file');
jsFiles.forEach((f) => {
  try {
    execFileSync(process.execPath, ['--check', join(root, f)], { stdio: 'pipe' });
    ok('node --check ' + f, true);
  } catch (err) {
    ok('node --check ' + f, false, String(err.stderr || err.message).split('\n')[0]);
  }
});

// --- 2. Quét CSP / XSS / zero-CDN / từ cấm ---
const scanFiles = ['index.html', 'css/style.css', ...jsFiles];
const bannedJs = [
  [/\beval\s*\(/, 'eval('],
  [/new Function/, 'new Function'],
  [/XMLSerializer/, 'XMLSerializer'],
  [/\.innerHTML\s*=/, 'innerHTML='],
  [/\.outerHTML\s*=/, 'outerHTML='],
  [/document\.write/, 'document.write'],
  [/insertAdjacentHTML/, 'insertAdjacentHTML'],
  [/javascript\s*:/i, 'javascript:'],
  [/data\s*:\s*text\/html/i, 'data:text/html']
];
const cdnRe = /https?:\/\/(?:cdn\.|unpkg\.com|cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com|ajax\.googleapis\.com|code\.jquery\.com)/i;
// style="..." nằm trong chuỗi XML OOXML (VML watermark, thuộc tính style của <col>…)
// là chuẩn tài liệu, không phải inline style HTML.
const ooxmlLineRe = /<v:|v:shape|v:rect|v:roundrect|v:imagedata|v:textbox|w:pict|PowerPlusWaterMark|VML|position:\s*absolute|z-index:-|mso-position|style="\(\\d/i;
const commentLineRe = /^\s*(?:\/\/|\/\*|\*)/;
const onAttrRe = /\son[a-z]+\s*=/i;
const styleAttrRe = /\bstyle\s*=\s*["']/;

scanFiles.forEach((f) => {
  const text = readFileSync(join(root, f), 'utf8');
  const lines = text.split(/\r?\n/);
  lines.forEach((line, i) => {
    const where = f + ':' + (i + 1);
    const isComment = commentLineRe.test(line);
    bannedJs.forEach(([re, label]) => {
      if (!isComment && re.test(line)) ok('cấm ' + label + ' @ ' + where, false, line.trim().slice(0, 120));
    });
    if (cdnRe.test(line)) ok('zero-CDN @ ' + where, false, line.trim().slice(0, 120));
    if (f === 'index.html') {
      if (onAttrRe.test(line)) ok('on*= trong HTML @ ' + where, false, line.trim().slice(0, 120));
      if (styleAttrRe.test(line)) ok('inline style trong HTML @ ' + where, false, line.trim().slice(0, 120));
    } else if (/\.jsx?$/.test(f) && styleAttrRe.test(line) && !ooxmlLineRe.test(line)) {
      ok('style= đáng ngờ trong JS @ ' + where, false, line.trim().slice(0, 120));
    }
  });
});
ok('quét CSP/XSS/zero-CDN/từ cấm hoàn tất', true);

// --- 3. ASSETS trong service-worker.js tồn tại thật, không chứa tests/ ---
const sw = readFileSync(join(root, 'service-worker.js'), 'utf8');
const m = sw.match(/const CACHE = ['"]([^'"]+)['"]/);
ok('CACHE là tnhan-office-v16', !!m && m[1] === 'tnhan-office-v16', m && m[1]);
const assetsBlock = sw.match(/ASSETS\s*=\s*\[([\s\S]*?)\]/);
let assets = [];
if (assetsBlock) assets = [...assetsBlock[1].matchAll(/['"]([^'"]+)['"]/g)].map((x) => x[1]);
ok('ASSETS có đúng 21 mục', assets.length === 21, assets.length + ' asset');
const missing = assets.filter((a) => a.indexOf('tests/') >= 0 || !existsSync(join(root, a === './' ? 'index.html' : a)));
ok('mọi ASSETS tồn tại trên đĩa và không chứa tests/', missing.length === 0, missing.join(', '));

console.log('==== ' + (failCount ? 'FAIL ' + failCount : 'ALL PASS') + ' ====');
process.exit(failCount ? 1 : 0);
