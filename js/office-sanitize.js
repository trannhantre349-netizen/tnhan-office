/* Local OOXML inspection and cleanup helpers. */
(function (root) {
  'use strict';

  var JSZipRef = root.JSZip;
  var MACRO_PART = /^(xl|word|ppt)\/(?:vbaProject\.bin|vbaData\.xml|vbaProjectSignature\.bin)$/i;
  var MAIN_TYPES = {
    xl: ['application/vnd.ms-excel.sheet.macroEnabled.main+xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml', 'xlsx'],
    word: ['application/vnd.ms-word.document.macroEnabled.main+xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml', 'docx'],
    ppt: ['application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml', 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml', 'pptx']
  };

  function getZip(buffer) {
    if (!JSZipRef) throw new Error('Thiếu thư viện ZIP cục bộ.');
    return JSZipRef.loadAsync(buffer);
  }
  function names(zip) { return Object.keys(zip.files).filter(function (n) { return !zip.files[n].dir; }); }
  function read(zip, path) { return zip.file(path) ? zip.file(path).async('string') : Promise.resolve(''); }
  function count(text, re) { var m = text.match(re); return m ? m.length : 0; }
  function parserErrors(text) {
    if (!root.DOMParser) return [];
    var doc = new root.DOMParser().parseFromString(text, 'application/xml');
    return doc.getElementsByTagName('parsererror').length ? ['XML không hợp lệ'] : [];
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  function removeElement(text, qname, keepChildren) {
    var name = escapeRe(qname), re = new RegExp('<' + name + '(?:\\s[^>]*)?>|</' + name + '\\s*>', 'g');
    var cursor = 0, innerStart = -1, depth = 0, result = '', match, changed = false;
    while ((match = re.exec(text))) {
      var closing = match[0].slice(0, 2) === '</';
      var selfClosing = !closing && /\/\s*>$/.test(match[0]);
      if (!depth) {
        result += text.slice(cursor, match.index);
        if (closing) continue;
        changed = true;
        if (selfClosing) { cursor = re.lastIndex; continue; }
        depth = 1; innerStart = re.lastIndex; cursor = match.index;
      } else if (closing) {
        depth--;
        if (!depth) {
          if (keepChildren) result += text.slice(innerStart, match.index);
          cursor = re.lastIndex;
        }
      } else if (!selfClosing) depth++;
    }
    if (!changed) return { text: text, changed: false };
    result += text.slice(cursor);
    return { text: result, changed: true };
  }
  function stripTag(text, qname) {
    var re = new RegExp('</?' + escapeRe(qname) + '(?:\\s[^>]*)?\\s*/?>', 'g');
    var next = text.replace(re, ''); return { text: next, changed: next !== text };
  }
  function normalizedPath(path) {
    var parts = [];
    path.replace(/\\/g, '/').split('/').forEach(function (part) {
      if (!part || part === '.') return;
      if (part === '..') parts.pop(); else parts.push(part);
    });
    return parts.join('/');
  }
  function relationshipSource(relsPath) {
    var match = relsPath.match(/^(.*)\/_rels\/([^/]+)\.rels$/i);
    return match ? (match[1] ? match[1] + '/' : '') + match[2] : '';
  }
  function resolveTarget(source, target) {
    if (!target || target.charAt(0) === '#') return '';
    if (/^[a-z][a-z0-9+.-]*:/i.test(target)) return '';
    return normalizedPath((target.charAt(0) === '/' ? '' : source.replace(/[^/]*$/, '')) + target.replace(/^\//, ''));
  }
  function removeRelationships(xml, source, deleted) {
    var changed = false;
    var out = xml.replace(/<Relationship\b[^>]*\/?\s*>/gi, function (tag) {
      var target = (tag.match(/\bTarget\s*=\s*(['"])(.*?)\1/i) || [])[2];
      if (target && deleted[resolveTarget(source, target)]) { changed = true; return ''; }
      return tag;
    });
    return { text: out, changed: changed };
  }
  function removeOverrides(xml, deleted) {
    var changed = false;
    var out = xml.replace(/<Override\b[^>]*\/?\s*>/gi, function (tag) {
      var part = (tag.match(/\bPartName\s*=\s*(['"])(.*?)\1/i) || [])[2];
      if (part && deleted[normalizedPath(part.replace(/^\//, ''))]) { changed = true; return ''; }
      return tag;
    });
    return { text: out, changed: changed };
  }
  function detectNotes(xml) {
    var shapes = xml.match(/<p:sp\b[\s\S]*?<\/p:sp>/gi) || [], text = '';
    shapes.forEach(function (shape) {
      if (/\bp:ph\b[^>]*\btype\s*=\s*(['"])sldNum\1/i.test(shape)) return;
      text += (shape.match(/<a:t\b[^>]*>[\s\S]*?<\/a:t>/gi) || []).join(' ');
    });
    var outside = xml.replace(/<p:sp\b[\s\S]*?<\/p:sp>/gi, '');
    text += (outside.match(/<a:t\b[^>]*>[\s\S]*?<\/a:t>/gi) || []).join(' ');
    return text.replace(/<[^>]+>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').trim();
  }

  function decodeXmlEntities(s) {
    return s
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, h) { return String.fromCharCode(parseInt(h, 16)); })
      .replace(/&amp;/g, '&');
  }
  function encodeXmlText(s) {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function escapeXmlAttr(s) {
    return encodeXmlText(s).replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }

  var PII_META = {
    email: { label: 'Email', full: '[ĐÃ ẨN EMAIL]', priority: 1 },
    ip: { label: 'IP nội bộ', full: '[ĐÃ ẨN IP]', priority: 2 },
    cccd: { label: 'CCCD', full: '[ĐÃ ẨN CCCD]', priority: 3 },
    phone: { label: 'SĐT VN', full: '[ĐÃ ẨN SDT]', priority: 4 },
    mst: { label: 'Mã số thuế', full: '[ĐÃ ẨN MST]', priority: 5 },
    cmnd9: { label: 'CMND 9 số', full: '[ĐÃ ẨN CMND]', priority: 6 }
  };

  function isValidPrivateIp(ip) {
    var parts = ip.split('.');
    if (parts.length !== 4) return false;
    for (var i = 0; i < 4; i++) {
      if (!/^\d{1,3}$/.test(parts[i])) return false;
      if (parts[i].length > 1 && parts[i].charAt(0) === '0') return false;
      var n = Number(parts[i]);
      if (n < 0 || n > 255) return false;
    }
    return true;
  }

  function findPiiMatches(text, typesOpt) {
    var types = typesOpt || { email: true, phone: true, cccd: true, ip: true, cmnd9: false, mst: false };
    var raw = [];
    function scanRegex(type, re, validFn) {
      if (!types[type]) return;
      re.lastIndex = 0;
      var m;
      while ((m = re.exec(text))) {
        var val = m[0], start = m.index, end = start + val.length;
        var prev = start > 0 ? text.charAt(start - 1) : '';
        var next = end < text.length ? text.charAt(end) : '';
        if (validFn(val, prev, next, text, start, end)) {
          raw.push({ type: type, start: start, end: end, value: val, priority: PII_META[type].priority });
        }
      }
    }
    scanRegex('email', /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, function (val, prev, next) {
      if (prev && /[A-Za-z0-9._%+-]/.test(prev)) return false;
      if (next && /[A-Za-z0-9.-]/.test(next)) return false;
      return val.indexOf('..') < 0;
    });
    scanRegex('ip', /(?:10\.\d{1,3}\.\d{1,3}\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01])\.\d{1,3}\.\d{1,3}|192\.168\.\d{1,3}\.\d{1,3})/g, function (val, prev, next) {
      if (prev && /[\dA-Za-z.]/.test(prev)) return false;
      if (next && /[\dA-Za-z.]/.test(next)) return false;
      return isValidPrivateIp(val);
    });
    scanRegex('cccd', /0\d{2}[0-3]\d{8}/g, function (val, prev, next) {
      if (prev && /[\dA-Za-z]/.test(prev)) return false;
      if (next && /[\dA-Za-z]/.test(next)) return false;
      return true;
    });
    scanRegex('phone', /(?:\+?84|0)(?:[\s.-]?)(?:3|5|7|8|9)(?:[\s.-]?\d){8}/g, function (val, prev, next) {
      if (prev && /[\dA-Za-z+]/.test(prev)) return false;
      if (next && /[\dA-Za-z]/.test(next)) return false;
      return true;
    });
    scanRegex('mst', /\d{10}(?:-\d{3})?/g, function (val, prev, next, fullText, start, end) {
      if (prev && /[\dA-Za-z]/.test(prev)) return false;
      if (next && /[\dA-Za-z]/.test(next)) return false;
      if (next === '-' && /\d/.test(fullText.charAt(end + 1))) return false;
      return true;
    });
    scanRegex('cmnd9', /\d{9}/g, function (val, prev, next) {
      if (prev && /[\dA-Za-z]/.test(prev)) return false;
      if (next && /[\dA-Za-z]/.test(next)) return false;
      return true;
    });
    raw.sort(function (a, b) {
      if (a.start !== b.start) return a.start - b.start;
      var lenDiff = (b.end - b.start) - (a.end - a.start);
      if (lenDiff !== 0) return lenDiff;
      return a.priority - b.priority;
    });
    var merged = [], lastEnd = -1;
    for (var i = 0; i < raw.length; i++) {
      if (raw[i].start >= lastEnd) {
        merged.push(raw[i]);
        lastEnd = raw[i].end;
      }
    }
    return merged;
  }

  function maskPiiValue(value, type, mode) {
    if (mode === 'full') return PII_META[type] ? PII_META[type].full : '[ĐÃ ẨN]';
    if (type === 'email') {
      var at = value.indexOf('@');
      var local = value.slice(0, at), domain = value.slice(at);
      return (local ? local.charAt(0) : '') + '***' + domain;
    }
    if (type === 'phone') {
      var digits = value.replace(/\D/g, '');
      var prefix = value.charAt(0) === '+' ? '+84' : value.slice(0, 3);
      return prefix + '***' + digits.slice(-4);
    }
    if (type === 'cccd') return value.slice(0, 3) + '******' + value.slice(-3);
    if (type === 'cmnd9') return value.slice(0, 3) + '***' + value.slice(-3);
    if (type === 'mst') return value.slice(0, 3) + '****' + value.slice(-3);
    if (type === 'ip') {
      var parts = value.split('.');
      return parts[0] + '.' + parts[1] + '.***.***';
    }
    return '***';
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
          if (!stack.length) {
            ranges.push({ start: open.start, openEnd: open.end, closeStart: m.index, end: re.lastIndex, openTag: open.tag });
          }
        }
      } else if (!/\/\s*>$/.test(tok)) {
        stack.push({ start: m.index, end: re.lastIndex, tag: tok });
      }
    }
    return ranges;
  }

  function collectTextNodes(containerXml, textTagName, skipParentTag) {
    var skipRanges = skipParentTag ? findElementRanges(containerXml, skipParentTag) : [];
    var rawNodes = findElementRanges(containerXml, textTagName);
    var nodes = [], decOffset = 0;
    for (var i = 0; i < rawNodes.length; i++) {
      var n = rawNodes[i], skipped = false;
      for (var s = 0; s < skipRanges.length; s++) {
        if (n.start >= skipRanges[s].start && n.end <= skipRanges[s].end) { skipped = true; break; }
      }
      if (skipped) continue;
      var rawInner = containerXml.slice(n.openEnd, n.closeStart);
      var dec = decodeXmlEntities(rawInner);
      nodes.push({
        start: n.start,
        openEnd: n.openEnd,
        closeStart: n.closeStart,
        end: n.end,
        openTag: n.openTag,
        dec: dec,
        decStart: decOffset,
        decEnd: decOffset + dec.length,
        dirty: false
      });
      decOffset += dec.length;
    }
    return nodes;
  }

  function processContainerPii(containerXml, textTagName, skipParentTag, typesOpt, mode, redact, location, onMatch) {
    var nodes = collectTextNodes(containerXml, textTagName, skipParentTag);
    if (!nodes.length) return { xml: containerXml, changed: false };
    var fullText = nodes.map(function (n) { return n.dec; }).join('');
    var matches = findPiiMatches(fullText, typesOpt);
    if (!matches.length) return { xml: containerXml, changed: false };
    if (onMatch) {
      for (var mi = 0; mi < matches.length; mi++) {
        var mt = matches[mi];
        onMatch({
          type: mt.type,
          label: PII_META[mt.type].label,
          previewPartial: maskPiiValue(mt.value, mt.type, 'partial'),
          previewFull: maskPiiValue(mt.value, mt.type, 'full'),
          location: location
        });
      }
    }
    if (!redact) return { xml: containerXml, changed: false };
    for (var r = matches.length - 1; r >= 0; r--) {
      var m = matches[r];
      var rep = maskPiiValue(m.value, m.type, mode);
      var firstHit = true;
      for (var ni = 0; ni < nodes.length; ni++) {
        var nd = nodes[ni];
        if (m.end <= nd.decStart || m.start >= nd.decEnd) continue;
        var ls = Math.max(0, m.start - nd.decStart);
        var le = Math.min(nd.dec.length, m.end - nd.decStart);
        if (firstHit) {
          nd.dec = nd.dec.slice(0, ls) + rep + nd.dec.slice(le);
          firstHit = false;
        } else {
          nd.dec = nd.dec.slice(0, ls) + nd.dec.slice(le);
        }
        nd.dirty = true;
      }
    }
    var out = containerXml;
    for (var k = nodes.length - 1; k >= 0; k--) {
      var node = nodes[k];
      if (!node.dirty) continue;
      var encoded = encodeXmlText(node.dec);
      var openTag = node.openTag;
      if (/(?:^\s|\s$|\s{2,})/.test(node.dec) && !/\bxml:space\s*=/.test(openTag)) {
        openTag = openTag.replace(/>$/, ' xml:space="preserve">');
      }
      out = out.slice(0, node.start) + openTag + encoded + out.slice(node.closeStart);
    }
    return { xml: out, changed: out !== containerXml };
  }

  function processXmlByContainers(xml, containerTag, textTag, skipParentTag, typesOpt, mode, redact, locationPrefix, onMatch) {
    var containers = findElementRanges(xml, containerTag);
    if (!containers.length) return { xml: xml, changed: false };
    var out = xml, anyChanged = false;
    for (var i = containers.length - 1; i >= 0; i--) {
      var c = containers[i];
      var slice = out.slice(c.start, c.end);
      var res = processContainerPii(slice, textTag, skipParentTag, typesOpt, mode, redact, locationPrefix + ' #' + (i + 1), onMatch);
      if (res.changed) {
        out = out.slice(0, c.start) + res.xml + out.slice(c.end);
        anyChanged = true;
      }
    }
    return { xml: out, changed: anyChanged };
  }

  async function runPiiPipeline(arrayBuffer, options, redact) {
    var opts = options || {}, zip = await getZip(arrayBuffer), fileNames = names(zip);
    var typesOpt = opts.types || { email: true, phone: true, cccd: true, ip: true, cmnd9: false, mst: false };
    var mode = opts.mode === 'full' ? 'full' : 'partial';
    var items = [], counts = { email: 0, phone: 0, cccd: 0, cmnd9: 0, mst: 0, ip: 0 }, changed = [];
    var hasSharedStrings = fileNames.some(function (n) { return /^xl\/sharedStrings\.xml$/i.test(n); });
    function record(item) {
      counts[item.type] = (counts[item.type] || 0) + 1;
      items.push({ id: items.length + 1, type: item.type, label: item.label, previewPartial: item.previewPartial, previewFull: item.previewFull, location: item.location });
    }
    var targets = [];
    fileNames.forEach(function (n) {
      if (/^xl\/sharedStrings\.xml$/i.test(n)) targets.push({ path: n, cTag: 'si', tTag: 't', skip: 'rPh', loc: 'sharedStrings.xml' });
      else if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(n)) targets.push({ path: n, cTag: 'is', tTag: 't', skip: 'rPh', loc: n.replace(/^xl\/worksheets\//i, '') });
      else if (/^xl\/comments\d*\.xml$/i.test(n)) targets.push({ path: n, cTag: 'text', tTag: 't', skip: 'rPh', loc: n.replace(/^xl\//i, '') });
      else if (/^word\/(?:document|header[^/]*|footer[^/]*|footnotes|endnotes|comments[^/]*)\.xml$/i.test(n)) targets.push({ path: n, cTag: 'w:p', tTag: 'w:t', skip: null, loc: n.replace(/^word\//i, '') });
      else if (/^ppt\/(?:slides\/slide\d+|notesSlides\/notesSlide\d+)\.xml$/i.test(n)) targets.push({ path: n, cTag: 'a:p', tTag: 'a:t', skip: null, loc: n.replace(/^ppt\//i, '') });
    });
    for (var ti = 0; ti < targets.length; ti++) {
      var tg = targets[ti], xml = await read(zip, tg.path);
      if (!xml) continue;
      var res = processXmlByContainers(xml, tg.cTag, tg.tTag, tg.skip, typesOpt, mode, redact, tg.loc, record);
      if (redact && res.changed) {
        if (parserErrors(res.xml).length) throw new Error('XML lỗi sau khi ẩn danh: ' + tg.path);
        zip.file(tg.path, res.xml);
        changed.push('Đã ẩn danh: ' + tg.path);
      }
    }
    if (!redact) {
      return { items: items, counts: counts, total: items.length, hasSharedStrings: hasSharedStrings };
    }
    var xmlErrors = [];
    var allXml = names(zip).filter(function (n) { return /\.xml$/i.test(n); });
    for (var xi = 0; xi < allXml.length; xi++) {
      var xp = allXml[xi], xContent = await read(zip, xp), errs = parserErrors(xContent);
      if (errs.length) xmlErrors.push({ path: xp, errors: errs });
    }
    if (xmlErrors.length) throw new Error('Một số XML bị lỗi sau ẩn danh: ' + xmlErrors.map(function (x) { return x.path; }).join(', '));
    var blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { blob: blob, items: items, counts: counts, total: items.length, changed: changed, xmlErrors: xmlErrors };
  }

  async function scanPii(arrayBuffer, options) {
    return runPiiPipeline(arrayBuffer, options, false);
  }
  async function redactPii(arrayBuffer, options) {
    return runPiiPipeline(arrayBuffer, options, true);
  }

  function buildWatermarkPict(text, color, angle, opacity) {
    var safeText = escapeXmlAttr(text);
    var safeColor = /^#[0-9A-Fa-f]{6}$/.test(color || '') ? color : '#C0C0C0';
    var rot = Number(angle) === 0 ? '0' : '315';
    var op = ['0.3', '0.45', '0.6'].indexOf(String(opacity)) >= 0 ? String(opacity) : '0.3';
    return '<w:r><w:pict>' +
      '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">' +
      '<v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas>' +
      '<v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>' +
      '<v:textpath on="t" fitshape="t"/>' +
      '<v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>' +
      '<o:lock v:ext="edit" text="t" shapetype="t"/>' +
      '</v:shapetype>' +
      '<v:shape id="PowerPlusWaterMarkObject357476642" o:spid="_x0000_s2049" type="#_x0000_t136" ' +
      'style="position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;rotation:' + rot + ';z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" ' +
      'o:allowincell="f" fillcolor="' + safeColor + '" stroked="f">' +
      '<v:fill opacity="' + op + '"/>' +
      '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="' + safeText + '"/>' +
      '</v:shape>' +
      '</w:pict></w:r>';
  }

  function stripWatermarkFromHeader(xml) {
    return xml
      .replace(/<w:pict\b[\s\S]*?<\/w:pict\s*>/gi, function (tag) { return /PowerPlusWaterMarkObject|WordPictureWatermark/i.test(tag) ? '' : tag; })
      .replace(/<v:shape\b(?=[^>]*(?:PowerPlusWaterMarkObject|WordPictureWatermark))[^>]*\/>/gi, '')
      .replace(/<v:shape\b[^>]*>[\s\S]*?<\/v:shape\s*>/gi, function (tag) { return /PowerPlusWaterMarkObject|WordPictureWatermark/i.test(tag) ? '' : tag; });
  }

  function ensureXmlns(xml, tagName, prefix, uri) {
    var re = new RegExp('<' + escapeRe(tagName) + '(\\b[^>]*)>', 'i');
    return xml.replace(re, function (full, attrs) {
      if (new RegExp('\\bxmlns:' + escapeRe(prefix) + '\\s*=').test(attrs)) return full;
      return '<' + tagName + attrs + ' xmlns:' + prefix + '="' + uri + '">';
    });
  }

  async function addWordWatermark(arrayBuffer, options) {
    var opts = options || {}, zip = await getZip(arrayBuffer), fileNames = names(zip);
    var docXml = await read(zip, 'word/document.xml');
    if (!docXml) throw new Error('Không tìm thấy word/document.xml trong tài liệu Word.');
    var rawText = String(opts.text || 'BẢN NHÁP').replace(/[\x00-\x1F\x7F]/g, '').trim().slice(0, 60) || 'BẢN NHÁP';
    var pictRun = buildWatermarkPict(rawText, opts.color, opts.angle, opts.opacity);
    var relsPath = 'word/_rels/document.xml.rels';
    var relsXml = await read(zip, relsPath);
    if (!relsXml) relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';

    var sectRe = /<w:sectPr\b[^>]*\/>|<w:sectPr\b[^>]*>[\s\S]*?<\/w:sectPr\s*>/gi;
    var sectMatches = [], sm;
    while ((sm = sectRe.exec(docXml))) sectMatches.push({ text: sm[0], start: sm.index, end: sectRe.lastIndex });
    var lastSect = sectMatches.length ? sectMatches[sectMatches.length - 1] : null;
    if (!lastSect) throw new Error('Không tìm thấy <w:sectPr> trong word/document.xml.');

    var defaultRid = '';
    var hrRe = /<w:headerReference\b[^>]*\/?>/gi, hrm;
    while ((hrm = hrRe.exec(lastSect.text))) {
      var hrTag = hrm[0];
      if (/\bw:type\s*=\s*(['"])default\1/i.test(hrTag)) {
        var ridM = hrTag.match(/\br:id\s*=\s*(['"])([^'"]+)\1/i);
        if (ridM) { defaultRid = ridM[2]; break; }
      }
    }

    var changed = [], headerPath = '';
    if (defaultRid) {
      var relTagRe = /<Relationship\b[^>]*\/?\s*>/gi, rtm;
      while ((rtm = relTagRe.exec(relsXml))) {
        var idM = rtm[0].match(/\bId\s*=\s*(['"])([^'"]+)\1/i);
        if (idM && idM[2] === defaultRid) {
          var tgtM = rtm[0].match(/\bTarget\s*=\s*(['"])([^'"]+)\1/i);
          if (tgtM) headerPath = resolveTarget('word/document.xml', tgtM[2]);
          break;
        }
      }
    }

    if (headerPath && zip.file(headerPath)) {
      var hdrXml = await read(zip, headerPath);
      hdrXml = stripWatermarkFromHeader(hdrXml);
      hdrXml = ensureXmlns(hdrXml, 'w:hdr', 'v', 'urn:schemas-microsoft-com:vml');
      hdrXml = ensureXmlns(hdrXml, 'w:hdr', 'o', 'urn:schemas-microsoft-com:office:office');
      var pMatch = hdrXml.match(/<w:p(?:\s[^>]*)?\/>|<w:p(?:\s[^>]*)?>/i);
      if (pMatch) {
        var pIdx = pMatch.index;
        if (/\/\s*>$/.test(pMatch[0])) {
          var openP = pMatch[0].replace(/\/\s*>$/, '>');
          hdrXml = hdrXml.slice(0, pIdx) + openP + pictRun + '</w:p>' + hdrXml.slice(pIdx + pMatch[0].length);
        } else {
          var afterOpen = pIdx + pMatch[0].length;
          var pPrM = hdrXml.slice(afterOpen).match(/^\s*(?:<w:pPr\b[^>]*\/>|<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr\s*>)/i);
          var insertAt = afterOpen + (pPrM ? pPrM[0].length : 0);
          hdrXml = hdrXml.slice(0, insertAt) + pictRun + hdrXml.slice(insertAt);
        }
      } else {
        hdrXml = hdrXml.replace(/<\/w:hdr\s*>/i, '<w:p>' + pictRun + '</w:p></w:hdr>');
      }
      if (parserErrors(hdrXml).length) throw new Error('XML header lỗi sau khi chèn watermark: ' + headerPath);
      zip.file(headerPath, hdrXml);
      changed.push('Đã chèn watermark vào header sẵn có: ' + headerPath);
    } else {
      var n = 1;
      while (zip.file('word/header' + n + '.xml')) n++;
      headerPath = 'word/header' + n + '.xml';
      var newHdr = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
        'xmlns:v="urn:schemas-microsoft-com:vml" ' +
        'xmlns:o="urn:schemas-microsoft-com:office:office">' +
        '<w:p>' + pictRun + '</w:p></w:hdr>';
      if (parserErrors(newHdr).length) throw new Error('XML header mới không hợp lệ.');
      zip.file(headerPath, newHdr);
      changed.push('Đã tạo header mới cho watermark: ' + headerPath);

      var usedIds = Object.create(null);
      relsXml.replace(/\bId\s*=\s*(['"])([^'"]+)\1/gi, function (_, _q, id) { usedIds[id] = true; return _; });
      var rNum = 1;
      while (usedIds['rId' + rNum]) rNum++;
      var newRid = 'rId' + rNum;
      var newRel = '<Relationship Id="' + newRid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header' + n + '.xml"/>';
      relsXml = relsXml.replace(/<\/Relationships\s*>/i, newRel + '</Relationships>');
      if (parserErrors(relsXml).length) throw new Error('XML relationship lỗi sau khi thêm header.');
      zip.file(relsPath, relsXml);
      changed.push('Đã thêm Relationship: ' + newRid);

      var ctXml = await read(zip, '[Content_Types].xml');
      if (ctXml && ctXml.indexOf('/' + headerPath) < 0) {
        var overrideTag = '<Override PartName="/' + headerPath + '" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>';
        ctXml = ctXml.replace(/<\/Types\s*>/i, overrideTag + '</Types>');
        if (parserErrors(ctXml).length) throw new Error('XML [Content_Types].xml lỗi.');
        zip.file('[Content_Types].xml', ctXml);
        changed.push('Đã cập nhật [Content_Types].xml');
      }

      docXml = ensureXmlns(docXml, 'w:document', 'r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships');
      var sectMatches2 = [];
      sectRe.lastIndex = 0;
      while ((sm = sectRe.exec(docXml))) sectMatches2.push({ text: sm[0], start: sm.index, end: sectRe.lastIndex });
      var targetSect = sectMatches2[sectMatches2.length - 1];
      var hdrRef = '<w:headerReference w:type="default" r:id="' + newRid + '"/>';
      var updatedSect;
      if (/\/\s*>$/.test(targetSect.text)) {
        updatedSect = targetSect.text.replace(/\/\s*>$/, '>' + hdrRef + '</w:sectPr>');
      } else {
        updatedSect = targetSect.text.replace(/^<w:sectPr\b[^>]*>/i, function (open) { return open + hdrRef; });
      }
      docXml = docXml.slice(0, targetSect.start) + updatedSect + docXml.slice(targetSect.end);
      if (parserErrors(docXml).length) throw new Error('XML word/document.xml lỗi sau khi gắn headerReference.');
      zip.file('word/document.xml', docXml);
      changed.push('Đã gắn headerReference vào word/document.xml');
    }

    var blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { blob: blob, extension: opts.sourceExtension || 'docx', changed: changed };
  }

  function parseRelsMap(relsXml, sourcePath) {
    var map = Object.create(null);
    if (!relsXml) return map;
    relsXml.replace(/<Relationship\b[^>]*\/?\s*>/gi, function (tag) {
      var idM = tag.match(/\bId\s*=\s*(['"])([^'"]+)\1/i);
      var tgtM = tag.match(/\bTarget\s*=\s*(['"])([^'"]+)\1/i);
      var typeM = tag.match(/\bType\s*=\s*(['"])([^'"]+)\1/i);
      if (idM && tgtM) {
        map[idM[2]] = {
          id: idM[2],
          target: resolveTarget(sourcePath, tgtM[2]),
          type: typeM ? typeM[2] : ''
        };
      }
      return tag;
    });
    return map;
  }

  async function inspectPptxOnZip(zip) {
    var fileNames = names(zip);
    var presXml = await read(zip, 'ppt/presentation.xml');
    var result = { hiddenSlides: [], unusedLayouts: [], totalSlides: 0, totalLayouts: 0 };
    if (!presXml) return result;
    var presRels = parseRelsMap(await read(zip, 'ppt/_rels/presentation.xml.rels'), 'ppt/presentation.xml');
    var sldIds = [];
    presXml.replace(/<p:sldId\b[^>]*\/?>/gi, function (tag) {
      var ridM = tag.match(/\br:id\s*=\s*(['"])([^'"]+)\1/i);
      if (ridM && presRels[ridM[2]]) sldIds.push({ rid: ridM[2], path: presRels[ridM[2]].target });
      return tag;
    });
    result.totalSlides = sldIds.length;
    var keptSlides = [];
    for (var i = 0; i < sldIds.length; i++) {
      var sp = sldIds[i].path;
      var sXml = await read(zip, sp);
      var sldOpen = (sXml.match(/<p:sld\b[^>]*>/i) || [''])[0];
      if (/\bshow\s*=\s*(['"])(?:0|false)\1/i.test(sldOpen)) {
        result.hiddenSlides.push({ rid: sldIds[i].rid, path: sp });
      } else {
        keptSlides.push(sp);
      }
    }
    var usedLayouts = Object.create(null);
    for (var k = 0; k < keptSlides.length; k++) {
      var kPath = keptSlides[k];
      var kRelsPath = kPath.replace(/^(.*)\/([^/]+)$/, '$1/_rels/$2.rels');
      var kRels = parseRelsMap(await read(zip, kRelsPath), kPath);
      Object.keys(kRels).forEach(function (rid) {
        if (/\/slideLayout$/i.test(kRels[rid].type) || /^ppt\/slideLayouts\//i.test(kRels[rid].target)) {
          usedLayouts[kRels[rid].target] = true;
        }
      });
    }
    var allLayouts = fileNames.filter(function (n) { return /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(n); });
    result.totalLayouts = allLayouts.length;
    allLayouts.forEach(function (lp) {
      if (!usedLayouts[lp]) result.unusedLayouts.push(lp);
    });
    return result;
  }

  async function inspectPptxCleanup(arrayBuffer) {
    var zip = await getZip(arrayBuffer);
    return inspectPptxOnZip(zip);
  }

  async function cleanPptxOnZip(zip, opts, deleted, changed) {
    var presXml = await read(zip, 'ppt/presentation.xml');
    if (!presXml) return;
    var presRelsPath = 'ppt/_rels/presentation.xml.rels';
    var presRelsXml = await read(zip, presRelsPath);
    var presRels = parseRelsMap(presRelsXml, 'ppt/presentation.xml');
    var info = await inspectPptxOnZip(zip);

    if (opts.removeHiddenSlides && info.hiddenSlides.length) {
      var hiddenMap = Object.create(null);
      var hiddenRids = Object.create(null);
      info.hiddenSlides.forEach(function (h) { hiddenMap[h.path] = true; hiddenRids[h.rid] = true; });

      var keptSlides = [];
      presXml.replace(/<p:sldId\b[^>]*\/?>/gi, function (tag) {
        var ridM = tag.match(/\br:id\s*=\s*(['"])([^'"]+)\1/i);
        if (ridM && presRels[ridM[2]] && !hiddenRids[ridM[2]]) keptSlides.push(presRels[ridM[2]].target);
        return tag;
      });

      var keptNotes = Object.create(null);
      for (var ks = 0; ks < keptSlides.length; ks++) {
        var kRelsPath = keptSlides[ks].replace(/^(.*)\/([^/]+)$/, '$1/_rels/$2.rels');
        var kRels = parseRelsMap(await read(zip, kRelsPath), keptSlides[ks]);
        Object.keys(kRels).forEach(function (rid) {
          if (/^ppt\/notesSlides\//i.test(kRels[rid].target)) keptNotes[kRels[rid].target] = true;
        });
      }

      var nextPres = presXml.replace(/<p:sldId\b[^>]*\/?>/gi, function (tag) {
        var ridM = tag.match(/\br:id\s*=\s*(['"])([^'"]+)\1/i);
        return ridM && hiddenRids[ridM[2]] ? '' : tag;
      });
      if (nextPres !== presXml) {
        zip.file('ppt/presentation.xml', nextPres);
        changed.push('Đã gỡ ' + info.hiddenSlides.length + ' slide ẩn khỏi presentation.xml');
      }

      for (var hi = 0; hi < info.hiddenSlides.length; hi++) {
        var sp = info.hiddenSlides[hi].path;
        var sRelsPath = sp.replace(/^(.*)\/([^/]+)$/, '$1/_rels/$2.rels');
        var sRels = parseRelsMap(await read(zip, sRelsPath), sp);
        Object.keys(sRels).forEach(function (rid) {
          var tgt = sRels[rid].target;
          if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(tgt) && !keptNotes[tgt]) {
            if (zip.file(tgt)) { zip.remove(tgt); deleted[tgt] = true; changed.push('Đã xóa notesSlide riêng của slide ẩn: ' + tgt); }
            var nRels = tgt.replace(/^(.*)\/([^/]+)$/, '$1/_rels/$2.rels');
            if (zip.file(nRels)) { zip.remove(nRels); deleted[nRels] = true; }
          }
        });
        if (zip.file(sp)) { zip.remove(sp); deleted[sp] = true; changed.push('Đã xóa slide ẩn: ' + sp); }
        if (zip.file(sRelsPath)) { zip.remove(sRelsPath); deleted[sRelsPath] = true; }
      }
    }

    if (opts.removeUnusedLayouts) {
      var afterInfo = await inspectPptxOnZip(zip);
      var unusedSet = Object.create(null);
      afterInfo.unusedLayouts.forEach(function (lp) { unusedSet[lp] = true; });
      var masterRelsFiles = names(zip).filter(function (n) { return /^ppt\/slideMasters\/_rels\/slideMaster\d+\.xml\.rels$/i.test(n); });
      var safeToDelete = Object.create(null);

      for (var mi = 0; mi < masterRelsFiles.length; mi++) {
        var mrPath = masterRelsFiles[mi];
        var mPath = relationshipSource(mrPath);
        var mrXml = await read(zip, mrPath);
        var mRels = parseRelsMap(mrXml, mPath);
        var masterLayouts = [];
        Object.keys(mRels).forEach(function (rid) {
          if (/^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(mRels[rid].target)) {
            masterLayouts.push({ rid: rid, path: mRels[rid].target });
          }
        });
        var keptMasterLayouts = masterLayouts.filter(function (l) { return !unusedSet[l.path]; });
        var removable = masterLayouts.filter(function (l) { return unusedSet[l.path]; });
        if (!keptMasterLayouts.length && removable.length) {
          // Keep at least 1 layout so slideMaster never ends up with 0 layouts.
          removable.shift();
        }
        if (removable.length) {
          var removeRids = Object.create(null);
          removable.forEach(function (l) { removeRids[l.rid] = true; safeToDelete[l.path] = true; });
          var mXml = await read(zip, mPath);
          if (mXml) {
            var nextMXml = mXml.replace(/<p:sldLayoutId\b[^>]*\/?>/gi, function (tag) {
              var ridM = tag.match(/\br:id\s*=\s*(['"])([^'"]+)\1/i);
              return ridM && removeRids[ridM[2]] ? '' : tag;
            });
            if (nextMXml !== mXml) {
              zip.file(mPath, nextMXml);
              changed.push('Đã cập nhật sldLayoutIdLst trong ' + mPath);
            }
          }
        }
      }

      Object.keys(safeToDelete).forEach(function (lp) {
        if (zip.file(lp)) { zip.remove(lp); deleted[lp] = true; changed.push('Đã xóa layout thừa: ' + lp); }
        var lRels = lp.replace(/^(.*)\/([^/]+)$/, '$1/_rels/$2.rels');
        if (zip.file(lRels)) { zip.remove(lRels); deleted[lRels] = true; }
      });
    }
  }

  async function cleanPptxSlides(arrayBuffer, options) {
    var opts = options || {}, zip = await getZip(arrayBuffer), deleted = Object.create(null), changed = [];
    await cleanPptxOnZip(zip, opts, deleted, changed);
    var relFiles = names(zip).filter(function (n) { return /\.rels$/i.test(n); });
    for (var ri = 0; ri < relFiles.length; ri++) {
      var relPath = relFiles[ri], relXml = await read(zip, relPath), cleanedRel = removeRelationships(relXml, relationshipSource(relPath), deleted);
      if (cleanedRel.changed) { zip.file(relPath, cleanedRel.text); changed.push('Đã dọn Relationship: ' + relPath); }
    }
    var types = await read(zip, '[Content_Types].xml');
    var typeResult = removeOverrides(types, deleted);
    if (typeResult.changed) { zip.file('[Content_Types].xml', typeResult.text); changed.push('Đã cập nhật Content Types'); }
    var xmlErrors = [];
    var allXml = names(zip).filter(function (n) { return /\.(?:xml|rels)$/i.test(n); });
    for (var xi = 0; xi < allXml.length; xi++) {
      var p = allXml[xi], x = await read(zip, p), errs = parserErrors(x);
      if (errs.length) xmlErrors.push({ path: p, errors: errs });
    }
    if (xmlErrors.length) throw new Error('Một số XML bị lỗi sau dọn PPT: ' + xmlErrors.map(function (x) { return x.path; }).join(', '));
    var blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { blob: blob, extension: opts.sourceExtension || 'pptx', changed: changed, xmlErrors: xmlErrors };
  }

  async function inspectSanitizeTargets(arrayBuffer) {
    var zip = await getZip(arrayBuffer), fileNames = names(zip);
    var result = { macros: [], activeX: [], ctrlProps: [], externalLinks: 0, externalTargets: [], digitalSignature: false, watermarks: [], connections: 0, queryTables: 0, markAsFinal: false, insertions: 0, deletions: 0, trackRevisions: 0, comments: 0, embeddedFonts: 0, embeddedFontBytes: 0, notesSlides: 0, notesWithText: 0, hiddenSlides: 0, unusedLayouts: 0 };
    fileNames.forEach(function (name) {
      if (MACRO_PART.test(name) || /(?:^|\/)vbaProject\.bin$/i.test(name)) result.macros.push(name);
      if (/\/activeX\//i.test('/' + name)) result.activeX.push(name);
      if (/\/ctrlProps\//i.test('/' + name)) result.ctrlProps.push(name);
      if (/^xl\/externalLinks\//i.test(name)) result.externalLinks++;
      if (/^xl\/connections\.xml$/i.test(name)) result.connections++;
      if (/^xl\/queryTables\//i.test(name)) result.queryTables++;
      if (/^ppt\/fonts\//i.test(name)) { result.embeddedFonts++; result.embeddedFontBytes += zip.files[name]._data && zip.files[name]._data.uncompressedSize || 0; }
      if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(name)) result.notesSlides++;
      if (/^_xmlsignatures\//i.test(name)) result.digitalSignature = true;
    });
    await Promise.all(fileNames.filter(function (n) { return /\.(?:xml|rels)$/i.test(n); }).map(async function (name) {
      var xml = await read(zip, name);
      if (/\.rels$/i.test(name)) {
        if (/digital-signature\/origin/i.test(xml)) result.digitalSignature = true;
        xml.replace(/<Relationship\b[^>]*\bTargetMode\s*=\s*(['"])External\1[^>]*>/gi,function(tag){var target=(tag.match(/\bTarget\s*=\s*(['"])(.*?)\1/i)||[])[2]||'';if(/^(?:https?:|file:|mailto:)|^\\\\/i.test(target))result.externalTargets.push({part:name,target:target});return tag;});
      }
      if (/^word\/header[^/]*\.xml$/i.test(name) && /PowerPlusWaterMarkObject|WordPictureWatermark/i.test(xml)) result.watermarks.push(name);
      if (/^docProps\/custom\.xml$/i.test(name) && /<property\b[^>]*\bname\s*=\s*(['"])_MarkAsFinal\1/i.test(xml)) result.markAsFinal = true;
      if (/^word\//i.test(name)) {
        result.insertions += count(xml, /<w:ins\b/gi); result.deletions += count(xml, /<w:del\b/gi);
        result.trackRevisions += count(xml, /<w:trackRevisions\b/gi);
        if (/^word\/comments\.xml$/i.test(name)) result.comments += count(xml, /<w:comment\b/gi);
      }
      if (/^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(name) && detectNotes(xml)) result.notesWithText++;
    }));
    var wb = await read(zip, 'xl/workbook.xml');
    result.externalLinks = Math.max(result.externalLinks, count(wb, /<externalReference\b/gi));
    if (names(zip).some(function (n) { return /^ppt\/presentation\.xml$/i.test(n); })) {
      try {
        var pptInfo = await inspectPptxOnZip(zip);
        result.hiddenSlides = pptInfo.hiddenSlides.length;
        result.unusedLayouts = pptInfo.unusedLayouts.length;
        result.totalSlides = pptInfo.totalSlides;
        result.totalLayouts = pptInfo.totalLayouts;
      } catch (_) { /* keep zero counts */ }
    }
    return result;
  }

  async function sanitizeOffice(arrayBuffer, options) {
    var opts = options || {}, zip = await getZip(arrayBuffer), fileNames = names(zip), deleted = Object.create(null), changed = [];
    function remove(path, reason) { if (zip.file(path)) { zip.remove(path); deleted[path] = true; changed.push(reason + ': ' + path); } }
    if (opts.removeMacros) fileNames.forEach(function (n) { if (MACRO_PART.test(n) || /(?:^|\/)vbaProject\.bin$/i.test(n)) remove(n, 'Đã gỡ thành phần macro'); });
    if (opts.removeExternalLinks) {
      fileNames.forEach(function (n) { if (/^xl\/externalLinks\//i.test(n)) remove(n, 'Đã gỡ liên kết ngoài'); });
      var wbXml = await read(zip, 'xl/workbook.xml');
      var extRefs = removeElement(wbXml, 'externalReferences', false);
      if (extRefs.changed) { zip.file('xl/workbook.xml', extRefs.text); changed.push('Đã gỡ khai báo externalReferences'); }
    }
    if (opts.removeExternalContent) {
      var relNames=names(zip).filter(function(n){return /\.rels$/i.test(n);});
      for(var ei=0;ei<relNames.length;ei++){var ep=relNames[ei],ex=await read(zip,ep),nextEx=ex.replace(/<Relationship\b(?=[^>]*\bTargetMode\s*=\s*(['"])External\1)[^>]*\/?\s*>/gi,'');if(nextEx!==ex){zip.file(ep,nextEx);changed.push('Đã gỡ Relationship ngoài: '+ep);}}
      var partNames=names(zip).filter(function(n){return /\.xml$/i.test(n);});
      for(var pi=0;pi<partNames.length;pi++){var pp=partNames[pi],px=await read(zip,pp),po=px;if(/^xl\/worksheets\//i.test(pp))po=po.replace(/<(?:\w+:)?hyperlink\b[^>]*\/?\s*>/gi,'').replace(/<(?:\w+:)?hyperlinks\b[^>]*>\s*<\/(?:\w+:)?hyperlinks\s*>/gi,'');if(/^word\//i.test(pp))po=po.replace(/<w:hyperlink\b[^>]*>/gi,'').replace(/<\/w:hyperlink\s*>/gi,'');if(po!==px){if(parserErrors(po).length)throw new Error('XML lỗi sau khi gỡ liên kết: '+pp);zip.file(pp,po);changed.push('Đã gỡ hyperlink trong nội dung: '+pp);}}
    }
    if (opts.removeWatermarks) {
      var headers=names(zip).filter(function(n){return /^word\/header[^/]*\.xml$/i.test(n);});
      for(var wi2=0;wi2<headers.length;wi2++){var hp=headers[wi2],hx=await read(zip,hp),ho=hx.replace(/<w:pict\b[\s\S]*?<\/w:pict\s*>/gi,function(tag){return /PowerPlusWaterMarkObject|WordPictureWatermark/i.test(tag)?'':tag;}).replace(/<v:shape\b(?=[^>]*(?:PowerPlusWaterMarkObject|WordPictureWatermark))[^>]*\/>/gi,'').replace(/<v:shape\b[^>]*>[\s\S]*?<\/v:shape\s*>/gi,function(tag){return /PowerPlusWaterMarkObject|WordPictureWatermark/i.test(tag)?'':tag;});if(ho!==hx){if(parserErrors(ho).length)throw new Error('XML lỗi sau khi gỡ watermark: '+hp);zip.file(hp,ho);changed.push('Đã gỡ watermark Word: '+hp);}}
    }
    if (opts.removeConnections) fileNames.forEach(function (n) { if (/^xl\/connections\.xml$/i.test(n) || /^xl\/queryTables\//i.test(n)) remove(n, 'Đã gỡ kết nối/bảng truy vấn'); });
    if (opts.removeMarkAsFinal) {
      var custom = await read(zip, 'docProps/custom.xml');
      var nextCustom = custom.replace(/<property\b(?=[^>]*\bname\s*=\s*(['"])_MarkAsFinal\1)[^>]*>[\s\S]*?<\/property\s*>/gi, '');
      if (nextCustom !== custom) { zip.file('docProps/custom.xml', nextCustom); changed.push('Đã gỡ cờ _MarkAsFinal'); }
    }
    if (opts.acceptChanges || opts.removeComments) {
      var wordFiles = fileNames.filter(function (n) { return /^word\/(?:document|header[^/]*|footer[^/]*|footnotes|endnotes)\.xml$/i.test(n); });
      for (var wi = 0; wi < wordFiles.length; wi++) {
        var wordPath = wordFiles[wi], wordXml = await read(zip, wordPath), orig = wordXml;
        if (opts.acceptChanges) {
          wordXml = removeElement(wordXml, 'w:del', false).text;
          wordXml = removeElement(wordXml, 'w:ins', true).text;
          ['w:rPrChange','w:pPrChange','w:sectPrChange','w:tblPrChange','w:tblGridChange','w:trPrChange','w:tcPrChange'].forEach(function (tag) { wordXml = removeElement(wordXml, tag, false).text; });
        }
        if (opts.removeComments) ['w:commentRangeStart','w:commentRangeEnd','w:commentReference'].forEach(function (tag) { wordXml = stripTag(wordXml, tag).text; });
        if (wordXml !== orig) { zip.file(wordPath, wordXml); changed.push('Đã dọn nội dung Word: ' + wordPath); }
      }
      if (opts.acceptChanges) {
        var settings = await read(zip, 'word/settings.xml'), cleanSettings = stripTag(settings, 'w:trackRevisions');
        if (cleanSettings.changed) { zip.file('word/settings.xml', cleanSettings.text); changed.push('Đã tắt trackRevisions'); }
      }
      if (opts.removeComments) fileNames.forEach(function (n) { if (/^word\/comments[^/]*\.xml$/i.test(n)) remove(n, 'Đã gỡ comments'); });
    }
    if (opts.removeFonts) {
      fileNames.forEach(function (n) { if (/^ppt\/fonts\//i.test(n)) remove(n, 'Đã gỡ font nhúng'); });
      var presentation = await read(zip, 'ppt/presentation.xml'), cleanPresentation = removeElement(presentation, 'p:embeddedFontLst', false);
      if (cleanPresentation.changed) { zip.file('ppt/presentation.xml', cleanPresentation.text); changed.push('Đã gỡ danh sách font nhúng'); }
    }
    if (opts.removeSpeakerNotes) fileNames.forEach(function (n) { if (/^ppt\/notesSlides\//i.test(n)) remove(n, 'Đã gỡ Speaker Notes'); });

    // Remove relationships that now point to deleted parts; this also covers comment, query and note rels.
    var relFiles = names(zip).filter(function (n) { return /\.rels$/i.test(n); });
    for (var ri = 0; ri < relFiles.length; ri++) {
      var relPath = relFiles[ri], relXml = await read(zip, relPath), cleanedRel = removeRelationships(relXml, relationshipSource(relPath), deleted);
      if (cleanedRel.changed) { zip.file(relPath, cleanedRel.text); changed.push('Đã dọn Relationship: ' + relPath); }
    }
    var types = await read(zip, '[Content_Types].xml');
    var typeResult = removeOverrides(types, deleted), typeXml = typeResult.text;
    if (opts.removeMacros) {
      Object.keys(MAIN_TYPES).forEach(function (folder) {
        if (names(zip).some(function (n) { return n.toLowerCase() === (folder + '/' + (folder === 'xl' ? 'workbook.xml' : folder === 'word' ? 'document.xml' : 'presentation.xml')); })) {
          var macroType = MAIN_TYPES[folder][0], cleanType = MAIN_TYPES[folder][1];
          typeXml = typeXml.replace(new RegExp(escapeRe(macroType), 'gi'), cleanType);
        }
      });
    }
    if (opts.removeMacros && !names(zip).some(function (n) { return /\.bin$/i.test(n); })) {
      var noBin = typeXml.replace(/<Default\b(?=[^>]*\bExtension\s*=\s*(['"])bin\1)[^>]*\/?\s*>/gi, '');
      if (noBin !== typeXml) changed.push('Đã gỡ Default bin không còn cần thiết');
      typeXml = noBin;
    }
    if (typeXml !== types) { zip.file('[Content_Types].xml', typeXml); changed.push('Đã cập nhật Content Types'); }

    var xmlErrors = [];
    var changedXml = names(zip).filter(function (n) { return /\.xml$/i.test(n); });
    for (var xi = 0; xi < changedXml.length; xi++) {
      var path = changedXml[xi], xml = await read(zip, path), errs = parserErrors(xml);
      if (errs.length) xmlErrors.push({ path: path, errors: errs });
    }
    if (xmlErrors.length) throw new Error('Một số XML bị lỗi sau xử lý: ' + xmlErrors.map(function (x) { return x.path; }).join(', '));
    var ext = opts.sourceExtension || 'xlsx';
    if (opts.removeMacros) {
      if (names(zip).some(function (n) { return /^xl\/workbook\.xml$/i.test(n); })) ext = 'xlsx';
      else if (names(zip).some(function (n) { return /^word\/document\.xml$/i.test(n); })) ext = 'docx';
      else if (names(zip).some(function (n) { return /^ppt\/presentation\.xml$/i.test(n); })) ext = 'pptx';
    }
    var blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', compressionOptions: { level: 6 } });
    return { blob: blob, extension: ext, changed: changed, warnings: opts.removeMacros && (fileNames.some(function (n) { return /\/(?:activeX|ctrlProps)\//i.test('/' + n); })) ? ['Nút hoặc ActiveX có thể ngừng chạy sau khi gỡ macro.'] : [], xmlErrors: xmlErrors };
  }

  async function extractSpeakerNotes(arrayBuffer) {
    var zip = await getZip(arrayBuffer), fileNames = names(zip).filter(function (n) { return /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(n); });
    fileNames.sort(function (a, b) { return Number(a.match(/notesSlide(\d+)/i)[1]) - Number(b.match(/notesSlide(\d+)/i)[1]); });
    var lines = [];
    for (var i = 0; i < fileNames.length; i++) {
      var xml = await read(zip, fileNames[i]), slideNo = Number(fileNames[i].match(/notesSlide(\d+)/i)[1]);
      var text = xml.replace(/<p:sp\b[\s\S]*?<\/p:sp>/gi, function (shape) {
        if (/\bp:ph\b[^>]*\btype\s*=\s*(['"])sldNum\1/i.test(shape)) return '';
        return shape;
      });
      text = (text.match(/<a:t\b[^>]*>[\s\S]*?<\/a:t>/gi) || []).map(function (tag) { return tag.replace(/^<a:t\b[^>]*>|<\/a:t>$/gi, ''); }).join('');
      text = text.replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>');
      if (text.trim()) lines.push('Slide ' + slideNo + ': ' + text.trim());
    }
    return lines.join('\n');
  }

  function xmlAttr(tag, name) {
    var m = new RegExp('\\b' + name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*=\\s*(["\'])([\\s\\S]*?)\\1', 'i').exec(tag || '');
    return m ? decodeXmlEntities(m[2]) : '';
  }
  function joinTagText(xml, tagName) {
    var re = new RegExp('<(?:\\w+:)?' + tagName + '\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?' + tagName + '\\s*>', 'gi'), out = [], m;
    while ((m = re.exec(xml))) out.push(decodeXmlEntities(m[1]));
    return out.join('');
  }
  function elementBlocks(xml, tagName) {
    var re = new RegExp('<(?:\\w+:)?' + tagName + '\\b[^>]*>[\\s\\S]*?</(?:\\w+:)?' + tagName + '\\s*>', 'gi'), out = [], m;
    while ((m = re.exec(xml))) out.push(m[0]);
    return out;
  }

  async function extractCommentsTrack(arrayBuffer) {
    var zip = await getZip(arrayBuffer), fileNames = names(zip), items = [];
    function push(kind, author, date, location, text) {
      var clean = String(text || '').replace(/\s+/g, ' ').trim();
      if (clean) items.push({ kind: kind, author: String(author || ''), date: String(date || ''), location: String(location || ''), text: clean });
    }
    // Word: comments*.xml + track changes trong document.xml
    var wordCommentFiles = fileNames.filter(function (n) { return /^word\/comments[^/]*\.xml$/i.test(n); });
    for (var ci = 0; ci < wordCommentFiles.length; ci++) {
      var cx = await read(zip, wordCommentFiles[ci]);
      elementBlocks(cx, 'comment').forEach(function (block, ix) {
        var open = block.slice(0, block.indexOf('>') + 1);
        push('Bình luận', xmlAttr(open, 'w:author') || xmlAttr(open, 'author'), xmlAttr(open, 'w:date') || xmlAttr(open, 'date'), 'Bình luận #' + (xmlAttr(open, 'w:id') || xmlAttr(open, 'id') || ix + 1), joinTagText(block, 't'));
      });
    }
    var wordDocs = fileNames.filter(function (n) { return /^word\/(?:document|header[^/]*|footer[^/]*|footnotes|endnotes)\.xml$/i.test(n); });
    for (var wi = 0; wi < wordDocs.length; wi++) {
      var wx = await read(zip, wordDocs[wi]);
      var locBase = wordDocs[wi].replace(/^word\//i, '');
      elementBlocks(wx, 'ins').forEach(function (block, ix) {
        var open = block.slice(0, block.indexOf('>') + 1);
        push('Track: Thêm', xmlAttr(open, 'w:author') || xmlAttr(open, 'author'), xmlAttr(open, 'w:date') || xmlAttr(open, 'date'), locBase + ' #' + (xmlAttr(open, 'w:id') || xmlAttr(open, 'id') || ix + 1), joinTagText(block, 't'));
      });
      elementBlocks(wx, 'del').forEach(function (block, ix) {
        var open = block.slice(0, block.indexOf('>') + 1);
        push('Track: Xóa', xmlAttr(open, 'w:author') || xmlAttr(open, 'author'), xmlAttr(open, 'w:date') || xmlAttr(open, 'date'), locBase + ' #' + (xmlAttr(open, 'w:id') || xmlAttr(open, 'id') || ix + 1), joinTagText(block, 'delText'));
      });
    }
    // Excel: comments*.xml + threadedComments
    var xlCommentFiles = fileNames.filter(function (n) { return /^xl\/comments[^/]*\.xml$/i.test(n); });
    for (var ei = 0; ei < xlCommentFiles.length; ei++) {
      var ex = await read(zip, xlCommentFiles[ei]);
      elementBlocks(ex, 'comment').forEach(function (block) {
        var open = block.slice(0, block.indexOf('>') + 1);
        push('Bình luận', xmlAttr(open, 'author'), '', xmlAttr(open, 'ref') || xlCommentFiles[ei].replace(/^xl\//i, ''), joinTagText(block, 't'));
      });
    }
    var personNames = Object.create(null);
    var personXml = await read(zip, 'xl/persons/person.xml');
    if (personXml) {
      var pRe = /<(?:\w+:)?person\b[^>]*>/gi, pm;
      while ((pm = pRe.exec(personXml))) personNames[xmlAttr(pm[0], 'id')] = xmlAttr(pm[0], 'displayName') || xmlAttr(pm[0], 'name');
    }
    var tcFiles = fileNames.filter(function (n) { return /^xl\/threadedComments\/threadedComment[^/]*\.xml$/i.test(n); });
    for (var ti = 0; ti < tcFiles.length; ti++) {
      var tx = await read(zip, tcFiles[ti]);
      elementBlocks(tx, 'threadedComment').forEach(function (block) {
        var open = block.slice(0, block.indexOf('>') + 1);
        var pid = xmlAttr(open, 'personId');
        push('Bình luận luồng', personNames[pid] || (pid ? 'Người ' + pid : ''), xmlAttr(open, 'dT'), xmlAttr(open, 'ref') || tcFiles[ti].replace(/^xl\//i, ''), joinTagText(block, 't'));
      });
    }
    // PowerPoint: comments/commentN.xml + commentAuthors.xml
    var pptAuthors = Object.create(null);
    var authorXml = await read(zip, 'ppt/commentAuthors.xml');
    if (authorXml) {
      var aRe = /<(?:\w+:)?cmAuthor\b[^>]*>/gi, am;
      while ((am = aRe.exec(authorXml))) pptAuthors[xmlAttr(am[0], 'id')] = xmlAttr(am[0], 'name');
    }
    var pptCommentFiles = fileNames.filter(function (n) { return /^ppt\/comments\/comment\d+\.xml$/i.test(n); });
    for (var pi = 0; pi < pptCommentFiles.length; pi++) {
      var px = await read(zip, pptCommentFiles[pi]);
      var slideNo = (pptCommentFiles[pi].match(/comment(\d+)\.xml$/i) || [])[1] || '';
      elementBlocks(px, 'cm').forEach(function (block) {
        var open = block.slice(0, block.indexOf('>') + 1);
        push('Bình luận slide', pptAuthors[xmlAttr(open, 'authorId')] || '', xmlAttr(open, 'dt'), 'Slide ' + slideNo, joinTagText(block, 't'));
      });
    }
    return { items: items, total: items.length };
  }

  var api = { inspectSanitizeTargets: inspectSanitizeTargets, sanitizeOffice: sanitizeOffice, extractSpeakerNotes: extractSpeakerNotes, scanPii: scanPii, redactPii: redactPii, addWordWatermark: addWordWatermark, inspectPptxCleanup: inspectPptxCleanup, cleanPptxSlides: cleanPptxSlides, extractCommentsTrack: extractCommentsTrack };
  root.OfficeSanitize = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
}(typeof self !== 'undefined' ? self : globalThis));
