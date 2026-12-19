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

  async function inspectSanitizeTargets(arrayBuffer) {
    var zip = await getZip(arrayBuffer), fileNames = names(zip);
    var result = { macros: [], activeX: [], ctrlProps: [], externalLinks: 0, externalTargets: [], digitalSignature: false, watermarks: [], connections: 0, queryTables: 0, markAsFinal: false, insertions: 0, deletions: 0, trackRevisions: 0, comments: 0, embeddedFonts: 0, embeddedFontBytes: 0, notesSlides: 0, notesWithText: 0 };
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

  var api = { inspectSanitizeTargets: inspectSanitizeTargets, sanitizeOffice: sanitizeOffice, extractSpeakerNotes: extractSpeakerNotes };
  root.OfficeSanitize = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
}(typeof self !== 'undefined' ? self : globalThis));
