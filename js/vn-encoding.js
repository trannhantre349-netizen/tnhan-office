/* Bộ chuyển bảng mã VNI-Windows và TCVN3, tách biệt với giao diện. */
(function (root) {
  'use strict';

  function pairs(keys, values) {
    var map = Object.create(null), source = keys.split('|'), target = values.split('|');
    source.forEach(function (key, i) { if (key && target[i]) map[key] = target[i]; });
    return map;
  }
  var vniExact = pairs(
    'AØ|AÙ|AÂ|AÕ|EØ|EÙ|EÂ|Ì|Í|OØ|OÙ|OÂ|OÕ|UØ|UÙ|YÙ|aø|aù|aâ|aõ|eø|eù|eâ|ì|í|oø|où|oâ|oõ|uø|uù|yù|AÊ|aê|Ñ|ñ|Ó|ó|UÕ|uõ|Ô|ô|Ö|ö|AÏ|aï|AÛ|aû|AÁ|aá|AÀ|aà|AÅ|aå|AÃ|aã|AÄ|aä|AÉ|aé|AÈ|aè|AÚ|aú|AÜ|aü|AË|aë|EÏ|eï|EÛ|eû|EÕ|eõ|EÁ|eá|EÀ|eà|EÅ|eå|EÃ|eã|EÄ|eä|Æ|æ|Ò|ò|OÏ|oï|OÛ|oû|OÁ|oá|OÀ|oà|OÅ|oå|OÃ|oã|OÄ|oä|ÔÙ|ôù|ÔØ|ôø|ÔÛ|ôû|ÔÕ|ôõ|ÔÏ|ôï|UÏ|uï|UÛ|uû|ÖÙ|öù|ÖØ|öø|ÖÛ|öû|ÖÕ|öõ|ÖÏ|öï|YØ|yø|Î|î|YÛ|yû|YÕ|yõ',
    'À|Á|Â|Ã|È|É|Ê|Ì|Í|Ò|Ó|Ô|Õ|Ù|Ú|Ý|à|á|â|ã|è|é|ê|ì|í|ò|ó|ô|õ|ù|ú|ý|Ă|ă|Đ|đ|Ĩ|ĩ|Ũ|ũ|Ơ|ơ|Ư|ư|Ạ|ạ|Ả|ả|Ấ|ấ|Ầ|ầ|Ẩ|ẩ|Ẫ|ẫ|Ậ|ậ|Ắ|ắ|Ằ|ằ|Ẳ|ẳ|Ẵ|ẵ|Ặ|ặ|Ẹ|ẹ|Ẻ|ẻ|Ẽ|ẽ|Ế|ế|Ề|ề|Ể|ể|Ễ|ễ|Ệ|ệ|Ỉ|ỉ|Ị|ị|Ọ|ọ|Ỏ|ỏ|Ố|ố|Ồ|ồ|Ổ|ổ|Ỗ|ỗ|Ộ|ộ|Ớ|ớ|Ờ|ờ|Ở|ở|Ỡ|ỡ|Ợ|ợ|Ụ|ụ|Ủ|ủ|Ứ|ứ|Ừ|ừ|Ử|ử|Ữ|ữ|Ự|ự|Ỳ|ỳ|Ỵ|ỵ|Ỷ|ỷ|Ỹ|ỹ'
  );

  var tcvnExact = pairs(
    'Aµ|A¸|¢|A·|EÌ|EÐ|£|I×|IÝ|Oß|Oã|¤|Oâ|Uï|Uó|Yý|µ|¸|©|·|Ì|Ð|ª|×|Ý|ß|ã|«|â|ï|ó|ý|¡|¨|§|®|IÜ|Ü|Uò|ò|¥|¬|¦|­|A¹|¹|A¶|¶|¢Ê|Ê|¢Ç|Ç|¢È|È|¢É|É|¢Ë|Ë|¡¾|¾|¡»|»|¡¼|¼|¡½|½|¡Æ|Æ|EÑ|Ñ|EÎ|Î|EÏ|Ï|£Õ|Õ|£Ò|Ò|£Ó|Ó|£Ô|Ô|£Ö|Ö|IØ|Ø|IÞ|Þ|Oä|ä|Oá|á|¤è|è|¤å|å|¤æ|æ|¤ç|ç|¤é|é|¥í|í|¥ê|ê|¥ë|ë|¥ì|ì|¥î|î|Uô|ô|Uñ|ñ|¦ø|ø|¦õ|õ|¦ö|ö|¦÷|÷|¦ù|ù|Yú|ú|Yþ|þ|Yû|û|Yü|ü',
    'À|Á|Â|Ã|È|É|Ê|Ì|Í|Ò|Ó|Ô|Õ|Ù|Ú|Ý|à|á|â|ã|è|é|ê|ì|í|ò|ó|ô|õ|ù|ú|ý|Ă|ă|Đ|đ|Ĩ|ĩ|Ũ|ũ|Ơ|ơ|Ư|ư|Ạ|ạ|Ả|ả|Ấ|ấ|Ầ|ầ|Ẩ|ẩ|Ẫ|ẫ|Ậ|ậ|Ắ|ắ|Ằ|ằ|Ẳ|ẳ|Ẵ|ẵ|Ặ|ặ|Ẹ|ẹ|Ẻ|ẻ|Ẽ|ẽ|Ế|ế|Ề|ề|Ể|ể|Ễ|ễ|Ệ|ệ|Ỉ|ỉ|Ị|ị|Ọ|ọ|Ỏ|ỏ|Ố|ố|Ồ|ồ|Ổ|ổ|Ỗ|ỗ|Ộ|ộ|Ớ|ớ|Ờ|ờ|Ở|ở|Ỡ|ỡ|Ợ|ợ|Ụ|ụ|Ủ|ủ|Ứ|ứ|Ừ|ừ|Ử|ử|Ữ|ữ|Ự|ự|Ỳ|ỳ|Ỵ|ỵ|Ỷ|ỷ|Ỹ|ỹ'
  );
  var vniKeys = Object.keys(vniExact).sort(function (a, b) { return b.length - a.length; });
  var tcvnKeys = Object.keys(tcvnExact).sort(function (a, b) { return b.length - a.length; });
  function convertVni(text) {
    var input = String(text), out = '';
    // Match longest pairs first so shaped vowels and tone bytes are not split.
    for (var i = 0; i < input.length;) {
      var matched = false;
      for (var k = 0; k < vniKeys.length; k++) {
        var key = vniKeys[k];
        if (input.slice(i, i + key.length) === key) { out += vniExact[key]; i += key.length; matched = true; break; }
      }
      if (matched) continue;
      out += input.charAt(i++);
    }
    return out.normalize('NFC');
  }
  function convertTcvn(text, upper) {
    var map = tcvnExact, keys = tcvnKeys;
    var input = String(text), out = '';
    for (var i = 0; i < input.length;) {
      var found = false;
      for (var k = 0; k < keys.length; k++) if (input.slice(i, i + keys[k].length) === keys[k]) { out += map[keys[k]]; i += keys[k].length; found = true; break; }
      if (!found) { var ch = input.charAt(i++); out += map[ch] || ch; }
    }
    return (upper ? out.toLocaleUpperCase('vi-VN') : out).normalize('NFC');
  }
  function kind(font) { return /^\s*VNI-/i.test(font) ? 'vni' : /^\s*\.Vn/i.test(font) ? 'tcvn' : ''; }
  function decodeEntities(text) {
    return text.replace(/&(?:lt|gt|amp|quot|apos);/g, function (entity) { return ({ '&lt;':'<', '&gt;':'>', '&amp;':'&', '&quot;':'"', '&apos;':"'" })[entity]; });
  }
  function escapeXml(text) { return String(text).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;'); }
  function detectRawFonts(buffer) {
    var bytes = new Uint8Array(buffer), text = new TextDecoder('latin1').decode(bytes), counts = Object.create(null);
    var re = /(?:VNI-[A-Za-z0-9 _-]+|\.Vn[A-Za-z0-9 _-]+)/g, match;
    while ((match = re.exec(text))) counts[match[0]] = (counts[match[0]] || 0) + 1;
    var fonts = Object.keys(counts).map(function (font) { return { font: font, kind: kind(font), count: counts[font], uppercase: /^\.Vn.*H$/i.test(font) }; });
    return { fonts: fonts, mode: fonts.length > 1 && fonts.some(function (f) { return f.kind !== fonts[0].kind; }) ? 'mixed' : fonts.length ? fonts[0].kind : 'none' };
  }
  async function detectLegacyFonts(buffer) {
    if (!root.JSZip) return detectRawFonts(buffer);
    var zip = await root.JSZip.loadAsync(buffer), counts = Object.create(null), names = Object.keys(zip.files);
    for (var i = 0; i < names.length; i++) {
      if (!/\.xml$/i.test(names[i]) || zip.files[names[i]].dir) continue;
      var xml = await zip.files[names[i]].async('string'), re = /(?:VNI-[A-Za-z0-9 _-]+|\.Vn[A-Za-z0-9 _-]+)/g, match;
      while ((match = re.exec(xml))) counts[match[0]] = (counts[match[0]] || 0) + 1;
    }
    var fonts = Object.keys(counts).map(function (font) { return { font: font, kind: kind(font), count: counts[font], uppercase: /^\.Vn.*H$/i.test(font) }; });
    return { fonts: fonts, mode: fonts.length > 1 && fonts.some(function (f) { return f.kind !== fonts[0].kind; }) ? 'mixed' : fonts.length ? fonts[0].kind : 'none' };
  }
  function convertText(text, source, uppercase) { return source === 'tcvn' ? convertTcvn(text, !!uppercase) : convertVni(text); }
  function xmlValid(xml) {
    if (typeof DOMParser === 'undefined') return true;
    var parsed = new DOMParser().parseFromString(xml, 'application/xml');
    return parsed.getElementsByTagName('parsererror').length === 0;
  }
  function decodeAllEntities(s) { return String(s).replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi,function(m,k){if(k.charAt(0)==='#'){var n=k.charAt(1).toLowerCase()==='x'?parseInt(k.slice(2),16):parseInt(k.slice(1),10);return Number.isFinite(n)?String.fromCodePoint(n):m;}return ({lt:'<',gt:'>',amp:'&',quot:'"',apos:"'"})[k.toLowerCase()]||m;}); }
  function normalizeUnicodeAndHidden(buffer, options) {
    options=options||{};var zip=new root.JSZip(),stats={normalized:0,nbsp:0,zeroWidth:0,changes:[]};
    return root.JSZip.loadAsync(buffer).then(async function(input){zip=input;var names=Object.keys(zip.files).filter(function(n){return /\.(?:xml|rels)$/i.test(n)&&!zip.files[n].dir;});
      for(var i=0;i<names.length;i++){var name=names[i],xml=await zip.file(name).async('string'),changed=false;
        xml=xml.replace(/<((?:w:|a:)?t)\b([^>]*)>([\s\S]*?)<\/\1\s*>/gi,function(all,tag,attrs,raw){var v=decodeAllEntities(raw),old=v,nfc=v.normalize('NFC');if(nfc!==v)stats.normalized++;v=nfc;v=v.replace(/\u00A0/g,function(){stats.nbsp++;return ' ';});v=v.replace(/[\u200B\u200C\uFEFF\u00AD]/g,function(){stats.zeroWidth++;return '';});if(options.removeJoiner)v=v.replace(/\u200D/g,function(){stats.zeroWidth++;return '';});if(v===old && !/&#(?:160|x0*a0|8203|x0*200b);/i.test(raw))return all;changed=true;var esc=escapeXml(v),a=attrs;if(/^\s/.test(v)||/\s$/.test(v)||/\s{2,}/.test(v)){if(!/\bxml:space\s*=/.test(a))a+=' xml:space="preserve"';}return '<'+tag+a+'>'+esc+'</'+tag+'>';});
        if(changed){if(!xmlValid(xml))throw new Error('XML sau chuẩn hóa không hợp lệ: '+name);zip.file(name,xml);stats.changes.push(name);}
      }return {blob:await zip.generateAsync({type:'blob'}),stats:stats};
    });
  }
  function scanOfficeFonts(buffer) {
    return root.JSZip.loadAsync(buffer).then(async function(zip){var found=Object.create(null),names=Object.keys(zip.files).filter(function(n){return /\.xml$/i.test(n)&&!zip.files[n].dir;});
      for(var i=0;i<names.length;i++){var n=names[i];if(!/^(xl\/styles\.xml|xl\/theme\/theme\d+\.xml|word\/(?:fontTable|styles|document|header\d*|footer\d*|footnotes|endnotes|theme\d*)\.xml|ppt\/(?:slides\/slide\d+|slideMasters\/.*|slideLayouts\/.*|theme\/theme\d+)\.xml)$/i.test(n))continue;var xml=await zip.file(n).async('string'),re=/\bw:(?:ascii|hAnsi|cs|eastAsia)\s*=\s*(["'])(.*?)\1|typeface\s*=\s*(["'])(.*?)\3/gi,m;while((m=re.exec(xml))){var f=decodeAllEntities(m[2]||m[4]);if(f)found[f]=(found[f]||0)+1;}xml.replace(/<font\b[^>]*>[\s\S]*?<\/font>/gi,function(block){block.replace(/<name\b[^>]*\bval\s*=\s*(["'])(.*?)\1/gi,function(_,q,f){f=decodeAllEntities(f);if(f)found[f]=(found[f]||0)+1;return _;});return block;});}
      return Object.keys(found).sort().map(function(font){return {font:font,count:found[font]};});});
  }
  function replaceOfficeFonts(buffer, selected, target, overrideTheme) {
    var chosen=Object.create(null);(selected||[]).forEach(function(f){chosen[f]=true;});var safe=escapeXml(target||'Arial');
    return root.JSZip.loadAsync(buffer).then(async function(zip){var names=Object.keys(zip.files).filter(function(n){return /\.xml$/i.test(n)&&!zip.files[n].dir;});
      for(var i=0;i<names.length;i++){var n=names[i];if(!/^(xl\/styles\.xml|xl\/theme\/theme\d+\.xml|word\/(?:fontTable|styles|document|header\d*|footer\d*|footnotes|endnotes|theme\d*)\.xml|ppt\/(?:slides\/slide\d+|slideMasters\/.*|slideLayouts\/.*|theme\/theme\d+)\.xml)$/i.test(n))continue;var xml=await zip.file(n).async('string'),changed=false;
        xml=xml.replace(/<font\b[^>]*>[\s\S]*?<\/font>/gi,function(fontBlock){return fontBlock.replace(/<name\b([^>]*)\bval\s*=\s*(["'])(.*?)\2([^>]*)\s*\/?\s*>/i,function(tag,before,q,f,after){if(!chosen[decodeAllEntities(f)])return tag;changed=true;return '<name'+before+'val='+q+safe+q+after+(/\/\s*>$/.test(tag)?'/>':'>');});});
        xml=xml.replace(/<(?:w:rFonts|a:latin|a:ea|a:cs)\b[^>]*>/gi,function(tag){var re=/\b(w:(?:ascii|hAnsi|cs|eastAsia)|typeface)\s*=\s*(["'])(.*?)\2/gi,m,attrs=[];while((m=re.exec(tag)))attrs.push({key:m[1],value:m[3]});var hit=attrs.some(function(a){return chosen[decodeAllEntities(a.value)];});if(!hit)return tag;changed=true;tag=tag.replace(/\b(w:(?:ascii|hAnsi|cs|eastAsia)|typeface)\s*=\s*(["'])(.*?)\2/gi,function(a,k,q,v){return chosen[decodeAllEntities(v)]?k+'='+q+safe+q:a;});if(overrideTheme)tag=tag.replace(/\s+w:(?:ascii|hAnsi|cs|eastAsia)Theme\s*=\s*(["']).*?\1/gi,'');return tag;});
        if(changed){if(!xmlValid(xml))throw new Error('XML sau đổi font không hợp lệ: '+n);zip.file(n,xml);}}
      return {blob:await zip.generateAsync({type:'blob'}),selected:selected.length,target:target};});
  }
  function transformXml(xml, path, options) {
    var changed = false, preview = [], target = options.target || 'Times New Roman';
    function textNode(value, source, upper) {
      var decoded = decodeEntities(value), converted = convertText(decoded, source, upper);
      if (converted !== decoded) { changed = true; if (preview.length < 5) preview.push({ before: decoded, after: converted }); }
      return escapeXml(converted);
    }
    if (/^word\/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/i.test(path)) {
      var defaultFont = options.wordDefault || '';
      xml = xml.replace(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g, function (run) {
        var styleId = (run.match(/<w:rStyle\b[^>]*w:val="([^"]+)"/) || [,''])[1];
        var font = (run.match(/<w:rFonts\b[^>]*w:ascii="([^"]+)"/) || [])[1] || (options.wordStyles && options.wordStyles[styleId]) || defaultFont, source = kind(font);
        if (!source && !options.force) return run;
        source = source || options.source;
        run = run.replace(/(<w:t\b[^>]*>)([\s\S]*?)(<\/w:t>)/g, function (_, a, t, z) { return a + textNode(t, source, /\.Vn.*H$/i.test(font)) + z; });
        if (kind(font)) run = run.replace(/(<w:rFonts\b[^>]*\bw:ascii=")[^"]*(")/g, '$1' + target + '$2').replace(/(\bw:hAnsi=")[^"]*(")/g, '$1' + target + '$2');
        return run;
      });
    } else if (/^ppt\/slides\/slide\d+\.xml$/i.test(path)) {
      xml = xml.replace(/<a:r\b[^>]*>[\s\S]*?<\/a:r>/g, function (run) {
        var font = (run.match(/<a:latin\b[^>]*typeface="([^"]*)"/) || [])[1] || '', source = kind(font);
        if (!source && !options.force) return run;
        source = source || options.source;
        run = run.replace(/(<a:t\b[^>]*>)([\s\S]*?)(<\/a:t>)/g, function (_, a, t, z) { return a + textNode(t, source, false) + z; });
        if (kind(font)) run = run.replace(/(<a:latin\b[^>]*typeface=")[^"]*(")/g, '$1' + target + '$2');
        return run;
      });
    }
    return { xml: xml, changed: changed, preview: preview };
  }
  async function convertOfficeBuffer(buffer, options) {
    if (!root.JSZip) throw new Error('Thiếu thư viện đọc tài liệu Office.');
    var zip = await root.JSZip.loadAsync(buffer), changes = [], previews = [];
    var names = Object.keys(zip.files).filter(function (name) { return /\.xml$/i.test(name) && !zip.files[name].dir; });
    var wordOptions = Object.assign({}, options, { wordStyles: Object.create(null), wordDefault: '' });
    var wordStyles = zip.file('word/styles.xml');
    if (wordStyles) {
      var styleText = await wordStyles.async('string');
      var defaults = (styleText.match(/<w:docDefaults\b[^>]*>[\s\S]*?<w:rPrDefault\b[^>]*>[\s\S]*?<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/) || [''])[0];
      wordOptions.wordDefault = (defaults.match(/<w:rFonts\b[^>]*w:ascii="([^"]+)"/) || [,''])[1];
      var styleDefs = Object.create(null);
      styleText.replace(/<w:style\b([^>]*)>[\s\S]*?<\/w:style>/g, function (_, attrs, body) {
        var id = (attrs.match(/w:styleId="([^"]+)"/) || [,''])[1], font = (body.match(/<w:rFonts\b[^>]*w:ascii="([^"]+)"/) || [,''])[1];
        var based = (body.match(/<w:basedOn\b[^>]*w:val="([^"]+)"/) || [,''])[1];
        if (id) styleDefs[id] = { font: font, based: based };
        return _;
      });
      function resolveStyleFont(id, seen) {
        if (!id || seen[id]) return wordOptions.wordDefault;
        seen[id] = true;
        var def = styleDefs[id];
        if (!def) return wordOptions.wordDefault;
        return def.font || resolveStyleFont(def.based, seen);
      }
      Object.keys(styleDefs).forEach(function (id) {
        wordOptions.wordStyles[id] = resolveStyleFont(id, Object.create(null));
      });
    }
    var styleMap = Object.create(null), fontXml = zip.file('xl/styles.xml');
    if (fontXml) {
      var stylesText = await fontXml.async('string'), fontsPart = (stylesText.match(/<fonts\b[^>]*>([\s\S]*?)<\/fonts>/) || [,''])[1];
      var fonts = fontsPart.match(/<font\b[^>]*>[\s\S]*?<\/font>/g) || [];
      var xfsPart = (stylesText.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/) || [,''])[1];
      var xfs = xfsPart.match(/<xf\b[^>]*\/?\s*>/g) || [];
      xfs.forEach(function (xf, id) { var fi = Number((xf.match(/\bfontId="(\d+)"/) || [,'-1'])[1]); if (fonts[fi]) { var fm = fonts[fi].match(/<name\b[^>]*val="([^"]+)"/); if (fm && kind(fm[1])) styleMap[id] = { source: kind(fm[1]), upper: /^\.Vn.*H$/i.test(fm[1]) }; } });
    }
    var sharedUses = Object.create(null), conflicts = 0, sheetXmls = names.filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); });
    for (var si = 0; si < sheetXmls.length; si++) {
      var sx = await zip.file(sheetXmls[si]).async('string');
      sx.replace(/<c\b([^>]*)>([\s\S]*?)<\/c>/g, function (_, attrs, body) {
        var styleId = (attrs.match(/\bs="(\d+)"/) || [,'0'])[1], shared = /\bt="s"/.test(attrs), idx = Number((body.match(/<v>(\d+)<\/v>/) || [,'-1'])[1]);
        if (shared && idx >= 0) { (sharedUses[idx] || (sharedUses[idx] = [])).push(styleMap[styleId] || null); }
        return _;
      });
    }
    for (var i = 0; i < names.length; i++) {
      var name = names[i], entry = zip.files[name];
      if (!/^(?:word\/(?:document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml|ppt\/slides\/slide\d+\.xml|xl\/(?:sharedStrings|worksheets\/sheet\d+)\.xml)$/i.test(name)) continue;
      var sourceXml = await entry.async('string'), result = transformXml(sourceXml, name, /^word\//.test(name) ? wordOptions : options);
      if (/^xl\/sharedStrings\.xml$/.test(name)) {
        var idxSi = 0;
        result.xml = result.xml.replace(/<si\b[^>]*>[\s\S]*?<\/si>/g, function (siXml) {
          var uses = sharedUses[idxSi++] || [], modes = uses.filter(Boolean), ambiguous = uses.length && modes.length !== uses.length;
          if (!options.force && ambiguous) { conflicts++; return siXml; }
          if (!options.force && !modes.length) return siXml;
          var source = options.force ? options.source : modes[0].source;
          if (!options.force && modes.some(function (x) { return x.source !== source; })) return siXml;
          return siXml.replace(/(<t\b[^>]*>)([\s\S]*?)(<\/t>)/g, function (_, a, t, z) {
            var decoded = decodeEntities(t), converted = convertText(decoded, source, modes[0] && modes[0].upper);
            if (converted !== decoded) { result.changed = true; if (result.preview.length < 5) result.preview.push({ before: decoded, after: converted }); }
            return a + escapeXml(converted) + z;
          });
        });
      } else if (/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) {
        result.xml = result.xml.replace(/<c\b([^>]*)>[\s\S]*?<\/c>/g, function (cellXml) {
          var attrs = (cellXml.match(/^<c\b([^>]*)>/) || [,''])[1], styleId = (attrs.match(/\bs="(\d+)"/) || [,'0'])[1], info = styleMap[styleId];
          if (!options.force && !info) return cellXml;
          var source = options.force ? options.source : info.source;
          return cellXml.replace(/(<is\b[^>]*>[\s\S]*?<t\b[^>]*>)([\s\S]*?)(<\/t>[\s\S]*?<\/is>)/g, function (_, a, t, z) {
            var decoded = decodeEntities(t), converted = convertText(decoded, source, info && info.upper);
            if (converted !== decoded) { result.changed = true; if (result.preview.length < 5) result.preview.push({ before: decoded, after: converted }); }
            return a + escapeXml(converted) + z;
          });
        });
      }
      if (result.changed) {
        if (!xmlValid(result.xml)) throw new Error('XML sau chuyển mã không hợp lệ: ' + name);
        zip.file(name, result.xml); changes.push(name); previews = previews.concat(result.preview).slice(0, 5);
      }
    }
    return { blob: await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument' }), changes: changes, previews: previews, conflicts: conflicts };
  }
  root.VnEncoding = { detectLegacyFonts: detectLegacyFonts, convertText: convertText, transformXml: transformXml, convertOfficeBuffer: convertOfficeBuffer, normalizeUnicodeAndHidden:normalizeUnicodeAndHidden, scanOfficeFonts:scanOfficeFonts, replaceOfficeFonts:replaceOfficeFonts };
})(typeof window !== 'undefined' ? window : globalThis);
