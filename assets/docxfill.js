/* docxfill.js – fills the department's Word templates in the browser.
   Development and Quality Unit, College of Architecture and Planning.
   Nothing entered by the instructor leaves the browser. Needs JSZip. */
(function (global) {
  'use strict';
  var W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  var NS = {
    w: W,
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture'
  };
  var STAMP = 'DQU-GEN-v1';

  function parse(str) {
    var d = new DOMParser().parseFromString(str, 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new Error('XML could not be read');
    return d;
  }
  function serialize(doc) { return new XMLSerializer().serializeToString(doc); }
  function els(root, local) { return Array.prototype.slice.call(root.getElementsByTagNameNS(W, local)); }
  function text(el) { return els(el, 't').map(function (t) { return t.textContent; }).join(''); }
  function closest(el, local) { while (el && !(el.namespaceURI === W && el.localName === local)) el = el.parentNode; return el; }
  function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

  /* the w:t that holds a token, or null */
  function tokenT(root, token) {
    var ts = els(root, 't');
    for (var i = 0; i < ts.length; i++) if (ts[i].textContent.indexOf(token) >= 0) return ts[i];
    return null;
  }
  function setToken(root, token, value) {
    var t = tokenT(root, token);
    if (!t) return false;
    t.textContent = t.textContent.split(token).join(value == null ? '' : String(value));
    t.setAttribute('xml:space', 'preserve');
    return true;
  }
  /* replace the paragraph that holds a token by a list of nodes */
  function replacePar(root, token, nodes) {
    var t = tokenT(root, token); if (!t) throw new Error('Template token missing: ' + token);
    var p = closest(t, 'p'), parent = p.parentNode;
    nodes.forEach(function (n) { parent.insertBefore(n, p); });
    parent.removeChild(p);
  }
  /* clone the token paragraph once per line of text */
  function textParagraphs(root, token, value) {
    var t = tokenT(root, token); if (!t) throw new Error('Template token missing: ' + token);
    var model = closest(t, 'p');
    var lines = String(value || '').replace(/\r/g, '').split('\n').map(function (s) { return s.trim(); }).filter(Boolean);
    return lines.map(function (line) {
      var p = model.cloneNode(true);
      var tt = tokenT(p, token); tt.textContent = line; tt.setAttribute('xml:space', 'preserve');
      return p;
    });
  }
  /* clone the table row that holds a token for each item; fill(row, item, i) */
  function cloneRows(root, token, items, fill) {
    var t = tokenT(root, token); if (!t) throw new Error('Template token missing: ' + token);
    var tr = closest(t, 'tr'), parent = tr.parentNode;
    items.forEach(function (it, i) { var r = tr.cloneNode(true); fill(r, it, i); parent.insertBefore(r, tr); });
    parent.removeChild(tr);
  }

  /* ---------- images ---------- */
  function Package(zip) { this.zip = zip; this.n = 0; this.rels = null; this.ct = null; }
  Package.prototype.open = function () {
    var self = this;
    return Promise.all([
      this.zip.file('word/_rels/document.xml.rels').async('string'),
      this.zip.file('[Content_Types].xml').async('string')
    ]).then(function (r) { self.rels = parse(r[0]); self.ct = parse(r[1]); });
  };
  /* bytes: Uint8Array (jpeg or png); w,h in pixels; maxWidthEmu = text width */
  Package.prototype.imageParagraph = function (doc, modelPar, bytes, ext, w, h, maxWidthEmu, maxHeightEmu) {
    this.n++;
    var id = 'rIdDqu' + this.n, name = 'dqu_image' + this.n + '.' + ext;
    this.zip.file('word/media/' + name, bytes);
    /* which box of the page each picture came from (9 Dec 2026), saved with the entries so a file loaded again gets its pictures back */
    if (this.slot) { this.slots = this.slots || []; this.slots.push({ f: name, k: this.slot, w: w, h: h, n: this.slotName || '', c: this.slotCap || '' }); }
    var rel = this.rels.createElementNS('http://schemas.openxmlformats.org/package/2006/relationships', 'Relationship');
    rel.setAttribute('Id', id);
    rel.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');
    rel.setAttribute('Target', 'media/' + name);
    this.rels.documentElement.appendChild(rel);
    var exts = Array.prototype.map.call(this.ct.documentElement.childNodes, function (n) { return n.getAttribute && n.getAttribute('Extension'); });
    if (exts.indexOf(ext) < 0) {
      var d = this.ct.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Default');
      d.setAttribute('Extension', ext); d.setAttribute('ContentType', ext === 'png' ? 'image/png' : 'image/jpeg');
      this.ct.documentElement.insertBefore(d, this.ct.documentElement.firstChild);
    }
    var cx = maxWidthEmu, cy = Math.round(maxWidthEmu * h / w);
    if (maxHeightEmu && cy > maxHeightEmu) { cy = maxHeightEmu; cx = Math.round(maxHeightEmu * w / h); }
    var pid = 9000 + this.n;
    var xml =
      '<w:r xmlns:w="' + NS.w + '" xmlns:r="' + NS.r + '" xmlns:wp="' + NS.wp + '" xmlns:a="' + NS.a + '" xmlns:pic="' + NS.pic + '">' +
      '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:docPr id="' + pid + '" name="Picture ' + pid + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>' +
      '<pic:nvPicPr><pic:cNvPr id="' + pid + '" name="' + name + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + id + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
    var run = doc.importNode(parse(xml).documentElement, true);
    var p = modelPar.cloneNode(false);
    var ppr = els(modelPar, 'pPr')[0];
    if (ppr) {
      ppr = ppr.cloneNode(true);
      var jc = els(ppr, 'jc')[0];
      if (!jc) { jc = doc.createElementNS(W, 'w:jc'); ppr.appendChild(jc); }
      jc.setAttributeNS(W, 'w:val', 'center');
      var sp = doc.createElementNS(W, 'w:spacing'); sp.setAttributeNS(W, 'w:before', '120'); sp.setAttributeNS(W, 'w:after', '120');
      var old = els(ppr, 'spacing')[0]; if (old) ppr.removeChild(old);
      ppr.insertBefore(sp, ppr.firstChild);
      p.appendChild(ppr);
    }
    p.appendChild(run);
    return p;
  };
  Package.prototype.close = function () {
    this.zip.file('word/_rels/document.xml.rels', serialize(this.rels));
    this.zip.file('[Content_Types].xml', serialize(this.ct));
  };

  /* ---------- small table builder (matrix) ---------- */
  function table(doc, widthsDxa, rows, opts) {
    opts = opts || {};
    var total = widthsDxa.reduce(function (a, b) { return a + b; }, 0);
    var b = '<w:top w:val="single" w:sz="4" w:color="BFC8D6"/><w:left w:val="single" w:sz="4" w:color="BFC8D6"/><w:bottom w:val="single" w:sz="4" w:color="BFC8D6"/><w:right w:val="single" w:sz="4" w:color="BFC8D6"/><w:insideH w:val="single" w:sz="4" w:color="BFC8D6"/><w:insideV w:val="single" w:sz="4" w:color="BFC8D6"/>';
    var x = '<w:tbl xmlns:w="' + W + '"><w:tblPr><w:bidiVisual w:val="0"/><w:tblW w:w="' + total + '" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>' + b + '</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="60" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>';
    widthsDxa.forEach(function (wd) { x += '<w:gridCol w:w="' + wd + '"/>'; });
    x += '</w:tblGrid>';
    rows.forEach(function (row, ri) {
      var head = ri === 0;
      x += '<w:tr>' + (head ? '<w:trPr><w:tblHeader/></w:trPr>' : '');
      row.forEach(function (cell, ci) {
        var fill = head ? '233A5E' : ((opts.tintCols || [0]).indexOf(ci) >= 0 ? 'E9EEF5' : (ri % 2 ? 'FFFFFF' : 'F7F9FC'));
        var color = head ? 'FFFFFF' : (cell === '✓' ? '0E7C7B' : '2B2B2B');
        var bold = head || (opts.boldCols || [0]).indexOf(ci) >= 0 || cell === '✓';
        x += '<w:tc><w:tcPr><w:tcW w:w="' + widthsDxa[ci] + '" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="' + fill + '"/><w:vAlign w:val="center"/></w:tcPr>' +
          '<w:p><w:pPr><w:bidi w:val="0"/><w:spacing w:before="0" w:after="0"/><w:jc w:val="' + ((opts.leftCols || []).indexOf(ci) >= 0 && !head ? 'left' : 'center') + '"/></w:pPr>' +
          (cell === '✓'
            ? '<w:r><w:rPr><w:b/><w:color w:val="' + color + '"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:sym w:font="Wingdings 2" w:char="F050"/></w:r>' /* a check mark every Word shows (Arial has no ✓) */
            : '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>' + (bold ? '<w:b/>' : '') + '<w:color w:val="' + color + '"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">' + esc(cell) + '</w:t></w:r>') + '</w:p></w:tc>';
      });
      x += '</w:tr>';
    });
    x += '</w:tbl>';
    return doc.importNode(parse(x).documentElement, true);
  }

  /* ---------- light-grey note box (one-cell table) ---------- */
  function noteBox(doc, txt, widthDxa) {
    widthDxa = widthDxa || 9800;
    var x = '<w:tbl xmlns:w="' + W + '"><w:tblPr><w:bidiVisual w:val="0"/><w:tblW w:w="' + widthDxa + '" w:type="dxa"/><w:jc w:val="center"/>' +
      '<w:tblBorders><w:top w:val="single" w:sz="4" w:color="BFC8D6"/><w:left w:val="single" w:sz="4" w:color="BFC8D6"/><w:bottom w:val="single" w:sz="4" w:color="BFC8D6"/><w:right w:val="single" w:sz="4" w:color="BFC8D6"/></w:tblBorders>' +
      '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="120" w:type="dxa"/><w:left w:w="160" w:type="dxa"/><w:bottom w:w="120" w:type="dxa"/><w:right w:w="160" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="' + widthDxa + '"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="700"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="' + widthDxa + '" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/><w:vAlign w:val="center"/></w:tcPr>' +
      '<w:p><w:pPr><w:bidi w:val="0"/><w:spacing w:before="0" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:i/><w:color w:val="4A5568"/><w:sz w:val="19"/><w:szCs w:val="19"/></w:rPr><w:t xml:space="preserve">' + esc(txt) + '</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
    return doc.importNode(parse(x).documentElement, true);
  }
  /* set the cell fill of every cell in a row */
  function rowFill(row, fill, shade) {
    els(row, 'shd').forEach(function (s) { s.setAttributeNS(W, 'w:fill', fill); if (shade) s.setAttributeNS(W, 'w:themeFillShade', shade); else s.removeAttributeNS(W, 'themeFillShade'); });
  }

  /* ---------- properties (hidden stamp) ---------- */
  function coreXml(title, subject, keywords, author) {
    var now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(title) + '</dc:title><dc:subject>' + esc(subject) + '</dc:subject><dc:creator>' + esc(author) + '</dc:creator>' +
      '<cp:keywords>' + esc(keywords) + '</cp:keywords><dc:description>Generated by the Development and Quality Unit generators, College of Architecture and Planning, Qassim University.</dc:description>' +
      '<cp:lastModifiedBy>' + esc(author) + '</cp:lastModifiedBy><cp:revision>1</cp:revision>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>';
  }

  /* ---------- read-only lock (Word "Restrict Editing", set by the Development and Quality Unit) ----------
     The element below was produced by Microsoft Word itself (Tools > Protect Document > Read only + password);
     only Word's salted hash is stored here, never the password. */
  var LOCK = '<w:documentProtection w:edit="readOnly" w:enforcement="1" w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="14" w:cryptSpinCount="100000" w:hash="Qpxs5agL/LLshEiqPUVr1u8L+nhvRxK2mpNI/0w4Avf4quisW/dXVMuoYRBZH+l9QqH3v3l+NL0N8M0zGRGe0A==" w:salt="28WQyi6GX6Xz6bocDjW3Wg=="/>';
  // settings.xml children that must come after w:documentProtection (ECMA-376 CT_Settings order)
  var AFTER_LOCK = ['autoFormatOverride', 'styleLockTheme', 'styleLockQFSet', 'defaultTabStop', 'autoHyphenation', 'characterSpacingControl', 'compat', 'rsids'];
  /* ---------- schema order: Word refuses a file whose properties are out of order ("unreadable content") ---------- */
  var ORDER = {
    pPr: ['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens','kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN','bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange'],
    rPr: ['ins','del','moveFrom','moveTo','rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath','rPrChange'],
    tcPr: ['cnfStyle','tcW','gridSpan','hMerge','vMerge','tcBorders','shd','noWrap','tcMar','textDirection','tcFitText','vAlign','hideMark','headers','cellIns','cellDel','cellMerge','tcPrChange'],
    tblPr: ['tblStyle','tblpPr','tblOverlap','bidiVisual','tblStyleRowBandSize','tblStyleColBandSize','tblW','jc','tblCellSpacing','tblInd','tblBorders','shd','tblLayout','tblCellMar','tblLook','tblCaption','tblDescription','tblPrChange'],
    tblBorders: ['top','left','start','bottom','right','end','insideH','insideV'],
    tcBorders: ['top','left','start','bottom','right','end','insideH','insideV','tl2br','tr2bl'],
    pBdr: ['top','left','bottom','right','between','bar'],
    tblCellMar: ['top','left','start','bottom','right','end'],
    tcMar: ['top','left','start','bottom','right','end'],
    sectPr: ['headerReference','footerReference','footnotePr','endnotePr','type','pgSz','pgMar','paperSrc','pgBorders','lnNumType','pgNumType','cols','formProt','vAlign','noEndnote','titlePg','textDirection','bidi','rtlGutter','docGrid','printerSettings','sectPrChange']
  };
  function reorder(el, order) {
    var kids = [].filter.call(el.childNodes, function (n) { return n.nodeType === 1; });
    var known = [], other = [], seen = {};
    kids.forEach(function (n) {
      var k = n.namespaceURI === W ? order.indexOf(n.localName) : -1;
      if (k < 0) { other.push(n); return; }
      if (seen[n.localName] && n.localName !== 'headerReference' && n.localName !== 'footerReference') { el.removeChild(n); return; } // a property given twice: keep the first
      seen[n.localName] = 1; known.push([k, n]);
    });
    known.sort(function (a, b) { return a[0] - b[0]; });
    known.forEach(function (x) { el.appendChild(x[1]); });
    other.forEach(function (n) { el.appendChild(n); }); // extensions (w14 …) stay after the standard properties
  }
  function normalizeXml(str) {
    var d = parse(str), changed = false;
    Object.keys(ORDER).forEach(function (t) { els(d, t).forEach(function (e) { reorder(e, ORDER[t]); changed = true; }); });
    return changed ? serialize(d) : str;
  }
  /* fills the contents of a generated file with real entries: every Heading 1 (and Heading 2 when maxLevel is 2) after the
     contents gets a bookmark and an entry with its PAGEREF, so Word only has to update the page numbers */
  function fillToc(doc, root, maxLevel, prefix) {
    var tocP = els(root, 'instrText').filter(function (t) { return /^\s*TOC\s/.test(t.textContent); }).map(function (t) { return closest(t, 'p'); })[0];
    if (!tocP) return 0;
    var sdt = closest(tocP, 'sdt'), after = false, heads = [];
    els(root, 'p').forEach(function (p) {
      if (sdt && !after) { if (sdt.compareDocumentPosition(p) & 4 && !sdt.contains(p)) after = true; else return; }
      var ps = els(p, 'pStyle')[0], v = ps ? (ps.getAttributeNS(W, 'val') || ps.getAttribute('w:val')) : '';
      var m = /^Heading([12])$/.exec(v || ''); if (!m || +m[1] > maxLevel) return;
      var tx = els(p, 't').map(function (t) { return t.textContent; }).join('').trim(); if (!tx) return;
      heads.push({ p: p, lv: +m[1], t: tx });
    });
    if (!heads.length) return 0;
    var R = '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:color w:val="1F2A3A"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:rtl w:val="0"/></w:rPr>';
    function fld(t) { return '<w:r>' + R + '<w:fldChar w:fldCharType="' + t + '"/></w:r>'; }
    heads.forEach(function (h, i) {
      var name = '_TocDQU' + (prefix || 'X') + (i + 1), bid = String(900 + i);
      var bs = doc.createElementNS(W, 'w:bookmarkStart'); bs.setAttributeNS(W, 'w:id', bid); bs.setAttributeNS(W, 'w:name', name);
      var be = doc.createElementNS(W, 'w:bookmarkEnd'); be.setAttributeNS(W, 'w:id', bid);
      var ppr = els(h.p, 'pPr')[0]; h.p.insertBefore(bs, ppr ? ppr.nextSibling : h.p.firstChild); h.p.appendChild(be);
      var x = '<w:p xmlns:w="' + W + '"><w:pPr><w:pStyle w:val="TOC' + h.lv + '"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9628"/></w:tabs><w:bidi w:val="0"/><w:spacing w:before="' + (h.lv === 1 ? 60 : 20) + '" w:after="' + (h.lv === 1 ? 60 : 20) + '"/></w:pPr>' +
        (i === 0 ? fld('begin') + '<w:r>' + R + '<w:instrText xml:space="preserve"> TOC \\o "1-' + maxLevel + '" \\h \\z \\u </w:instrText></w:r>' + fld('separate') : '') +
        '<w:hyperlink w:anchor="' + name + '" w:history="1"><w:r>' + R + '<w:t xml:space="preserve">' + esc(h.t) + '</w:t></w:r><w:r>' + R + '<w:tab/></w:r>' + fld('begin') + '<w:r>' + R + '<w:instrText xml:space="preserve"> PAGEREF ' + name + ' \\h </w:instrText></w:r>' + fld('separate') + '<w:r>' + R + '<w:t>3</w:t></w:r>' + fld('end') + '</w:hyperlink>' +
        (i === heads.length - 1 ? fld('end') : '') + '</w:p>';
      tocP.parentNode.insertBefore(doc.importNode(parse(x).documentElement, true), tocP);
    });
    tocP.parentNode.removeChild(tocP);
    return heads.length;
  }
  /* Size of a generated Word file (6 Dec 2026). The submission flow opens every file to read its stamp with the OneDrive
     action "Extract archive to folder", which takes at most 50 MB and 100 files inside (a Word file is a zip; every photo is one
     file inside). The upload questions of the Form are set to 100 MB, so the flow is the real limit. */
  var SIZE = { warnMB: 40, maxMB: 48, maxPhotos: 70 };
  function sizeCheck(label, bytes, photos) {
    var mb = bytes / 1048576, P = [], W = [];
    if (mb > SIZE.maxMB) P.push('The photos of ' + label + ' are ' + mb.toFixed(1) + ' MB; the file must stay under ' + SIZE.maxMB + ' MB so the submission system can check it. Remove some photos.');
    else if (mb > SIZE.warnMB) W.push('The photos of ' + label + ' are ' + mb.toFixed(1) + ' MB, close to the limit of ' + SIZE.maxMB + ' MB. Keep only the photos that are needed.');
    if (photos > SIZE.maxPhotos) P.push(label + ' has ' + photos + ' photos; at most ' + SIZE.maxPhotos + ' can go in one file so the submission system can check it. Remove some photos.');
    return { P: P, W: W };
  }
  /* Word is asked to update the fields (the contents page numbers) when a file with contents opens. */
  /* Files with a contents page (6 Dec 2026, second change): no document protection. Every part of the body except the
     contents is put in a locked content control (sdtContentLocked, frame hidden), and so are the headers and footers.
     The text cannot be changed or deleted, but it can be selected and copied, the cursor moves freely, and the
     contents (its own, unlocked control) can be updated – with no shading and no brackets. */
  var W15 = 'http://schemas.microsoft.com/office/word/2012/wordml', sdtN = 0;
  function rootW15(x) {
    var m = /<w:(document|hdr|ftr)\b[^>]*>/.exec(x); if (!m) return x;
    var t = m[0];
    if (t.indexOf('xmlns:w15=') < 0) t = t.replace(/>$/, ' xmlns:w15="' + W15 + '">');
    if (/mc:Ignorable="/.test(t) && !/mc:Ignorable="[^"]*\bw15\b/.test(t)) t = t.replace('mc:Ignorable="', 'mc:Ignorable="w15 ');
    return x.replace(m[0], t);
  }
  function lockedSdt(doc) {
    var sdt = doc.createElementNS(W, 'w:sdt'), pr = doc.createElementNS(W, 'w:sdtPr'), id = doc.createElementNS(W, 'w:id'), lk = doc.createElementNS(W, 'w:lock'), ap = doc.createElementNS(W15, 'w15:appearance');
    id.setAttributeNS(W, 'w:val', String(733000 + (++sdtN))); lk.setAttributeNS(W, 'w:val', 'sdtContentLocked'); ap.setAttributeNS(W15, 'w15:val', 'hidden');
    pr.appendChild(id); pr.appendChild(lk); pr.appendChild(ap); sdt.appendChild(pr);
    var c = doc.createElementNS(W, 'w:sdtContent'); sdt.appendChild(c); return { sdt: sdt, c: c };
  }
  function isToc(n) { return n.localName === 'sdt' && els(n, 'instrText').some(function (t) { return /^\s*TOC\s/.test(t.textContent); }); }
  function kidsOf(n) { return [].filter.call(n.childNodes, function (k) { return k.nodeType === 1; }); }
  /* wraps the children of a body, header or footer; returns true when the contents control was found */
  function lockChildren(doc, root) {
    var found = false, grp = [];
    function flush(before) {
      if (grp.some(function (k) { return /^(p|tbl|sdt)$/.test(k.localName); })) {
        var L = lockedSdt(doc); root.insertBefore(L.sdt, before || null);
        grp.forEach(function (k) { L.c.appendChild(k); });
      }
      grp = [];
    }
    kidsOf(root).forEach(function (k) {
      if (k.localName === 'sectPr') { flush(k); return; }
      if (isToc(k)) { found = true; flush(k); return; }
      var sect = k.localName === 'p' && kidsOf(k).some(function (q) { return q.localName === 'pPr' && kidsOf(q).some(function (z) { return z.localName === 'sectPr'; }); });
      if (sect) { // a paragraph that ends a section stays outside; its text goes in an inline locked control
        flush(k);
        var inner = kidsOf(k).filter(function (q) { return q.localName !== 'pPr'; });
        if (inner.some(function (q) { return /^(r|hyperlink|fldSimple|sdt|smartTag)$/.test(q.localName); })) { var L = lockedSdt(doc); k.appendChild(L.sdt); inner.forEach(function (q) { L.c.appendChild(q); }); }
        return;
      }
      grp.push(k);
    });
    flush(null);
    return found;
  }
  /* the contents entries always read left to right with Western digits, whatever the direction of the document */
  function tocLtr(doc) {
    kidsOf(els(doc, 'body')[0] || doc.documentElement).filter(isToc).forEach(function (sdt) {
      els(sdt, 'p').forEach(function (p) {
        var ppr = kidsOf(p).filter(function (q) { return q.localName === 'pPr'; })[0];
        if (!ppr) { ppr = doc.createElementNS(W, 'w:pPr'); p.insertBefore(ppr, p.firstChild); }
        var st = kidsOf(ppr).filter(function (q) { return q.localName === 'pStyle'; })[0];
        if (!st || !/^TOC\d/.test(st.getAttributeNS(W, 'val') || '')) return;
        var bd = kidsOf(ppr).filter(function (q) { return q.localName === 'bidi'; })[0];
        if (!bd) { bd = doc.createElementNS(W, 'w:bidi'); ppr.appendChild(bd); }
        bd.setAttributeNS(W, 'w:val', '0');
        els(p, 'r').forEach(function (r) {
          var rp = kidsOf(r).filter(function (q) { return q.localName === 'rPr'; })[0];
          if (!rp) { rp = doc.createElementNS(W, 'w:rPr'); r.insertBefore(rp, r.firstChild); }
          if (!kidsOf(rp).some(function (q) { return q.localName === 'rtl'; })) { var z = doc.createElementNS(W, 'w:rtl'); z.setAttributeNS(W, 'w:val', '0'); rp.appendChild(z); }
        });
      });
    });
  }
  /* Word for Mac rebuilds the contents when the file opens and gives every entry the direction of its section: a section
     set right to left (w:bidi in sectPr) showed the contents reversed with Hindi digits, and updating did not help.
     Tested by the owner on his Mac (6 Dec 2026): the same file with the section direction removed shows them correctly. */
  function sectLtr(doc) {
    els(doc, 'sectPr').forEach(function (sp) { kidsOf(sp).filter(function (q) { return q.localName === 'bidi'; }).forEach(function (b) { sp.removeChild(b); }); });
  }
  function lockContent(zip) {
    var f = zip.file('word/document.xml');
    if (!f) return Promise.resolve(false);
    return f.async('string').then(function (x) {
      if (!/<w:instrText[^>]*>\s*TOC\s/.test(x)) return false;
      var doc = parse(rootW15(x)), body = els(doc, 'body')[0];
      if (!kidsOf(body).some(isToc)) return false;
      tocLtr(doc); sectLtr(doc); lockChildren(doc, body);
      zip.file('word/document.xml', serialize(doc));
      return Promise.all(Object.keys(zip.files).filter(function (n) { return /^word\/(header|footer)\d*\.xml$/.test(n); }).map(function (n) {
        return zip.file(n).async('string').then(function (h) { var d2 = parse(rootW15(h)); lockChildren(d2, d2.documentElement); zip.file(n, serialize(d2)); });
      })).then(function () { return true; });
    });
  }
  function lock(zip) {
    var f = zip.file('word/settings.xml');
    if (!f) return Promise.resolve(zip);
    var hasToc = false;
    return lockContent(zip).then(function (t) {
      hasToc = t;
      return Promise.all(Object.keys(zip.files).filter(function (n) { return /^word\/(document|header\d*|footer\d*)\.xml$/.test(n); }).map(function (n) {
        return zip.file(n).async('string').then(function (x) { zip.file(n, normalizeXml(x)); });
      }));
    }).then(function () { return f.async('string'); }).then(function (x) {
      x = x.replace(/<w:updateFields\b[^>]*\/>/g, ''); // put back in its schema place below
      x = x.replace(/<w:zoom\b(?![^>]*w:percent)([^>]*?)\/>/, '<w:zoom$1 w:percent="100"/>');
      if (hasToc) {
        var m = x.search(/<w:(hdrShapeDefaults|footnotePr|endnotePr|compat|docVars|rsids)\b/);
        var u = '<w:updateFields w:val="true"/>';
        x = m >= 0 ? x.slice(0, m) + u + x.slice(m) : x.replace('</w:settings>', u + '</w:settings>');
      }
      x = x.replace(/<w:documentProtection\b[^>]*\/>/g, '');
      if (!hasToc) { // no contents page: read-only protection as before (text can be copied)
        var at = -1;
        AFTER_LOCK.forEach(function (t) { var i = x.indexOf('<w:' + t + ' '); if (i < 0) i = x.indexOf('<w:' + t + '>'); if (i < 0) i = x.indexOf('<w:' + t + '/'); if (i >= 0 && (at < 0 || i < at)) at = i; });
        if (at < 0) at = x.lastIndexOf('</w:settings>');
        x = x.slice(0, at) + LOCK + x.slice(at);
      }
      zip.file('word/settings.xml', x);
      Object.keys(zip.files).forEach(function (n) { if (zip.files[n].dir) delete zip.files[n]; }); // no folder entries: OneDrive previews refuse them
      return zip;
    });
  }
  /* ---------- the entries carried inside each file (a custom XML part, kept by Word) ----------
     Every file made on this site holds what was entered for it, so it can be loaded again on any
     device, in a later semester, or by a colleague who teaches the same course. */
  var DATA_NS = 'urn:dqu:data:v1';
  function b64enc(s) { return btoa(unescape(encodeURIComponent(s))); }
  function b64dec(s) { return decodeURIComponent(escape(atob(s))); }
  function attachData(zip, data) {
    if (!data) return Promise.resolve(zip);
    var n = 1; while (zip.file('customXml/item' + n + '.xml')) n++;
    var payload = b64enc(JSON.stringify(data));
    zip.file('customXml/item' + n + '.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dqu xmlns="' + DATA_NS + '" v="1">' + payload + '</dqu>');
    zip.file('customXml/itemProps' + n + '.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ds:datastoreItem ds:itemID="{7E1D7C1A-5C2B-4E59-9A11-0D9F3B6C2A' + (10 + n) + '}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="' + DATA_NS + '"/></ds:schemaRefs></ds:datastoreItem>');
    zip.file('customXml/_rels/item' + n + '.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps' + n + '.xml"/></Relationships>');
    return Promise.all([zip.file('[Content_Types].xml').async('string'), zip.file('word/_rels/document.xml.rels').async('string')]).then(function (r) {
      var ct = r[0], rel = r[1];
      if (ct.indexOf('Extension="xml"') < 0) ct = ct.replace('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/>');
      ct = ct.replace('</Types>', '<Override PartName="/customXml/itemProps' + n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>');
      rel = rel.replace('</Relationships>', '<Relationship Id="rIdDquData' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item' + n + '.xml"/></Relationships>');
      zip.file('[Content_Types].xml', ct); zip.file('word/_rels/document.xml.rels', rel);
      return zip;
    });
  }
  /* the entries of a .docx made on this site, or null for a file made before 3 December 2026 or elsewhere */
  function readData(fileOrZip) {
    var p = fileOrZip && fileOrZip.file ? Promise.resolve(fileOrZip) : JSZip.loadAsync(fileOrZip);
    return p.then(function (zip) {
      var items = Object.keys(zip.files).filter(function (k) { return /^customXml\/item\d+\.xml$/.test(k); });
      return Promise.all(items.map(function (k) { return zip.file(k).async('string'); })).then(function (xs) {
        for (var i = 0; i < xs.length; i++) if (xs[i].indexOf(DATA_NS) >= 0) {
          var m = /<dqu[^>]*>([^<]*)<\/dqu>/.exec(xs[i]);
          if (m) { try { return JSON.parse(b64dec(m[1].trim())); } catch (e) { return null; } }
        }
        return null;
      });
    });
  }
  /* the pictures of a file made on this site: each one back in its box (prefix: the browser key of the images of the page) */
  function restoreImages(file, list, prefix) {
    if (!list.length || !global.JSZip) return Promise.resolve(0);
    return JSZip.loadAsync(file).then(function (z) {
      var by = {};
      return Promise.all(list.map(function (x) { var e = z.file('word/media/' + x.f); if (!e) return null;
        return e.async('uint8array').then(function (b) { var bin = ''; for (var i = 0; i < b.length; i += 8192) bin += String.fromCharCode.apply(null, b.subarray(i, i + 8192));
          (by[x.k] = by[x.k] || []).push({ name: x.n || x.f, w: x.w, h: x.h, ext: 'jpeg', bytes: b, cap: x.c || '', preview: 'data:image/jpeg;base64,' + btoa(bin) }); }); }))
        .then(function () { var keys = Object.keys(by), n = 0; keys.forEach(function (k) { n += by[k].length; });
          return Promise.all(keys.map(function (k) { return IDB.set(prefix + k, by[k]); })).then(function () { return n; }); });
    }).catch(function () { return 0; });
  }
  /* the card "Start from a file made before": kind is the page (dqu_fdm, dqu_rep…), key the browser key of this course */
  function prefill(o) {
    var at = document.querySelector(o.before || '#s1'); if (!at) return;
    var box = document.createElement('div'); box.className = 'prefill';
    box.innerHTML = '<div class="pf-ic" aria-hidden="true">&#8634;</div><div class="pf-tx"><b>Start from a file made before</b><span>Load the entries of a Word file made on this site for <b>' + esc(o.code) + '</b>: your file of a previous semester, a file from another device, or the file of a colleague who taught the course. You then review and update them. Photos are carried with files made from 9 December 2026; for an older file, add them again.</span><div class="pf-msg" hidden></div></div>' +
      '<div class="pf-bt"><button type="button" class="btn btn-line">Load entries from a file</button><input type="file" accept=".docx" hidden></div>';
    at.parentNode.insertBefore(box, at);
    var inp = box.querySelector('input'), msg = box.querySelector('.pf-msg');
    function say(cls, t) { msg.hidden = false; msg.className = 'pf-msg ' + cls; msg.innerHTML = t; }
    box.querySelector('button').addEventListener('click', function () { inp.click(); });
    try { var ol = sessionStorage.getItem('dqu_older'); if (ol) { sessionStorage.removeItem('dqu_older');
      say('ok', 'The fixed entries of the file of semester ' + esc(ol) + ' were loaded; left out: ' + esc(o.olderNote || 'the results of that semester') + '. Review them and complete this semester.'); } } catch (e) {}
    try { var nb = sessionStorage.getItem('dqu_imgback'); if (nb) { sessionStorage.removeItem('dqu_imgback');
      say('ok', (msg.hidden ? '' : msg.innerHTML + ' ') + esc(nb) + (nb === '1' ? ' picture of the file was' : ' pictures of the file were') + ' put back in their places. Check them below.'); } } catch (e) {}
    inp.addEventListener('change', function () {
      var f = inp.files[0]; inp.value = ''; if (!f) return;
      readData(f).then(function (d) {
        if (!d || !d.st) { say('bad', 'This file holds no saved entries. Only files made on this site from 3 December 2026 can be loaded.'); return; }
        if (d.kind !== o.kind) { say('bad', 'This file was made by another generator (' + esc(d.label || d.kind) + '). Choose a file made on this page.'); return; }
        if (d.code !== o.code) { say('bad', 'This file is for ' + esc(d.code) + '. Choose a file of ' + esc(o.code) + '.'); return; }
        /* a file of an earlier semester (owner 9 Dec 2026): its fixed entries are kept and the entries of that semester cleared */
        var now = semesterNow(), older = /^\d{3}$/.test(String(d.sem || '')) && String(d.sem) < now && !!o.older;
        if (!confirm(older ? 'This file is of semester ' + d.sem + ', before the current semester (' + now + '). Its fixed entries are loaded for ' + o.code + ' and the entries of ' + d.sem + ' are left out: ' + (o.olderNote || 'the results of that semester') + '. Replace what is entered on this page?'
          : 'Replace what is entered on this page for ' + o.code + ' with the entries of this file (' + (d.sem || '') + ')?')) return;
        var st = o.adapt ? o.adapt(d.st, d) : d.st; if (older) st = o.older(st, d);
        var key = o.keyOf ? o.keyOf(st) : o.key;
        var imgs = (d.imgs || []).filter(function (x) { return !(older && (o.olderSkip === '*' || (o.olderSkip || []).indexOf(x.k) >= 0)); });
        try { localStorage.setItem(key, JSON.stringify(st)); } catch (e) { say('bad', 'The entries could not be saved in this browser.'); return; }
        (o.images ? restoreImages(f, imgs, o.images(st)) : Promise.resolve(0)).then(function (n) {
          try { if (n) sessionStorage.setItem('dqu_imgback', String(n)); } catch (e) {}
          try { if (older) sessionStorage.setItem('dqu_older', String(d.sem)); } catch (e) {}
          location.reload(); });
      }, function () { say('bad', 'The file could not be read. Choose a Word file (.docx) made on this site.'); });
    });
  }
  /* An image is kept with the lines before it (heading, paragraph: "keep with next") and with its caption. When the image is
     so tall that this block cannot fit on one page, Word moves the whole block to a new page and leaves the page before it
     nearly empty, or the image alone on the next page. Here every body image is made small enough for its block to fit on a
     page (proportions kept); the estimate of the text height errs on the large side. (7 Dec 2026, owner's review) */
  function fitImages(zip) {
    function anyEls(r, l) { return Array.prototype.slice.call(r.getElementsByTagNameNS('*', l)); }
    var f = zip.file('word/document.xml');
    if (!f) return Promise.resolve(zip);
    return f.async('string').then(function (x) {
      if (x.indexOf('<wp:inline') < 0) return zip;
      var doc = parse(x), body = els(doc, 'body')[0], sp = els(body, 'sectPr'), last = sp[sp.length - 1];
      if (!last) return zip;
      function at(el, name, a) { var e = els(el, name)[0]; return e ? +(e.getAttributeNS(W, a) || e.getAttribute('w:' + a) || 0) : 0; }
      var pgH = at(last, 'pgSz', 'h'), pgW = at(last, 'pgSz', 'w'), top = at(last, 'pgMar', 'top'), bot = at(last, 'pgMar', 'bottom'),
          left = at(last, 'pgMar', 'left'), right = at(last, 'pgMar', 'right');
      if (!pgH || !pgW) return zip;
      var BODY = (pgH - top - bot) * 635, TW = pgW - left - right, SAFE = 360000; // 1 cm spare
      function pp(p) { return kidsOf(p).filter(function (k) { return k.localName === 'pPr'; })[0]; }
      function has(p, n) { var q = pp(p); return !!(q && kidsOf(q).some(function (k) { return k.localName === n && (k.getAttributeNS(W, 'val') || k.getAttribute('w:val')) !== '0' && (k.getAttributeNS(W, 'val') || k.getAttribute('w:val')) !== 'false'; })); }
      function textH(p) { // twips
        var q = pp(p), sty = q ? els(q, 'pStyle')[0] : null, sid = sty ? (sty.getAttributeNS(W, 'val') || sty.getAttribute('w:val') || '') : '';
        var t = text(p), sz = 20, r = els(p, 'sz')[0]; if (r) sz = +(r.getAttributeNS(W, 'val') || r.getAttribute('w:val')) || 20;
        if (/heading|title|toc/i.test(sid)) sz = Math.max(sz, 28);
        var per = Math.max(20, Math.floor(TW / (sz * 5.2))), lines = Math.max(1, Math.ceil(t.length / per)) + els(p, 'br').length;
        var spc = q ? els(q, 'spacing')[0] : null, sb = 200, sa = 200;
        if (spc) { sb = +(spc.getAttributeNS(W, 'before') || spc.getAttribute('w:before') || 200); sa = +(spc.getAttributeNS(W, 'after') || spc.getAttribute('w:after') || 200); }
        if (/heading/i.test(sid)) { sb = Math.max(sb, 360); sa = Math.max(sa, 160); }
        return lines * sz * 10 * 1.3 + sb + sa;
      }
      function img(p) { return p.localName === 'p' && anyEls(p, 'inline').length === 1 && !text(p).trim(); }
      function cy(p) { var e = anyEls(p, 'extent')[0]; return e ? +e.getAttribute('cy') : 0; }
      function flat(n) { var o = []; kidsOf(n).forEach(function (k) { if (k.localName === 'sdt') { var c = kidsOf(k).filter(function (q) { return q.localName === 'sdtContent'; })[0]; if (c) o = o.concat(flat(c)); } else o.push(k); }); return o; }
      var kids = flat(body), chain = 0, changed = false;
      kids.forEach(function (k, i) {
        if (k.localName !== 'p') { chain = 0; return; }
        if (has(k, 'pageBreakBefore')) chain = 0;
        var h;
        if (img(k)) {
          var after = 0; // the caption (and any lines kept with the image) below it
          if (has(k, 'keepNext')) for (var j = i + 1; j < kids.length; j++) { var n = kids[j]; if (n.localName !== 'p' || img(n)) break; after += textH(n) * 635; if (!has(n, 'keepNext')) break; }
          var room = Math.max(BODY * 0.45, BODY - chain - after - 300 * 635 - SAFE), c = cy(k);
          if (c > room) {
            var s = room / c, ext = anyEls(k, 'extent')[0], aext = anyEls(k, 'ext').filter(function (e) { return e.getAttribute('cx') && e.namespaceURI !== ext.namespaceURI; })[0];
            var nx = Math.round(+ext.getAttribute('cx') * s), ny = Math.round(c * s);
            ext.setAttribute('cx', nx); ext.setAttribute('cy', ny); if (aext) { aext.setAttribute('cx', nx); aext.setAttribute('cy', ny); }
            changed = true;
          }
          h = cy(k) + 300 * 635;
        } else h = textH(k) * 635;
        chain = has(k, 'keepNext') ? chain + h : 0;
        if (els(k, 'br').some(function (b) { return (b.getAttributeNS(W, 'type') || b.getAttribute('w:type')) === 'page'; })) chain = 0;
      });
      if (changed) zip.file('word/document.xml', serialize(doc));
      return zip;
    });
  }
  function finish(zip, data) {
    return attachData(zip, data).then(fitImages).then(lock).then(function () {
      return zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6},mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
    });
  }

  /* ---------- images from the browser: shrink and re-encode ---------- */
  function readImage(file, maxSide) {
    maxSide = maxSide || 1800;
    return new Promise(function (resolve, reject) {
      var url = URL.createObjectURL(file), img = new Image();
      img.onload = function () {
        var s = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
        var w = Math.round(img.naturalWidth * s), h = Math.round(img.naturalHeight * s);
        var c = document.createElement('canvas'); c.width = w; c.height = h;
        var g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); g.drawImage(img, 0, 0, w, h);
        c.toBlob(function (blob) {
          URL.revokeObjectURL(url);
          blob.arrayBuffer().then(function (buf) {
            resolve({ name: file.name, w: w, h: h, ext: 'jpeg', bytes: new Uint8Array(buf), preview: c.toDataURL('image/jpeg', 0.6) });
          });
        }, 'image/jpeg', 0.88);
      };
      img.onerror = function () { URL.revokeObjectURL(url); reject(new Error(file.name + ' is not an image this browser can read. iPhone photos (HEIC) and PDF pages must be saved as JPG or PNG first.')); };
      img.src = url;
    });
  }

  function download(blob, name) {
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click();
    setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }

  /* Semester rule, the same as the flows: 1 Jan–14 Jun = x1, 15 Jun–31 Dec = x2; Hijri = year − 579 */
  function semesterNow(d) {
    d = d || new Date();
    var md = (d.getMonth() + 1) * 100 + d.getDate();
    return String(d.getFullYear() - 579).slice(2) + (md >= 615 ? '2' : '1');
  }
  function nextSemester(s) { return s.slice(2) === '1' ? s.slice(0, 2) + '2' : String(+s.slice(0, 2) + 1) + '1'; }
  function academicYear(s) { var h = 1400 + (+s.slice(0, 2)); return h + ' AH (' + (h + 578) + '–' + (h + 579) + ')'; }

  /* ---------- images kept in this browser (IndexedDB), so the work can be done over several sessions ---------- */
  var IDB = {
    db: null,
    open: function () {
      var self = this;
      if (self.db) return Promise.resolve(self.db);
      return new Promise(function (res, rej) {
        if (!('indexedDB' in window)) { rej(new Error('no IndexedDB')); return; }
        var r = indexedDB.open('dqu-generators', 1);
        r.onupgradeneeded = function () { r.result.createObjectStore('images'); };
        r.onsuccess = function () { self.db = r.result; res(self.db); };
        r.onerror = function () { rej(r.error); };
      });
    },
    get: function (key) {
      return this.open().then(function (db) { return new Promise(function (res) {
        var t = db.transaction('images', 'readonly').objectStore('images').get(key);
        t.onsuccess = function () { res(t.result || null); }; t.onerror = function () { res(null); };
      }); }).catch(function () { return null; });
    },
    set: function (key, val) {
      return this.open().then(function (db) { return new Promise(function (res) {
        var tx = db.transaction('images', 'readwrite'); tx.objectStore('images').put(val, key);
        tx.oncomplete = function () { res(true); }; tx.onerror = function () { res(false); };
      }); }).catch(function () { return false; });
    },
    clearPrefix: function (prefix) {
      return this.open().then(function (db) { return new Promise(function (res) {
        var tx = db.transaction('images', 'readwrite'), st = tx.objectStore('images'), c = st.openCursor();
        c.onsuccess = function () { var cur = c.result; if (cur) { if (String(cur.key).indexOf(prefix) === 0) cur.delete(); cur.continue(); } };
        tx.oncomplete = function () { res(true); }; tx.onerror = function () { res(false); };
      }); }).catch(function () { return false; });
    },
    /* every key that starts with `from` (and with none of the prefixes in `skip`) is moved to the same key starting with `to` */
    movePrefix: function (from, to, skip) {
      skip = [].concat(skip || []);
      return this.open().then(function (db) { return new Promise(function (res) {
        var tx = db.transaction('images', 'readwrite'), st = tx.objectStore('images'), c = st.openCursor();
        c.onsuccess = function () { var cur = c.result; if (cur) { var k = String(cur.key);
          if (k.indexOf(from) === 0 && !skip.some(function (x) { return k.indexOf(x) === 0; })) { st.put(cur.value, to + k.slice(from.length)); cur.delete(); } cur.continue(); } };
        tx.oncomplete = function () { res(true); }; tx.onerror = function () { res(false); };
      }); }).catch(function () { return false; });
    }
  };
  /* Plan C (9 Dec 2026): each section keeps its own entries in the browser, on every page. The male section (and every course of
     Plan B) keeps the key used before; the female section adds |F to it and the combined file (course coordinator) |MF.
     The section chosen last for a course is remembered and every page opens it. */
  function planC(pp) { return /Plan C$/.test(String(pp || '')); }
  function sfx(pp, sec, a, b) { return planC(pp) ? (sec === 'Female' ? a : (sec === 'Combined' ? b : '')) : ''; }
  function secKey(kind, pp, code, sec) { return kind + '|' + pp + '|' + code + sfx(pp, sec, '|F', '|MF'); }
  function secImgKey(ikind, pp, code, sec) { return ikind + '|' + pp + '|' + code + '|' + sfx(pp, sec, 'F|', 'MF|'); }
  function secPref(pp, code, sec) { var k = 'dqu_sec|' + pp + '|' + code;
    try { if (sec !== undefined) { if (sec) localStorage.setItem(k, sec); return sec; } return localStorage.getItem(k) || ''; } catch (e) { return ''; } }
  function getJ(k) { try { return JSON.parse(localStorage.getItem(k) || 'null'); } catch (e) { return null; } }
  function imgSkip(ikind, pp, code) { return [secImgKey(ikind, pp, code, 'Female'), secImgKey(ikind, pp, code, 'Combined')]; }
  /* entries saved before 9 Dec under the one key of the course: a female or combined record is moved to the key of its section */
  function secMigrate(kind, ikind, pp, code) {
    if (!planC(pp)) return Promise.resolve(false);
    var bk = secKey(kind, pp, code, 'Male'), b = getJ(bk), sec = b && b.section;
    if (sec !== 'Female' && sec !== 'Combined') return Promise.resolve(false);
    var tk = secKey(kind, pp, code, sec); if (localStorage.getItem(tk)) return Promise.resolve(false);
    try { localStorage.setItem(tk, JSON.stringify(b)); localStorage.removeItem(bk); } catch (e) { return Promise.resolve(false); }
    if (!ikind) return Promise.resolve(true);
    return IDB.movePrefix(secImgKey(ikind, pp, code, 'Male'), secImgKey(ikind, pp, code, sec), imgSkip(ikind, pp, code)).then(function () { return true; });
  }
  /* the section a page opens: the one chosen last (a page without a combined file opens the male section instead), else the only
     section that has entries; '' = not chosen yet */
  function secStart(kind, pp, code, withCombined) {
    if (!planC(pp)) return /^Interior/.test(pp) ? 'Female' : 'Male';
    var p = secPref(pp, code); if (p === 'Combined' && !withCombined) p = '';
    if (p) return p;
    var m = getJ(secKey(kind, pp, code, 'Male'));
    if (m) return m.section === 'Male' ? 'Male' : '';
    if (getJ(secKey(kind, pp, code, 'Female'))) return 'Female';
    if (withCombined && getJ(secKey(kind, pp, code, 'Combined'))) return 'Combined';
    return '';
  }
  /* choosing another section in the list: the entries of this section are saved and the page opens the entries of the other one.
     Entries typed before any section was chosen go with the first section chosen. o = {kind, ikind, pp, code, st, key, ikey, save, nw} */
  function secGo(o) {
    var old = o.st.section || '', nw = o.nw; if (nw === old) return false;
    var tk = secKey(o.kind, o.pp, o.code, nw);
    if (!old) {
      if (tk === o.key) { o.st.section = nw; o.save(); secPref(o.pp, o.code, nw); return false; }
      if (!localStorage.getItem(tk)) {
        o.st.section = nw; try { localStorage.setItem(tk, JSON.stringify(o.st)); localStorage.removeItem(o.key); } catch (e) {}
        secPref(o.pp, o.code, nw);
        (o.ikind ? IDB.movePrefix(o.ikey, secImgKey(o.ikind, o.pp, o.code, nw), imgSkip(o.ikind, o.pp, o.code)) : Promise.resolve()).then(function () { location.reload(); });
        return true;
      }
    }
    if (!nw) return false;
    o.save(); secPref(o.pp, o.code, nw); location.reload(); return true;
  }
  /* names of the downloaded files (9 Dec 2026): in Plan C every file carries its section, _M, _F or _MF for the combined files
     (e.g. ARC1102_CourseReport_F.docx); Plan B files keep their names (one section) */
  function fileName(c, label, sec, ext) { return c.code + '_' + label + sfx(c.pp, sec, '_F', '_MF') + (planC(c.pp) && sec === 'Male' ? '_M' : '') + ext; }
  /* a line of the checklist takes you to the exact place it is about (9 Dec 2026): the field when it is on the page, else the part
     (4.4 …), else the section; the place is outlined for a moment so it is easy to find */
  function goTo(sec, field, part) {
    var byId = function (i) { return i ? document.getElementById(i) : null; };
    var f = byId(field), vis = f && f.offsetParent !== null, t = vis ? f : (byId(part) || byId(sec));
    if (!t) return;
    t.scrollIntoView({ behavior: 'smooth', block: vis ? 'center' : 'start' });
    var hl = vis ? (f.closest('.f') || f) : t; hl.classList.remove('dqu-flash'); void hl.offsetWidth; hl.classList.add('dqu-flash');
    setTimeout(function () { hl.classList.remove('dqu-flash'); }, 2200);
    if (f) { f.classList.add('invalid'); if (vis) setTimeout(function () { try { f.focus({ preventScroll: true }); } catch (e) {} }, 500); }
  }
  function fdmKey(pp, code, sec) { return secKey('dqu_fdm', pp, code, sec); }
  /* the FDM entries of a section (Combined: none) */
  function fdmGet(pp, code, sec) { return sec === 'Combined' ? null : getJ(fdmKey(pp, code, sec || 'Male')); }
  /* a list of names typed in one box: split at commas, semicolons, "and" or "&"; a name written twice is kept once (titles,
     case, spaces and dots ignored; two spellings of a long name that differ by one or two letters count as the same name) */
  function lev(a, b) { var m = a.length, n = b.length, d = [], i, j; for (i = 0; i <= m; i++) d[i] = [i]; for (j = 0; j <= n; j++) d[0][j] = j;
    for (i = 1; i <= m; i++) for (j = 1; j <= n; j++) d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); return d[m][n]; }
  function names() {
    var out = [], seen = [];
    [].slice.call(arguments).forEach(function (s) {
      String(s || '').split(/\s*(?:[;,\n\/]|\s&\s|\sand\s)\s*/i).forEach(function (n) { n = n.replace(/\s+/g, ' ').trim(); if (!n) return;
        var k = n.toLowerCase().replace(/^((prof|dr|eng|mr|mrs|ms|assoc|asst)\.?\s*)+/, '').replace(/[^a-z\u0600-\u06ff]/g, ''); if (!k) return;
        if (seen.some(function (x) { return x === k || (Math.min(x.length, k.length) >= 8 && lev(x, k) <= 2); })) return;
        seen.push(k); out.push(n); });
    });
    return out;
  }
  /* Department rule: every body paragraph is justified (Paragraph → Alignment: Justify).
     Left as they are: headings, titles, table-of-contents lines, captions and paragraphs set to centre or right. */
  function justifyAll(doc, stylesXml) {
    var info = {};
    if (stylesXml) {
      var sd = parse(stylesXml);
      els(sd.documentElement, 'style').forEach(function (s) {
        var id = s.getAttributeNS(W, 'styleId') || s.getAttribute('w:styleId'), nm = els(s, 'name')[0], jc = els(s, 'jc')[0];
        var name = nm ? (nm.getAttributeNS(W, 'val') || nm.getAttribute('w:val') || '') : '';
        info[id] = { jc: jc ? (jc.getAttributeNS(W, 'val') || jc.getAttribute('w:val')) : null,
          skip: /^(heading|toc|title|subtitle|caption|header|footer)/i.test(name) || /^(Heading|TOC|Title|Subtitle|Caption)/.test(id || '') || els(s, 'outlineLvl').length > 0 };
      });
    }
    var n = 0;
    els(doc.documentElement, 'p').forEach(function (p) {
      var ppr = null; for (var c = p.firstChild; c; c = c.nextSibling) if (c.localName === 'pPr') { ppr = c; break; }
      var ps = ppr ? els(ppr, 'pStyle')[0] : null, sid = ps ? (ps.getAttributeNS(W, 'val') || ps.getAttribute('w:val')) : 'Normal';
      var si = info[sid] || {};
      if (si.skip || /^(Heading|TOC|Title|Caption)/.test(sid) || (ppr && els(ppr, 'outlineLvl').length)) return;
      if (!text(p).trim()) return;
      // narrow table cells (names, short values) stay as they are: justifying a wrapped line there opens wide gaps (6 Dec 2026)
      var tc = closest(p, 'tc'), tw = tc ? els(tc, 'tcW')[0] : null;
      if (tw && (tw.getAttributeNS(W, 'type') || tw.getAttribute('w:type')) === 'dxa' && +(tw.getAttributeNS(W, 'w') || tw.getAttribute('w:w')) < 3200) return;
      // lines ended by a manual line break would be stretched across the page, and check-box lines are lists: leave them as they are
      if (els(p, 'br').some(function (b) { var t = b.getAttributeNS(W, 'type') || b.getAttribute('w:type'); return !t || t === 'textWrapping'; })) return;
      if (els(p, 'sdt').some(function (s) { return s.getElementsByTagNameNS('http://schemas.microsoft.com/office/word/2010/wordml', 'checkbox').length; })) return;
      if (els(p, 'fldSimple').length || els(p, 'instrText').some(function (t) { return /TOC|PAGEREF/.test(t.textContent); })) return;
      var jc = ppr ? [].filter.call(ppr.childNodes, function (x) { return x.localName === 'jc'; })[0] : null;
      var v = jc ? (jc.getAttributeNS(W, 'val') || jc.getAttribute('w:val')) : si.jc;
      if (v && v !== 'left' && v !== 'start') return;   // centre, right, already justified
      if (!ppr) { ppr = doc.createElementNS(W, 'w:pPr'); p.insertBefore(ppr, p.firstChild); }
      if (!jc) {
        jc = doc.createElementNS(W, 'w:jc');
        var before = [].filter.call(ppr.childNodes, function (x) { return ['textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'].indexOf(x.localName) >= 0; })[0];
        ppr.insertBefore(jc, before || null);
      }
      jc.setAttributeNS(W, 'w:val', 'both'); n++;
    });
    return n;
  }
  function weekText(w) { w = String(w || '').trim(); return /^week/i.test(w) ? 'Week' + w.slice(4) : 'Week ' + w; }

  global.DQU = {
    W: W, STAMP: STAMP, parse: parse, serialize: serialize, fillToc: fillToc, SIZE: SIZE, sizeCheck: sizeCheck, els: els, text: text, closest: closest, esc: esc,
    tokenT: tokenT, setToken: setToken, replacePar: replacePar, textParagraphs: textParagraphs, cloneRows: cloneRows,
    Package: Package, table: table, noteBox: noteBox, rowFill: rowFill, coreXml: coreXml, lock: lock, fitImages: fitImages, finish: finish, readData: readData, attachData: attachData, prefill: prefill, readImage: readImage, download: download,
    IDB: IDB, weekText: weekText, justifyAll: justifyAll, secKey: secKey, secImgKey: secImgKey, secPref: secPref, secMigrate: secMigrate, secStart: secStart, secGo: secGo, fdmKey: fdmKey, fdmGet: fdmGet, names: names, fileName: fileName, goTo: goTo,
    semesterNow: semesterNow, nextSemester: nextSemester, academicYear: academicYear
  };
})(window);
