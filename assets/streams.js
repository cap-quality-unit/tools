/* streams.js – shared helpers for the stream-review pages (Forms 1–4).
   Development and Quality Unit, College of Architecture and Planning. Needs JSZip and docxfill.js. */
(function (global) {
  'use strict';
  var W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
  var PLAN = { 'Architecture Program / Plan B': 'ArchB', 'Architecture Program / Plan C': 'ArchC', 'Interior Design Program / Plan A': 'IntA', 'Interior Design Program / Plan B': 'IntB' };
  var OTHER = ['IC', 'ARAB', 'ENG', 'ESP', 'MATH', 'STAT', 'PHYS', 'PSYCH', 'MGMT'];
  var AREAS = ['Curriculum and content', 'Teaching and learning', 'Assessment and evaluation', 'Resources and facilities', 'Other'];
  var TARGET = 75;

  function load() {
    return Promise.all(['courses.json', 'streams.json'].map(function (u) { return fetch(u, { cache: 'no-cache' }).then(function (r) { if (!r.ok) throw new Error(u); return r.json(); }); }))
      .then(function (r) { var by = {}; r[0].courses.forEach(function (c) { by[c.pp + '|' + c.code] = c; }); return { courses: r[0].courses, by: by, plans: r[1].plans, source: r[1].source }; });
  }
  function two(n) { return ('0' + n).slice(-2); }
  function streamLabel(s) { return 'Stream ' + two(s.no) + ' / ' + s.name; }
  function programText(pp) { return pp.replace(' / ', ' – '); }
  function dept(pp) { return /^Interior/.test(pp) ? 'Interior Design' : 'Architecture'; }
  function isOther(code) { return OTHER.some(function (p) { return code.indexOf(p) === 0 && /\d/.test(code.charAt(p.length)); }); }
  function semName(s) { if (s === 'TEST') return 'TEST (trial)'; return s + ' (' + (s.slice(2) === '1' ? 'First' : 'Second') + ' semester)'; }
  function ay(s) { return s === 'TEST' ? 'TEST (trial)' : DQU.academicYear(s); }
  function yearPath(s) { return s === 'TEST' ? 'TEST' : '14' + s.slice(0, 2) + ' › ' + s; }
  /* guidance only: the semester whose files are normally reviewed now (January–June: the first semester; July–December: the second) */
  function dueSem() { var d = new Date(), h = String(d.getFullYear() - 579).slice(2); return h + (d.getMonth() + 1 >= 7 ? '2' : '1'); }
  function prevSem(s) { return s.slice(2) === '2' ? s.slice(0, 2) + '1' : String(+s.slice(0, 2) - 1) + '2'; }
  function semOptions() { var now = DQU.semesterNow(), out = [], s = now; for (var i = 0; i < 5; i++) { s = prevSem(s); out.push(s); } return [now].concat(out); }
  function yearOf(s) { return s === 'TEST' ? 'TEST' : '14' + s.slice(0, 2); }
  /* the courses of a stream offered in a semester (by the Streams workbook), other colleges' courses left out */
  function offered(D, pp, st, sem) {
    var out = [];
    st.courses.forEach(function (c) {
      if (isOther(c.code)) return;
      var m = c.inst[sem + ':M'], f = c.inst[sem + ':F'], one = c.inst[sem];
      if (!m && !f && !one) return;
      var cc = D.by[pp + '|' + c.code] || { title: '', type: '' };
      var secs = one ? (/^Interior/.test(pp) ? 'F' : 'M') : (m && f ? 'MF' : (m ? 'M' : 'F'));
      var inst = one ? [one] : [m, f].filter(Boolean);
      out.push({ code: c.code, title: cc.title, type: cc.type, secs: secs, inst: inst, instText: one ? one : [m ? m + ' (M)' : '', f ? f + ' (F)' : ''].filter(Boolean).join('; ') });
    });
    return out;
  }
  /* courses of the stream that the streams file does not list for the semester, but the reviewer says were taught */
  function extraKey(pp, no, sem) { return 'dqu_extra|' + pp + '|' + no + '|' + sem; }
  function extras(pp, no, sem) { try { return JSON.parse(localStorage.getItem(extraKey(pp, no, sem)) || '[]'); } catch (e) { return []; } }
  function setExtras(pp, no, sem, list) { try { localStorage.setItem(extraKey(pp, no, sem), JSON.stringify(list)); } catch (e) { } }
  function notListed(D, pp, st, sem) {
    var have = offered(D, pp, st, sem).map(function (c) { return c.code; }), out = [];
    st.courses.forEach(function (c) { if (isOther(c.code) || have.indexOf(c.code) >= 0) return; var cc = D.by[pp + '|' + c.code] || { title: '', type: '' };
      out.push({ code: c.code, title: cc.title, type: cc.type, secs: /^Interior/.test(pp) ? 'F' : 'M', inst: [], instText: '', extra: true }); });
    return out;
  }
  function taught(D, pp, st, sem) {
    var ex = extras(pp, st.no, sem);
    return offered(D, pp, st, sem).concat(notListed(D, pp, st, sem).filter(function (c) { return ex.indexOf(c.code) >= 0; }));
  }
  /* the work open in this tab, kept only until the tab is closed: a refresh reopens it */
  function tabGet(k) { try { return JSON.parse(sessionStorage.getItem('dqu_tab|' + k) || 'null'); } catch (e) { return null; } }
  function tabSet(k, v) { try { if (v) sessionStorage.setItem('dqu_tab|' + k, JSON.stringify(v)); else sessionStorage.removeItem('dqu_tab|' + k); } catch (e) { } }
  function preset(pp, no) { var a = document.getElementById('cPP'), b = document.getElementById('cST'); if (!a || !b) return; a.value = pp; if (a.value !== pp) return; a.dispatchEvent(new Event('change')); b.value = String(no); if (b.value !== String(no)) return; b.dispatchEvent(new Event('change')); }
  function choice() { try { return JSON.parse(localStorage.getItem('dqu_stream') || 'null'); } catch (e) { return null; } }
  function setChoice(c) { try { localStorage.setItem('dqu_stream', JSON.stringify(c)); } catch (e) { } }
  function findStream(D, pp, no) { var p = D.plans.filter(function (x) { return x.pp === pp; })[0]; return p ? p.streams.filter(function (s) { return s.no === +no; })[0] : null; }

  /* ---------- the tracking list export (CSV or Excel) ---------- */
  function csvRows(text) {
    text = text.replace(/^\uFEFF/, ''); var rows = [], row = [], cell = '', q = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i);
      if (q) { if (ch === '"') { if (text.charAt(i + 1) === '"') { cell += '"'; i++; } else q = false; } else cell += ch; }
      else if (ch === '"') q = true; else if (ch === ',') { row.push(cell); cell = ''; }
      else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text.charAt(i + 1) === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += ch;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (c) { return String(c).trim(); }); });
  }
  function xlsxRows(buf) {
    return JSZip.loadAsync(buf).then(function (z) {
      var ss = z.file('xl/sharedStrings.xml'), sh = z.file('xl/worksheets/sheet1.xml');
      if (!sh) throw new Error('This Excel file has no sheet to read.');
      return Promise.all([ss ? ss.async('string') : '', sh.async('string')]);
    }).then(function (r) {
      var S = [];
      if (r[0]) { var d = new DOMParser().parseFromString(r[0], 'application/xml'); [].forEach.call(d.getElementsByTagName('si'), function (si) { S.push([].map.call(si.getElementsByTagName('t'), function (t) { return t.textContent; }).join('')); }); }
      var doc = new DOMParser().parseFromString(r[1], 'application/xml'), rows = [];
      [].forEach.call(doc.getElementsByTagName('row'), function (rw) {
        var out = [];
        [].forEach.call(rw.getElementsByTagName('c'), function (c) {
          var ref = c.getAttribute('r') || '', col = 0, m = /^([A-Z]+)/.exec(ref);
          if (m) for (var k = 0; k < m[1].length; k++) col = col * 26 + (m[1].charCodeAt(k) - 64);
          var v = c.getElementsByTagName('v')[0], is = c.getElementsByTagName('is')[0], t = c.getAttribute('t'), val = '';
          if (t === 's' && v) val = S[+v.textContent] || ''; else if (is) val = is.textContent; else if (v) val = v.textContent;
          out[(col || out.length + 1) - 1] = val;
        });
        for (var j = 0; j < out.length; j++) if (out[j] == null) out[j] = '';
        rows.push(out);
      });
      return rows.filter(function (r) { return r.some(function (c) { return String(c).trim(); }); });
    });
  }
  function readList(file) {
    var p = /\.csv$/i.test(file.name) ? file.text().then(csvRows) : (/\.xlsx$/i.test(file.name) ? file.arrayBuffer().then(xlsxRows) : Promise.reject(new Error('Choose the CSV (or Excel) file exported from the list “Course Files Tracker”.')));
    return p.then(function (rows) {
      if (rows.length < 2) throw new Error('The file has no rows.');
      var H = rows[0].map(function (h) { return String(h).trim(); });
      return rows.slice(1).map(function (r) { var o = {}; H.forEach(function (h, i) { o[h] = String(r[i] == null ? '' : r[i]).trim(); }); return o; });
    });
  }
  function norm(h) { return String(h).toLowerCase().replace(/&/g, 'and').replace(/[^a-z0-9]/g, ''); }
  /* course code → completeness, read from the list rows of one semester, program and plan */
  function completeness(rows, pp, sem) {
    var prog = pp.split(' / ')[0], plan = pp.split(' / ')[1], out = {}, cols = null;
    function colsOf(o) {
      var c = { kinds: [] };
      Object.keys(o).forEach(function (h) {
        var n = norm(h), m;
        if (n === 'title') c.title = h; else if (n === 'semester') c.sem = h; else if (n === 'program') c.prog = h; else if (n === 'plan') c.plan = h;
        else if (n === 'coursecode' || n === 'code') c.code = h; else if (n === 'section') c.sec = h; else if (/^spec/.test(n)) c.spec = h;
        else if (n === 'submission') c.sub = h; else if (/lastupload/.test(n)) c.last = h; else if (/folderlink|^link$/.test(n)) c.link = h;
        else if ((m = /^(mandf|mf|combined|c|m|f)(fdm|firstdaymaterials?|assessment|clo|report|courseReport|form5)$/i.exec(n))) {
          var who = m[1] === 'm' ? 'M' : (m[1] === 'f' ? 'F' : 'MF'), kind = m[2].toLowerCase();
          kind = /fdm|firstday/.test(kind) ? 'fdm' : (/assess/.test(kind) ? 'assess' : (kind === 'clo' ? 'clo' : (/form5/.test(kind) ? 'form5' : 'report')));
          c.kinds.push({ h: h, who: who, kind: kind });
        }
      });
      return c;
    }
    rows.forEach(function (o) {
      if (!cols) cols = colsOf(o);
      var s = cols.sem ? o[cols.sem] : String(o[cols.title] || '').split('|')[0].trim();
      if (String(s).trim() !== sem) return;
      if (cols.prog && o[cols.prog] && o[cols.prog] !== prog) return;
      if (cols.plan && o[cols.plan] && o[cols.plan] !== plan) return;
      var code = cols.code ? o[cols.code] : String(o[cols.title] || '').split('|').pop().trim();
      if (!code) return;
      var r = { spec: null, fdm: null, report: null, assess: null, form5: null, clo: null, miss: [], last: cols.last ? o[cols.last] : '', link: cols.link ? o[cols.link] : '', sub: cols.sub ? o[cols.sub] : '' };
      if (/^https?:/.test(r.link) && r.link.indexOf(', ') > 0) r.link = r.link.split(', ')[0].trim();
      if (cols.spec) r.spec = o[cols.spec] === 'Yes';
      var NAMES = { fdm: 'First Day Materials', assess: 'Assessment files', clo: 'CLO Excel', report: 'Course Report', form5: 'Form 5' };
      ['fdm', 'assess', 'clo', 'report', 'form5'].forEach(function (k) {
        var cs = cols.kinds.filter(function (x) { return x.kind === k; }), ok = true, any = false;
        cs.forEach(function (x) { var v = o[x.h]; if (!v || v === 'N/A') return; any = true; if (v !== 'Yes') { ok = false; r.miss.push(NAMES[k] + ' (' + (x.who === 'MF' ? 'M&F' : x.who) + (v === 'Partial' ? ', partial' : '') + ')'); } });
        r[k] = any ? ok : null;
      });
      if (r.spec === false) r.miss.unshift('Course specification');
      out[code] = r;
    });
    return { map: out, found: !!cols && (cols.kinds.length > 0) };
  }

  /* ---------- reading a generated Word file ---------- */
  function cellText(tc) { return DQU.els(tc, 'p').map(function (p) { return DQU.els(p, 't').map(function (t) { return t.textContent; }).join(''); }).join('\n').replace(/[ \t]+/g, ' ').trim(); }
  function kids(n, l) { return [].filter.call(n.childNodes, function (x) { return x.localName === l; }); }
  function readDocx(file) {
    return JSZip.loadAsync(file).then(function (zip) {
      var core = zip.file('docProps/core.xml'), doc = zip.file('word/document.xml');
      if (!core || !doc) throw new Error(file.name + ' is not a Word file made by the generators.');
      return Promise.all([core.async('string'), doc.async('string'), DQU.readData(zip)]);
    }).then(function (r) {
      var title = (DQU.parse(r[0]).getElementsByTagNameNS('http://purl.org/dc/elements/1.1/', 'title')[0] || {}).textContent || '';
      var stamp = title.split('|').map(function (s) { return s.trim(); });
      var creator = (DQU.parse(r[0]).getElementsByTagNameNS('http://purl.org/dc/elements/1.1/', 'creator')[0] || {}).textContent || '';
      var root = DQU.parse(r[1]).documentElement;
      var tables = DQU.els(root, 'tbl').map(function (t) { return kids(t, 'tr').map(function (tr) { return kids(tr, 'tc').map(cellText); }); });
      var boxes = {};
      [].forEach.call(root.getElementsByTagNameNS(W, 'sdt'), function (s) {
        var tg = s.getElementsByTagNameNS(W, 'tag')[0], cb = s.getElementsByTagNameNS(W14, 'checked')[0];
        if (!tg || !cb) return; var key = tg.getAttributeNS(W, 'val') || tg.getAttribute('w:val');
        var on = (cb.getAttributeNS(W14, 'val') || cb.getAttribute('w14:val')) === '1' || DQU.text(s).indexOf('☒') >= 0;
        (boxes[key] = boxes[key] || []).push(on);
      });
      var pars = DQU.els(root, 'p').filter(function (p) { return !DQU.closest(p.parentNode, 'tbl'); }).map(function (p) { return DQU.text(p).trim(); });
      return { name: file.name, data: r[2] || null, creator: creator.trim(), stamp: stamp, gen: stamp[0] === DQU.STAMP, type: stamp[1] || '', tables: tables, boxes: boxes, pars: pars };
    });
  }
  /* text between two headings (paragraphs) */
  function between(pars, startRe, stopRe) { var on = false, out = []; pars.forEach(function (p) { if (on && stopRe.test(p)) on = false; if (on && p) out.push(p); if (startRe.test(p)) on = true; }); return out; }

  /* ---------- check boxes and table rows in a template ---------- */
  function tagOf(sdt) { var t = sdt.getElementsByTagNameNS(W, 'tag')[0]; return t ? (t.getAttributeNS(W, 'val') || t.getAttribute('w:val')) : ''; }
  function setBox(sdt, on) {
    var cb = sdt.getElementsByTagNameNS(W14, 'checked')[0]; if (cb) cb.setAttributeNS(W14, 'w14:val', on ? '1' : '0');
    DQU.els(sdt, 'sdtContent').forEach(function (c) { DQU.els(c, 't').forEach(function (t) { t.textContent = on ? '☒' : '☐'; }); });
  }
  /* tick every box of a group whose label is in the list (or, for a function, returns true) */
  function boxes(root, group, want) {
    [].forEach.call(root.getElementsByTagNameNS(W, 'sdt'), function (s) {
      var m = /^CB:([A-Z0-9]+):(.*)$/.exec(tagOf(s)); if (!m || m[1] !== group) return;
      setBox(s, typeof want === 'function' ? !!want(m[2]) : want.indexOf(m[2]) >= 0);
    });
  }
  function rowBoxes(row, group, label) { boxesIn(row, group, function (l) { return l === label; }); }
  function boxesIn(el, group, fn) { [].forEach.call(el.getElementsByTagNameNS(W, 'sdt'), function (s) { var m = /^CB:([A-Z0-9]+):(.*)$/.exec(tagOf(s)); if (m && m[1] === group) setBox(s, !!fn(m[2])); }); }
  function fillLines(root, key, text, fallback) {
    var L = String(text || '').replace(/\r/g, '').split('\n').map(function (x) { return x.trim(); }).filter(Boolean);
    if (!L.length) L = [fallback == null ? 'None.' : fallback];
    var t = DQU.tokenT(root, '{{T:' + key + '}}'); if (!t) throw new Error('Template field missing: ' + key);
    var p = DQU.closest(t, 'p');
    if (!/^\{\{T:/.test(DQU.text(p).trim())) { DQU.setToken(root, '{{T:' + key + '}}', L.join(' ')); return; }
    DQU.replacePar(root, '{{T:' + key + '}}', L.map(function (line) { var q = p.cloneNode(true), tt = DQU.tokenT(q, '{{T:' + key + '}}'); tt.textContent = line; tt.setAttribute('xml:space', 'preserve'); return q; }));
  }
  function make(tpl, fill, stamp, subject, author, data) {
    return fetch('assets/templates/' + tpl, { cache: 'no-cache' }).then(function (x) { if (!x.ok) throw new Error('The template could not be downloaded.'); return x.arrayBuffer(); })
      .then(function (b) { return JSZip.loadAsync(b); }).then(function (zip) {
        return Promise.all([zip.file('word/document.xml').async('string'), zip.file('word/styles.xml').async('string')]).then(function (res) {
          var doc = DQU.parse(res[0]), root = doc.documentElement;
          fill(root);
          var left = DQU.text(root).match(/\{\{[A-Z0-9:]+\}\}/g); if (left) throw new Error('Unfilled template fields: ' + left.join(', '));
          DQU.justifyAll(doc, res[1]); zip.file('word/document.xml', DQU.serialize(doc));
          zip.file('docProps/core.xml', DQU.coreXml([DQU.STAMP].concat(stamp).join(' | '), subject, [DQU.STAMP].concat(stamp).join(';'), author || 'Development and Quality Unit'));
          return DQU.finish(zip, data);
        });
      });
  }
  /* ---------- a simple Excel file (one sheet) ---------- */
  function xesc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ''); }
  function colName(i) { var s = ''; i++; while (i) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function xlsx(sheet, rows, widths) {
    var z = new JSZip();
    z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
    z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    z.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + xesc(sheet) + '" sheetId="1" r:id="rId1"/></sheets></workbook>');
    z.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF233A5E"/></patternFill></fill></fills><borders count="2"><border/><border><left style="thin"><color rgb="FFD0D7E1"/></left><right style="thin"><color rgb="FFD0D7E1"/></right><top style="thin"><color rgb="FFD0D7E1"/></top><bottom style="thin"><color rgb="FFD0D7E1"/></bottom></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf><xf borderId="1" applyBorder="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs></styleSheet>');
    var cols = '<cols>' + (widths || []).map(function (w, i) { return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>'; }).join('') + '</cols>';
    var data = rows.map(function (r, i) { return '<row r="' + (i + 1) + '">' + r.map(function (v, j) { return '<c r="' + colName(j) + (i + 1) + '" t="inlineStr" s="' + (i ? 2 : 1) + '"><is><t xml:space="preserve">' + xesc(v) + '</t></is></c>'; }).join('') + '</row>'; }).join('');
    z.file('xl/worksheets/sheet1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' + (widths ? cols : '') + '<sheetData>' + data + '</sheetData><autoFilter ref="A1:' + colName(rows[0].length - 1) + rows.length + '"/></worksheet>');
    return z.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }
  function words(s) { return String(s || '').toLowerCase().replace(/[^a-z0-9 ]/g, ' ').split(/\s+/).filter(function (w) { return w.length > 2; }); }
  function similar(a, b) { var A = words(a), B = words(b); if (!A.length || !B.length) return 0; var n = 0; A.forEach(function (w) { if (B.indexOf(w) >= 0) n++; }); return n / Math.min(A.length, B.length); }
  function today() { var d = new Date(), M = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']; return d.getDate() + ' ' + M[d.getMonth()] + ' ' + d.getFullYear(); }


  /* ---------- the stream chooser (program and plan → stream → semester or academic year) ---------- */
  function chooser(box, D, mode, onChange) {
    var c = choice() || {};
    box.innerHTML = '<div class="pick"><div class="f"><label for="cPP">Program and plan</label><select id="cPP"></select></div>' +
      '<div class="f"><label for="cST">Stream</label><select id="cST"></select></div>' +
      '<div class="f"><label for="cSM">' + (mode === 'year' ? 'Academic year' : 'Semester reviewed') + '</label><select id="cSM"></select><div class="hint" id="cSMh"></div></div></div>' +
      '<div class="team" id="cTeam"></div>';
    var pp = box.querySelector('#cPP'), st = box.querySelector('#cST'), sm = box.querySelector('#cSM');
    D.plans.forEach(function (p) { var o = document.createElement('option'); o.value = p.pp; o.textContent = p.pp; pp.appendChild(o); });
    if (c.pp) pp.value = c.pp;
    var sems = semOptions(), years = [];
    sems.forEach(function (s) { var y = yearOf(s); if (years.indexOf(y) < 0) years.push(y); });
    (mode === 'year' ? years : sems).forEach(function (v, i) { var o = document.createElement('option'); o.value = v; o.textContent = mode === 'year' ? v + ' AH (semesters ' + v.slice(2) + '1 and ' + v.slice(2) + '2)' : semName(v) + (i === 0 ? ' – to review now' : ''); sm.appendChild(o); });
    sm.value = mode === 'year' ? (c.year && years.indexOf(c.year) >= 0 ? c.year : yearOf(prevSem(DQU.semesterNow()))) : (c.sem && sems.indexOf(c.sem) >= 0 ? c.sem : DQU.semesterNow());
    box.querySelector('#cSMh').textContent = mode === 'year' ? 'Form 4 covers the whole academic year.' : 'Review rule: first-semester files are reviewed right after they are submitted in January, by March at the latest; second-semester files are reviewed in October, after the summer break. The semester to review now is chosen for you.';
    function fillStreams() {
      var plan = D.plans.filter(function (p) { return p.pp === pp.value; })[0]; st.innerHTML = '';
      plan.streams.forEach(function (s) { var o = document.createElement('option'); o.value = s.no; o.textContent = streamLabel(s) + (s.courses.length ? '' : ' (no courses)'); st.appendChild(o); });
      if (c.pp === pp.value && c.no) st.value = c.no;
    }
    function changed() {
      var s = findStream(D, pp.value, st.value), team = box.querySelector('#cTeam'); team.innerHTML = '';
      var a = document.createElement('span'); a.className = 'sv'; a.textContent = 'Supervisor: ' + (s.supervisor || '–'); team.appendChild(a);
      s.reviewers.forEach(function (r) { var b = document.createElement('span'); b.textContent = r; team.appendChild(b); });
      c = { pp: pp.value, no: +st.value, sem: mode === 'year' ? (c.sem || DQU.semesterNow()) : sm.value, year: mode === 'year' ? sm.value : (c.year || yearOf(sm.value)) };
      setChoice(c); onChange({ pp: pp.value, stream: s, sem: sm.value, year: sm.value });
    }
    fillStreams();
    pp.addEventListener('change', function () { fillStreams(); changed(); });
    st.addEventListener('change', changed); sm.addEventListener('change', changed);
    changed();
  }




  /* the stream chooser: nothing is chosen when the page opens; the semester or year comes from the files loaded */
  var FOLDER = { 'ArchB': '01 Architecture Plan (B)', 'ArchC': '02 Architecture (M&F) Plan (C)', 'IntA': '03 Interior Design Plan (A)', 'IntB': '04 Interior Design Plan (B)' };
  function folderOf(pp, no) { return 'Stream Reviews › Stream ' + two(no) + ' › ' + FOLDER[PLAN[pp]]; }
  function pick(box, D, onChange) {
    box.innerHTML = '<div class="pick two"><div class="f"><label for="cPP">Program and plan <span class="req">*</span></label><select id="cPP"><option value="">Choose…</option></select></div>' +
      '<div class="f"><label for="cST">Stream <span class="req">*</span></label><select id="cST" disabled><option value="">Choose the program and plan first</option></select></div></div>' +
      '<div class="team" id="cTeam"></div>';
    var pp = box.querySelector('#cPP'), st = box.querySelector('#cST'), team = box.querySelector('#cTeam');
    D.plans.forEach(function (p) { var o = document.createElement('option'); o.value = p.pp; o.textContent = p.pp; pp.appendChild(o); });
    function fillStreams() {
      st.innerHTML = '';
      var o0 = document.createElement('option'); o0.value = ''; o0.textContent = pp.value ? 'Choose…' : 'Choose the program and plan first'; st.appendChild(o0);
      st.disabled = !pp.value; if (!pp.value) return;
      var plan = D.plans.filter(function (p) { return p.pp === pp.value; })[0];
      plan.streams.forEach(function (s) { var o = document.createElement('option'); o.value = s.no; o.textContent = streamLabel(s) + (s.courses.length ? '' : ' (no courses)'); st.appendChild(o); });
    }
    function changed() {
      team.innerHTML = '';
      if (!pp.value || !st.value) { onChange(null); return; }
      var s = findStream(D, pp.value, st.value);
      var a = document.createElement('span'); a.className = 'sv'; a.textContent = 'Supervisor: ' + (s.supervisor || '–'); team.appendChild(a);
      s.reviewers.forEach(function (r) { var b = document.createElement('span'); b.textContent = r; team.appendChild(b); });
      onChange({ pp: pp.value, stream: s });
    }
    pp.value = ''; fillStreams();
    pp.addEventListener('change', function () { fillStreams(); changed(); });
    st.addEventListener('change', changed);
  }
  /* the faculty emails (from the Faculty tab of the course catalog) */
  var FAC = null;
  function faculty() { if (FAC) return Promise.resolve(FAC); return fetch('faculty.json', { cache: 'no-cache' }).then(function (r) { return r.json(); }).then(function (d) { FAC = d; return d; }, function () { FAC = []; return FAC; }); }
  /* the email whose user part holds the instructor's family name, when only one does */
  /* the email of an instructor: the English name in Streams is looked up in faculty.json (its official English name
     "en" and the other spellings "aka", reviewed by the unit on 6 Dec 2026). No guessing from parts of a name. */
  function normName(n) { return String(n || '').toLowerCase().replace(/^\s*(prof|dr|arch|ar|eng|ms|mr|mrs)\b\.?\s*/g, '').replace(/[^a-z]/g, ''); }
  function guessMail(name, list) {
    var parts = String(name || '').split(/\s*[\/+&]\s*/);
    for (var i = 0; i < parts.length; i++) {
      var k = normName(parts[i]); if (!k) continue;
      var hit = list.filter(function (f) { return [f.en].concat(f.aka || []).some(function (x) { return x && normName(x) === k; }); });
      if (hit.length === 1) return hit[0].email;
    }
    return '';
  }

  /* the review forms (Forms 1 to 4) in loaded files, with the entries saved inside them */
  function readForms(files) {
    return expand(files).then(function (fs) {
      fs = fs.filter(function (f) { return /\.docx$/i.test(f.name) && !NAME_RE.test(f.name); });
      return Promise.all(fs.map(function (f) { return readDocx(f).then(function (x) { return x.gen && /^StreamForm[1-4]$/.test(x.type) ? x : null; }, function () { return null; }); }));
    }).then(function (xs) { return xs.filter(Boolean); });
  }
  /* ---------- reading a review folder ---------- */
  function num(v) { var n = parseFloat(String(v || '').replace('%', '').replace(',', '.')); return isNaN(n) ? null : n; }
  /* reads the Course Reports and Form 5 files of a review folder: CLO results, section F, section D, Form 5 actions */
  function readReviewDocs(files0) {
    var errs = [], recs = [];
    return expand(files0).then(function (files) {
      files = files.filter(function (f) { return /\.docx$/i.test(f.name); });
      return Promise.all(files.map(function (f) { return readDocx(f).then(function (x) { return x; }, function (e) { errs.push(e.message); return null; }); }));
    }).then(function (docs) {
      docs.forEach(function (x) {
        if (!x || !x.gen || ['CourseReport', 'FEReport', 'Form5'].indexOf(x.type) < 0) return;
        /* the semester of the folder (the file name the flow gave) wins over the semester inside the file: a trial submission keeps TEST */
        var nm = NAME_RE.exec(x.name);
        var rec = { kind: x.type === 'Form5' ? 'Form5' : 'Report', code: x.stamp[2], sem: nm ? nm[2] : x.stamp[3], sec: x.stamp[4] || '', name: x.name, inst: x.creator || '', coord: '' };
        /* the course coordinator (9 Dec 2026): from the entries saved in the file, else the cover cell "Course Coordinator: …" */
        rec.coord = String((x.data && x.data.st && x.data.st.coord) || '').trim();
        /* the evaluation of the last offering's improvement actions (part D, 9 Dec 2026): true when the report says where they come from
           and every action has its percentage (and a comment below 100%); null for a report made before this part existed */
        rec.prev = (function () { var q = x.data && x.data.st; if (!q || !q.prevSrc || !q.prevSrc.mode) return null; if (q.prevSrc.mode === 'new') return true;
          if (q.prevSrc.mode === 'file' && !q.prevSrc.sem) return false;
          return ((q.rows && q.rows.PREV) || []).filter(function (r) { return String(r[0] || '').trim(); }).every(function (r) { var v = num(r[1]); return v != null && v >= 0 && v <= 100 && (v >= 100 || String(r[2] || '').trim()); }); })();
        if (!rec.coord) (x.tables || []).forEach(function (t) { t.forEach(function (row) { row.forEach(function (c, i) { if (rec.coord) return;
          var m = /^\s*Course Coordinator\s*:?\s*(.*)$/.exec(String(c || '')); if (m) rec.coord = (m[1] || String(row[i + 1] === ':' ? row[i + 2] : row[i + 1] || '')).trim(); }); }); });
        if (rec.kind === 'Report') {
          rec.clo = []; rec.F = []; rec.D = [];
          x.tables.forEach(function (t) {
            t.forEach(function (row) { if (row.length >= 7 && /^[123]\.\d{1,2}$/.test(row[0])) { var a = num(row[5]); if (a != null) rec.clo.push([row[0], a]); } });
            if (t[0] && /^Recommendations?$/i.test(t[0][0]) && /^Actions?$/i.test(t[0][1] || '')) t.forEach(function (row) { if (!/^Recommendations?$/i.test(row[0]) && String(row[0] || row[1] || '').trim() && !/^No improvement actions are needed/.test(row[0])) rec.F.push([row[0], row[1] || '', row[2] || '']); });
            if (t[0] && t[0][0] === 'Action' && /Percentage/.test(t[0][1] || '')) t.slice(1).forEach(function (row) { if (String(row[0] || '').trim()) rec.D.push([row[0], row[1] || '', row[2] || '']); });
          });
        } else {
          rec.acts = []; rec.good = between(x.pars, /^(III|C)\. Good Practice/i, /^(IV|D)\./).filter(function (p) { return !/^One practice from this offering/.test(p); }).join(' ');
          x.tables.forEach(function (t) { if (t[0] && t[0][0] === 'Recommendation' && /Area/.test(t[0][3] || '')) t.slice(1).forEach(function (row) { if (String(row[0] || '').trim() && !/^No improvement actions are needed/.test(row[0])) rec.acts.push([row[0], row[1] || '', row[2] || '', row[3] || '']); }); });
          /* the earlier Form 5 layout (before 1 December 2026): Improvement Action, Justification, Indicator, Priority, Target */
          if (!rec.acts.length) x.tables.forEach(function (t) { if (t[0] && t[0][0] === 'Improvement Action' && /Justification/.test(t[0][1] || '')) t.slice(1).forEach(function (row) { if (String(row[0] || '').trim()) rec.acts.push([row[1] || '', row[0], row[2] || '', '']); }); });
          rec.ov = Object.keys(x.boxes).filter(function (k) { return /^CB:OV:/.test(k) && x.boxes[k].some(Boolean); }).map(function (k) { return k.slice(6); });
        }
        recs.push(rec);
      });
      return { recs: recs, errs: errs };
    });
  }
  function emails() { try { return JSON.parse(localStorage.getItem('dqu_emails') || '{}'); } catch (e) { return {}; } }
  function setEmail(name, mail) { var m = emails(); m[name] = mail; try { localStorage.setItem('dqu_emails', JSON.stringify(m)); } catch (e) { } }
  var SUBMIT = 'https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=pk2wwoeEzEGIA5AyEEinckvXZXjHA-xPhmQnbGfj9h1UOTZLVTJSOExYNk9ZRUc5SEpaR1IxRTkwRy4u';

  /* files chosen by the user: a .zip (for example a OneDrive folder downloaded as one file) is opened and its Word/CSV/Excel files are used */
  function expand(files) {
    return Promise.all([].slice.call(files).map(function (f) {
      if (!/\.zip$/i.test(f.name)) return Promise.resolve([f]);
      return JSZip.loadAsync(f).then(function (z) {
        var out = [];
        z.forEach(function (path, e) {
          var base = path.split('/').pop();
          if (e.dir || !base || /^~\$|^\._/.test(base) || /__MACOSX/.test(path) || !/\.(docx|csv|xlsx|txt)$/i.test(base)) return;
          out.push(e.async('blob').then(function (b) { return new File([b], base, e.date ? { lastModified: e.date.getTime() } : {}); }));
        });
        return Promise.all(out);
      });
    })).then(function (lists) { return [].concat.apply([], lists); });
  }


  /* ---------- the stream's review files (copies and notes made by the submission flow) ----------
     <CODE>_<SEM>_<SEC>_<Label>.docx  copies of Course Reports and Form 5 files
     <CODE>_<SEM>_<SEC>_<Label>.txt   a note for every other submitted file (its content is the submission date)
     <CODE>_<SEM>_Spec.txt            the course specification was copied to the course folder */
  var REVIEW_ROOT = 'https://quedusa-my.sharepoint.com/:f:/g/personal/cap_quality_qu_edu_sa/IgD5m9_Fo6j6QpTJenMGjedIATopHDa7x65igyD5dH6hnaM?e=61L6zr';   /* link to the "Stream Reviews" folder of the Unit's OneDrive (set when the folder is shared) */
  var NAME_RE = /^([A-Z]{2,6}\d{3,4})_(\d{3}|TEST)_(?:(M|F|MF)_)?([A-Za-z0-9]+)\.(docx|xlsx|txt)$/;
  function readPackage(files0) {
    return expand(files0).then(function (files) {
      var pkg = { items: {}, docs: [], n: 0 };
      return Promise.all(files.map(function (f) {
        var m = NAME_RE.exec(f.name); if (!m) { if (/\.docx$/i.test(f.name)) pkg.docs.push(f); return null; }
        var it = { code: m[1], sem: m[2], sec: m[3] || '', label: m[4], date: f.lastModified ? new Date(f.lastModified).toISOString().slice(0, 10) : '' };
        pkg.n++; (pkg.items[it.code] = pkg.items[it.code] || []).push(it);
        if (m[5] === 'docx') pkg.docs.push(f);
        /* <code>_<sem>_<sec>_Instructor.txt: the university email of the instructor who submitted the files (written by the course-files flow) */
        if (m[5] === 'txt' && it.label === 'Instructor') return f.text().then(function (t) { var e = /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/.exec(t); if (e) it.mail = e[0].toLowerCase(); });
        if (m[5] === 'txt') return f.text().then(function (t) { var d = /(\d{4}-\d{2}-\d{2})/.exec(t); if (d) it.date = d[1]; });
        return null;
      })).then(function () { return pkg; });
    });
  }
  /* the emails of the instructors who submitted the files of a course in a semester (one per section) */
  function pkgMails(pkg, code, sem) { var out = []; ((pkg && pkg.items[code]) || []).forEach(function (x) { if (x.sem === sem && x.mail && out.indexOf(x.mail) < 0) out.push(x.mail); }); return out; }
  function pkgStatus(pkg, pp, course, sem) {
    var items = (pkg.items[course.code] || []).filter(function (x) { return x.sem === sem; });
    /* the sections expected (9 Dec 2026): those of the streams file and those that sent files to the review folder; a combined (MF)
       file means that both sections teach the course */
    var plc = /Plan C$/.test(pp), seen = {}; items.forEach(function (x) { if (x.sec === 'MF') { seen.M = seen.F = 1; } else if (x.sec) seen[x.sec] = 1; });
    var secs = plc ? ['M', 'F'].filter(function (s) { return seen[s] || course.secs === s || course.secs === 'MF'; }) : [/^Interior/.test(pp) ? 'F' : 'M'];
    if (plc && !secs.length) secs = [course.secs || 'M'];
    function has(sec, labels) { return items.some(function (x) { return x.sec === sec && labels.indexOf(x.label) >= 0; }); }
    var r = { spec: items.some(function (x) { return x.label === 'Spec'; }), miss: [], last: '' }, NAMES = { fdm: 'First Day Materials', assess: 'Assessment files', act: 'Student Activities', clo: 'CLO Excel', report: 'Course Report', form5: 'Form 5' };
    var need = { fdm: [['FDM']], assess: [['AssessmentRecord'], ['StudentWork']], act: [['Activities']], clo: [['CLO']], report: [['CourseReport', 'FEReport']], form5: [['Form5']] };
    Object.keys(need).forEach(function (k) {
      var ok = true;
      secs.forEach(function (sec) { var all = need[k].every(function (L) { return has(sec, L); }); if (!all) { ok = false; r.miss.push(NAMES[k] + (secs.length > 1 || plc ? ' (' + sec + ')' : '')); } });
      r[k] = ok;
    });
    /* the three combined files, each with its own answer */
    r.both = plc && secs.length === 2;
    if (r.both) [['cReport', ['CourseReport', 'FEReport'], 'Course Report'], ['cClo', ['CLO'], 'CLO Excel'], ['cForm5', ['Form5'], 'Form 5']].forEach(function (x) {
      r[x[0]] = has('MF', x[1]); if (!r[x[0]]) r.miss.push(x[2] + ' (M&F combined)'); });
    if (!r.spec) r.miss.unshift('Course specification');
    items.forEach(function (x) { if (x.date > r.last) r.last = x.date; });
    if (!items.length) r.miss = ['No file submitted'];
    return r;
  }

  global.SR = {
    PLAN: PLAN, AREAS: AREAS, TARGET: TARGET, load: load, two: two, streamLabel: streamLabel, programText: programText, dept: dept, isOther: isOther,
    semName: semName, prevSem: prevSem, semOptions: semOptions, yearOf: yearOf, offered: offered, taught: taught, notListed: notListed, extras: extras, setExtras: setExtras, choice: choice, setChoice: setChoice, findStream: findStream,
    readList: readList, completeness: completeness, readDocx: readDocx, between: between, boxes: boxes, boxesIn: boxesIn, rowBoxes: rowBoxes, fillLines: fillLines,
    make: make, xlsx: xlsx, readForms: readForms, pick: pick, tabGet: tabGet, tabSet: tabSet, preset: preset, folderOf: folderOf, faculty: faculty, guessMail: guessMail, ay: ay, yearPath: yearPath, dueSem: dueSem, similar: similar, today: today, chooser: chooser, expand: expand, readPackage: readPackage, pkgStatus: pkgStatus, pkgMails: pkgMails, pkgMails: pkgMails, REVIEW_ROOT: function () { return REVIEW_ROOT; },
    readReviewDocs: readReviewDocs, emails: emails, setEmail: setEmail, SUBMIT: SUBMIT, num: num
  };
})(window);
