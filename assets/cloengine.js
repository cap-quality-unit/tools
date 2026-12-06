/* CLO assessment engine (Course Report, G.2) – Development and Quality Unit, CAP Qassim.
   Reproduces exactly the formulas of the approved CLO Excel sheet ("CLOs DEG409", graduation-project method):
     total max   BN6        = SUM of the max marks of every CLO block (an item linked to several CLOs counts in each block)
     CLO weight  G6         = (SUM(max marks of the CLO block)*100)/BN6
     student CLO G7         = (SUM(marks of the CLO block)*100)/BN6
     domain SUM  F / M / P  = SUM of the CLO columns of the domain
     TOTAL       Q          = P + M + F   (Values + Skills + Knowledge)
     Average     row 26     = AVERAGEIF(students, ">="&Criteria)
     Met the Criteria row 27 = COUNTIF(students, ">="&Criteria)
     Real Average row 28    = (Average / weight)*100
     Criteria    row 29     = weight*0.6
   Nothing is added or changed. Average and Real Average are null where no student meets the criterion;
   the page, the report and the Excel file then record 0 (IFERROR(...,0) on Average) – user decision 6 Dec 2026. */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.CLOE = factory();
}(this, function () {
  'use strict';
  var CRIT = 0.6;
  function num(v) {
    if (v === null || v === undefined) return null;
    var s = String(v).replace(',', '.').trim();
    if (s === '') return null;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }
  /* Excel SUM: blanks and text are ignored, adds left to right */
  function xsum(list) { var s = 0; for (var i = 0; i < list.length; i++) { var n = num(list[i]); if (n !== null) s += n; } return s; }
  /* the CLO columns in sheet order: Knowledge, Skills, Values; codes like 1.1, 2.3, 3.2 */
  function domains(codes) {
    var D = [{ k: 'K', d: '1', name: 'Knowledge', codes: [] }, { k: 'S', d: '2', name: 'Skills', codes: [] }, { k: 'V', d: '3', name: 'Values', codes: [] }];
    codes.forEach(function (c) { var g = String(c).charAt(0); D.forEach(function (x) { if (x.d === g) x.codes.push(String(c)); }); });
    return D;
  }
  /* items: [{n, max, c:[codes]}] in column order; students: [{name, id, m:[marks by item]}]; codes: CLO codes */
  function compute(items, students, codes) {
    var D = domains(codes), order = [];
    D.forEach(function (x) { order = order.concat(x.codes); });
    var block = {}; order.forEach(function (c) { block[c] = []; });
    items.forEach(function (it, i) { (it.c || []).forEach(function (c) { if (block[c]) block[c].push(i); }); });
    var BN6 = 0; order.forEach(function (c) { BN6 = BN6 + xsum(block[c].map(function (i) { return items[i].max; })); });
    function cloVal(c, marks) { return BN6 ? (xsum(block[c].map(function (i) { return marks[i]; })) * 100) / BN6 : null; }
    var weight = {}; order.forEach(function (c) { weight[c] = cloVal(c, items.map(function (it) { return it.max; })); });
    function domSums(row) { var o = {}; D.forEach(function (x) { o[x.k] = x.codes.length ? xsum(x.codes.map(function (c) { return row[c]; })) : null; }); return o; }
    function total(ds) { return (ds.V || 0) + (ds.S || 0) + (ds.K || 0); } // =P+M+F (an empty cell counts 0)
    var wd = domSums(weight); weight.K = wd.K; weight.S = wd.S; weight.V = wd.V; weight.T = total(wd);
    var rows = students.map(function (s) {
      var r = {}; order.forEach(function (c) { r[c] = cloVal(c, s.m || []); });
      var ds = domSums(r); r.K = ds.K; r.S = ds.S; r.V = ds.V; r.T = total(ds);
      r.BN = xsum(s.m || []); return r;
    });
    var cols = order.concat(D.filter(function (x) { return x.codes.length; }).map(function (x) { return x.k; })).concat(['T']);
    var sum = {};
    cols.forEach(function (c) {
      var w = weight[c], crit = w * CRIT, met = 0, acc = 0;
      rows.forEach(function (r) { var v = r[c]; if (v !== null && v >= crit) { met++; acc += v; } });
      var avg = met ? acc / met : null;
      sum[c] = { weight: w, crit: crit, met: met, avg: avg, real: (avg === null || !w) ? null : (avg / w) * 100 };
    });
    return { order: order, domains: D, block: block, BN6: BN6, weight: weight, rows: rows, sum: sum, cols: cols };
  }

  /* ---------- the CLO Excel file: the same layout and formulas as the approved sheet ---------- */
  function colL(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function xesc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  /* meta: {code, title, program, sem, section ('M'|'F'|'MF'), stamp, sheet}; plos: {code: 'S1'}; cached: false leaves out the cached results */
  function buildXlsx(JSZip, meta, items, students, codes, plos, cached) {
    var R = compute(items, students, codes), D = R.domains, n = students.length;
    var cells = {}, merges = [], widths = {};
    function put(ref, o) { cells[ref] = o; }
    function rowOf(ref) { return +ref.replace(/^[A-Z]+/, ''); }
    var r0 = 6, rS = 7, rE = 6 + n, rAvg = rE + 1, rMet = rE + 2, rReal = rE + 3, rCrit = rE + 4, rPlo = rE + 5;
    // left part: B No. | C St_Name | D St. ID | CLO columns and SUM per domain | TOTAL
    var col = 5, cloCol = {}, domCol = {}, domFirst = {};
    D.forEach(function (x) {
      domFirst[x.k] = col;
      if (x.codes.length) x.codes.forEach(function (c) { cloCol[c] = col++; });
      else col++; // a domain with no CLO keeps one empty column, as in the sheet
      domCol[x.k] = col++;
      merges.push(colL(domFirst[x.k]) + '4:' + colL(domCol[x.k]) + '4');
    });
    var totCol = col++; col++; // TOTAL, then one empty column
    // right part: the items of every CLO block, then TOTAL
    var blk = {}, first = {}; // first: column of the first copy of each item (later copies refer to it)
    R.order.forEach(function (c) {
      var a = col; R.block[c].forEach(function (i) { if (first[i] === undefined) first[i] = col; col++; });
      blk[c] = [a, col - 1];
      if (col - 1 >= a) merges.push(colL(a) + '4:' + colL(col - 1) + '4');
    });
    var bnCol = col, rightA = blk[R.order[0]] ? blk[R.order[0]][0] : bnCol;
    var BN = colL(bnCol) + r0;
    // titles
    put('B3', { s: 'CLOs Assessment', st: 7 }); merges.push('B3:' + colL(totCol) + '3');
    put(colL(rightA) + '3', { s: 'CLOs Grades linked to the Assignments', st: 7 }); merges.push(colL(rightA) + '3:' + colL(bnCol) + '3');
    put('B4', { s: 'Domain', st: 1 }); merges.push('B4:D4');
    put('B5', { s: 'CLOs', st: 1 }); merges.push('B5:D5');
    put('B6', { s: 'No.', st: 1 }); put('C6', { s: 'St_Name', st: 1 }); put('D6', { s: 'St. ID', st: 1 });
    D.forEach(function (x) {
      put(colL(domFirst[x.k]) + '4', { s: x.name, st: 1 });
      for (var k = domFirst[x.k] + 1; k <= domCol[x.k]; k++) put(colL(k) + '4', { s: '', st: 1 });
      if (!x.codes.length) put(colL(domFirst[x.k]) + '5', { s: '-', st: 1 });
      x.codes.forEach(function (c) { put(colL(cloCol[c]) + '5', { s: c, st: 1 }); });
      put(colL(domCol[x.k]) + '5', { s: 'SUM', st: 1 });
    });
    put(colL(totCol) + '4', { s: 'TOTAL', st: 1 }); put(colL(totCol) + '5', { s: '', st: 1 }); merges.push(colL(totCol) + '4:' + colL(totCol) + '5');
    R.order.forEach(function (c) {
      var b = blk[c]; if (b[1] < b[0]) return;
      put(colL(b[0]) + '4', { s: c, st: 1 }); for (var k = b[0] + 1; k <= b[1]; k++) put(colL(k) + '4', { s: '', st: 1 });
      R.block[c].forEach(function (i, j) { put(colL(b[0] + j) + '5', { s: items[i].n, st: 1 }); });
    });
    put(colL(bnCol) + '4', { s: 'TOTAL', st: 1 }); put(colL(bnCol) + '5', { s: '', st: 1 }); merges.push(colL(bnCol) + '4:' + colL(bnCol) + '5');
    function cv(v) { return cached === false ? undefined : v; }
    // row 6 (max marks and weights) and the student rows
    function rowCells(r, marks, val, isMax) {
      R.order.forEach(function (c) {
        var b = blk[c];
        R.block[c].forEach(function (i, j) {
          var ref = colL(b[0] + j) + r, m = num(marks[i]);
          if (b[0] + j === first[i] || isMax) put(ref, m === null ? { st: 5 } : { n: m, st: 5 });
          else put(ref, { f: colL(first[i]) + r, n: cv(m === null ? 0 : m), st: 5 });
        });
      });
      put(colL(bnCol) + r, { f: 'SUM(' + colL(rightA) + r + ':' + colL(bnCol - 1) + r + ')', n: cv(isMax ? R.BN6 : val.BN), st: isMax ? 8 : 2 });
      R.order.forEach(function (c) {
        var b = blk[c], rng = b[1] >= b[0] ? colL(b[0]) + r + ':' + colL(b[1]) + r : null;
        put(colL(cloCol[c]) + r, { f: rng ? '(SUM(' + rng + ')*100)/' + BN : '0', n: cv(val[c]), st: isMax ? 8 : 2 });
      });
      D.forEach(function (x) {
        if (x.codes.length) put(colL(domCol[x.k]) + r, { f: 'SUM(' + colL(cloCol[x.codes[0]]) + r + ':' + colL(cloCol[x.codes[x.codes.length - 1]]) + r + ')', n: cv(val[x.k]), st: isMax ? 8 : 2 });
        else { put(colL(domFirst[x.k]) + r, { st: 2 }); put(colL(domCol[x.k]) + r, { st: 2 }); }
      });
      put(colL(totCol) + r, { f: colL(domCol.V) + r + '+' + colL(domCol.S) + r + '+' + colL(domCol.K) + r, n: cv(val.T), st: isMax ? 8 : 2 });
    }
    rowCells(r0, items.map(function (it) { return it.max; }), R.weight, true);
    students.forEach(function (s, i) {
      var r = rS + i;
      put('B' + r, { n: i + 1, st: 5 }); put('C' + r, { s: s.name || '', st: 3 }); put('D' + r, num(s.id) !== null && /^\d+$/.test(String(s.id).trim()) ? { n: +s.id, st: 5 } : { s: s.id || '', st: 5 });
      rowCells(r, s.m || [], R.rows[i], false);
    });
    // summary rows
    put('D' + rAvg, { s: 'Average', st: 4 }); put('D' + rMet, { s: 'Met the Criteria', st: 4 }); put('D' + rReal, { s: 'Real Average', st: 4 }); put('D' + rCrit, { s: 'Criteria', st: 4 });
    ['B', 'C'].forEach(function (L) { for (var r = rAvg; r <= rCrit; r++) put(L + r, { s: '', st: 4 }); });
    merges.push('B' + rAvg + ':C' + rCrit);
    put('B' + rPlo, { s: 'PLOs', st: 1 }); put('C' + rPlo, { s: '', st: 1 }); put('D' + rPlo, { s: '', st: 1 }); merges.push('B' + rPlo + ':D' + rPlo);
    function err() { return { e: '#DIV/0!' }; }
    R.cols.forEach(function (c) {
      var L = c.length > 1 ? colL(cloCol[c]) : (c === 'T' ? colL(totCol) : colL(domCol[c])), rg = L + rS + ':' + L + rE, S = R.sum[c];
      var avg = { n: S.met ? S.avg : 0 }, real = S.real === null ? (S.met ? err() : { n: 0 }) : { n: S.real }; // no student met the criterion: 0 (decided 6 Dec)
      put(L + rAvg, merge({ f: 'IFERROR(AVERAGEIF(' + rg + ',">"&"="&' + L + rCrit + ',' + rg + '),0)', st: 2 }, avg));
      put(L + rMet, { f: 'COUNTIF(' + rg + ',">"&"="&' + L + rCrit + ')', n: cv(S.met), st: 5 });
      put(L + rReal, merge({ f: '(' + L + rAvg + '/' + L + r0 + ')*100', st: 6 }, real));
      put(L + rCrit, { f: '(' + L + r0 + '*0.6)', n: cv(S.crit), st: 2 });
    });
    function merge(a, b) { if (cached === false) return a; for (var k in b) a[k] = b[k]; return a; }
    D.forEach(function (x) {
      x.codes.forEach(function (c) { put(colL(cloCol[c]) + rPlo, { s: (plos && plos[c]) || '', st: 1 }); });
      put(colL(domCol[x.k]) + rPlo, { s: '-', st: 1 }); if (!x.codes.length) put(colL(domFirst[x.k]) + rPlo, { s: '-', st: 1 });
    });
    put(colL(totCol) + rPlo, { s: '-', st: 1 });
    // the direct and indirect comparison, as at the side of the approved sheet (Direct = Real Average / 20)
    if (meta.ind) {
      var r1 = rPlo + 2, lv = meta.levels || null;
      put('D' + r1, { s: 'Code', st: 1 }); put('D' + (r1 + 1), { s: 'Direct Assessment', st: 4 });
      if (lv) put('D' + (r1 + 2), { s: 'Direct level', st: 4 });
      var ri = lv ? r1 + 3 : r1 + 2; put('D' + ri, { s: 'Indirect Assessment', st: 4 }); if (lv) put('D' + (ri + 1), { s: 'Indirect level', st: 4 });
      R.order.forEach(function (c) {
        var L = colL(cloCol[c]), S = R.sum[c], real = S.met ? S.real : 0, iv = num(meta.ind[c]);
        put(L + r1, { s: c, st: 1 });
        put(L + (r1 + 1), { f: L + rReal + '/20', n: cv(real / 20), st: 2 });
        if (lv) put(L + (r1 + 2), { s: lv(real / 20), st: 9 });
        put(L + ri, iv === null ? { st: 2 } : { n: iv, st: 2 });
        if (lv) put(L + (ri + 1), { s: iv === null ? '' : lv(iv), st: 9 });
      });
    }
    // sheet XML
    var byRow = {};
    Object.keys(cells).forEach(function (ref) { var r = rowOf(ref); (byRow[r] = byRow[r] || []).push(ref); });
    function cnum(ref) { var L = ref.replace(/\d+$/, ''), n = 0; for (var i = 0; i < L.length; i++) n = n * 26 + (L.charCodeAt(i) - 64); return n; }
    var sd = '';
    Object.keys(byRow).map(Number).sort(function (a, b) { return a - b; }).forEach(function (r) {
      var ht = r === 5 ? ' ht="42" customHeight="1"' : '';
      sd += '<row r="' + r + '"' + ht + '>';
      byRow[r].sort(function (a, b) { return cnum(a) - cnum(b); }).forEach(function (ref) {
        var o = cells[ref], s = o.st ? ' s="' + o.st + '"' : '';
        if (o.f !== undefined) {
          if (o.e) sd += '<c r="' + ref + '"' + s + ' t="e"><f>' + xesc(o.f) + '</f><v>' + o.e + '</v></c>';
          else sd += '<c r="' + ref + '"' + s + '><f>' + xesc(o.f) + '</f>' + (o.n === undefined || o.n === null ? '' : '<v>' + o.n + '</v>') + '</c>';
        } else if (o.s !== undefined) sd += '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + xesc(o.s) + '</t></is></c>';
        else if (o.n !== undefined) sd += '<c r="' + ref + '"' + s + '><v>' + o.n + '</v></c>';
        else sd += '<c r="' + ref + '"' + s + '/>';
      });
      sd += '</row>';
    });
    var cw = '<cols><col min="1" max="1" width="2" customWidth="1"/><col min="2" max="2" width="5" customWidth="1"/><col min="3" max="3" width="34" customWidth="1"/><col min="4" max="4" width="13" customWidth="1"/>' +
      '<col min="5" max="' + totCol + '" width="9" customWidth="1"/><col min="' + (totCol + 1) + '" max="' + (totCol + 1) + '" width="3" customWidth="1"/>' +
      '<col min="' + (totCol + 2) + '" max="' + bnCol + '" width="8" customWidth="1"/></cols>';
    var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" zoomScale="85"><pane xSplit="4" ySplit="6" topLeftCell="E7" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>' + cw +
      '<sheetData>' + sd + '</sheetData><mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' +
      // as in the approved sheet: TOTAL of every student red below the criterion, green from it
      '<conditionalFormatting sqref="' + colL(totCol) + rS + ':' + colL(totCol) + rE + '"><cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>$' + colL(totCol) + '$' + rCrit + '</formula></cfRule><cfRule type="cellIs" dxfId="1" priority="2" operator="greaterThanOrEqual"><formula>$' + colL(totCol) + '$' + rCrit + '</formula></cfRule></conditionalFormatting>' +
      '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>';
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts>' +
      '<fonts count="4"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font><font><b/><sz val="13"/><color rgb="FF4C3D8E"/><name val="Arial"/></font></fonts>' +
      '<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF4C3D8E"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="10">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" readingOrder="2"/></xf>' +
      '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="164" fontId="2" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
      '<xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="2"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf><dxf><fill><patternFill><bgColor rgb="FFD8E4BC"/></patternFill></fill></dxf></dxfs></styleSheet>';
    var sheetName = xesc((meta.sheet || ('CLOs ' + meta.code)).slice(0, 31));
    var z = new JSZip();
    z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>');
    z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
    z.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets><sheet name="' + sheetName + '" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">\'' + sheetName.replace(/'/g, "''") + '\'!$B$3:$' + colL(totCol) + '$' + (meta.ind ? rPlo + (meta.levels ? 6 : 4) : rPlo) + '</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
    z.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file('xl/worksheets/sheet1.xml', sheet);
    z.file('xl/styles.xml', styles);
    var title = [meta.stamp || 'DQU-GEN-v1', 'CLO', meta.code, meta.sem, meta.section].join(' | '); // type 'CLO' = the label of the CLO Excel box in the submission flow
    z.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + xesc(title) + '</dc:title><dc:subject>' + xesc('CLO assessment – ' + meta.code + ' ' + (meta.title || '')) + '</dc:subject><cp:keywords>' + xesc(title.split(' | ').join(';')) + '</cp:keywords><dc:description>Generated by the Development and Quality Unit generators, College of Architecture and Planning, Qassim University.</dc:description></cp:coreProperties>');
    return z;
  }
  return { compute: compute, num: num, domains: domains, CRIT: CRIT, buildXlsx: buildXlsx, colL: colL };
}));
