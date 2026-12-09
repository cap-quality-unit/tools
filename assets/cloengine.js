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
  /* the CLO Excel file (section and combined) is protected as the Word files are (owner 9 Dec 2026): the sheet cannot be edited and
     the workbook structure is locked, with the Unit's password (only its salted SHA-512 form is here, taken from a sample file the
     Unit protected in Excel) */
  var PROT_SHEET = '<sheetProtection algorithmName="SHA-512" hashValue="F2olXeBNShZD1Kb/F4P7tAACDIJCqJ7tbeJoeMq66VG8ZX2jKPbVEI6+38w3tdnpJ0Ij3arn4Mo8yJp/tWEATw==" saltValue="FW1Eg7Vqg37kA/IfWn6XGA==" spinCount="100000" sheet="1" objects="1" scenarios="1"/>';
  var PROT_BOOK = '<workbookProtection workbookAlgorithmName="SHA-512" workbookHashValue="b1X42dCjFz0FahuD+cHb2TYh/Ula7F27Kk5D96u7u1VC6GgBOW/acYp+Y2fXu6T/uE2SPqkR6332PsS8YT7k3A==" workbookSaltValue="+1eZplxIMN1OL32ka3OiNw==" workbookSpinCount="100000" lockStructure="1"/>';
  var CRIT = 0.6;
  function num(v) {
    if (v === null || v === undefined) return null;
    var s = String(v).replace(',', '.').trim();
    if (s === '') return null;
    var n = Number(s);
    return isFinite(n) ? n : null;
  }
  /* Excel compares numbers to 15 significant digits (=0.1+0.2=0.3 is TRUE): a student exactly on the criterion meets it
     even when the sums differ in the last binary digit (e.g. a TOTAL of 100.00000000000001 gives a criterion of 60.000000000000014) */
  function ge(a, b) { return a >= b || Math.abs(a - b) <= 1e-13 * Math.max(1, Math.abs(a), Math.abs(b)); }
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
      rows.forEach(function (r) { var v = r[c]; if (v !== null && ge(v, crit)) { met++; acc += v; } });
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
    // combined Plan C file (owner 7 Dec): the level of each section and their mean, which is the CLO level of the combined report
    var rMean = 0;
    if (meta.mf) {
      var rM = rPlo + 2; rMean = rM + 2;
      [['Real Average – male section (M)', rM], ['Real Average – female section (F)', rM + 1], ['CLO level (mean of M and F)', rMean]].forEach(function (x) {
        put('B' + x[1], { s: x[0], st: 4 }); put('C' + x[1], { s: '', st: 4 }); put('D' + x[1], { s: '', st: 4 }); merges.push('B' + x[1] + ':D' + x[1]); });
      R.order.forEach(function (c) {
        var L = colL(cloCol[c]), m = num(meta.mf.M[c]), f = num(meta.mf.F[c]);
        put(L + rM, m === null ? { st: 2 } : { n: m, st: 2 }); put(L + (rM + 1), f === null ? { st: 2 } : { n: f, st: 2 });
        put(L + rMean, { f: 'AVERAGE(' + L + rM + ':' + L + (rM + 1) + ')', n: cv(m !== null && f !== null ? (m + f) / 2 : (m !== null ? m : f)), st: 6 });
      });
    }
    // the direct and indirect comparison, as at the side of the approved sheet (Direct = Real Average / 20; combined file: the mean of M and F / 20)
    if (meta.ind) {
      var r1 = (rMean || rPlo) + 2, lv = meta.levels || null;
      put('D' + r1, { s: 'Code', st: 1 }); put('D' + (r1 + 1), { s: 'Direct Assessment', st: 4 });
      if (lv) put('D' + (r1 + 2), { s: 'Direct level', st: 4 });
      var ri = lv ? r1 + 3 : r1 + 2; put('D' + ri, { s: 'Indirect Assessment', st: 4 }); if (lv) put('D' + (ri + 1), { s: 'Indirect level', st: 4 });
      R.order.forEach(function (c) {
        var L = colL(cloCol[c]), S = R.sum[c], real = S.met ? S.real : 0, iv = num(meta.ind[c]);
        if (rMean) { var mm = num(meta.mf.M[c]), ff = num(meta.mf.F[c]); real = mm !== null && ff !== null ? (mm + ff) / 2 : (mm !== null ? mm : (ff || 0)); }
        put(L + r1, { s: c, st: 1 });
        put(L + (r1 + 1), { f: L + (rMean || rReal) + '/20', n: cv(real / 20), st: 2 });
        if (lv) put(L + (r1 + 2), { s: lv(real / 20), st: 9 });
        put(L + ri, iv === null ? { st: 2 } : { n: iv, st: 2 });
        if (lv) put(L + (ri + 1), { s: iv === null ? '' : lv(iv), st: 9 });
      });
    }
    // bonus marks (not linked to any CLO): kept for the record beside the sheet, outside every formula
    var bonusA = 0, bonusB = 0;
    if (meta.bonus && meta.bonus.items && meta.bonus.items.length) {
      bonusA = bnCol + 2; bonusB = bonusA + meta.bonus.items.length - 1;
      put(colL(bonusA) + '3', { s: meta.bonus.items.some(function (b) { return b.nc; }) ? 'Marks not in any CLO' : 'Bonus marks', st: 7 }); merges.push(colL(bonusA) + '3:' + colL(Math.max(bonusB, bonusA + 1)) + '3');
      put(colL(bonusA) + '4', { s: 'Not counted in any CLO', st: 1 }); for (var k2 = bonusA + 1; k2 <= bonusB; k2++) put(colL(k2) + '4', { s: '', st: 1 });
      if (bonusB > bonusA) merges.push(colL(bonusA) + '4:' + colL(bonusB) + '4');
      meta.bonus.items.forEach(function (b, j) {
        var L = colL(bonusA + j), mx = num(b.max);
        put(L + '5', { s: b.n + (b.nc ? '' : (meta.bonus.items.some(function (q) { return q.nc; }) ? ' (bonus)' : '')), st: 1 }); put(L + r0, mx === null ? { st: 8 } : { n: mx, st: 8 });
        students.forEach(function (s0, i) { var v = num((meta.bonus.marks[i] || [])[j]); put(L + (rS + i), v === null ? { st: 5 } : { n: v, st: 5 }); });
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
      '<col min="' + (totCol + 2) + '" max="' + bnCol + '" width="8" customWidth="1"/>' +
      (bonusA ? '<col min="' + (bnCol + 1) + '" max="' + (bnCol + 1) + '" width="3" customWidth="1"/><col min="' + bonusA + '" max="' + bonusB + '" width="11" customWidth="1"/>' : '') + '</cols>';
    var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView workbookViewId="0" zoomScale="85"><pane xSplit="4" ySplit="6" topLeftCell="E7" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>' + cw +
      '<sheetData>' + sd + '</sheetData>' + PROT_SHEET + '<mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' +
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
    z.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + PROT_BOOK + '<bookViews><workbookView/></bookViews><sheets><sheet name="' + sheetName + '" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">\'' + sheetName.replace(/'/g, "''") + '\'!$B$3:$' + colL(totCol) + '$' + (meta.ind ? rPlo + (meta.levels ? 6 : 4) : rPlo) + '</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>');
    z.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file('xl/worksheets/sheet1.xml', sheet);
    z.file('xl/styles.xml', styles);
    var title = [meta.stamp || 'DQU-GEN-v1', 'CLO', meta.code, meta.sem, meta.section].join(' | '); // type 'CLO' = the label of the CLO Excel box in the submission flow
    z.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + xesc(title) + '</dc:title><dc:subject>' + xesc('CLO assessment – ' + meta.code + ' ' + (meta.title || '')) + '</dc:subject><cp:keywords>' + xesc(title.split(' | ').join(';')) + '</cp:keywords><dc:description>Generated by the Development and Quality Unit generators, College of Architecture and Planning, Qassim University.</dc:description></cp:coreProperties>');
    return z;
  }
  /* ---------- the marks sheet: the instructor fills it in Excel and uploads it back to the page ----------
     row 3: the stage of a split item (parts) | row 4: item names | row 5: max marks | row 6: CLOs | students from row 7.
     Excel refuses a mark outside 0 – max (data validation); headers are locked (sheet protection without a password). */
  var MK = { head: 4, max: 5, clo: 6, first: 7 };
  function buildMarksXlsx(JSZip, meta, items, students) {
    var n = items.length, last = 3 + n, rows = Math.max(200, students.length + 50), rEnd = MK.first + rows - 1;
    var sd = '', merges = [];
    function c(ref, o) {
      var s = o.st ? ' s="' + o.st + '"' : '';
      if (o.s !== undefined) return '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + xesc(o.s) + '</t></is></c>';
      if (o.n !== undefined && o.n !== null) return '<c r="' + ref + '"' + s + '><v>' + o.n + '</v></c>';
      return '<c r="' + ref + '"' + s + '/>';
    }
    sd += '<row r="1">' + c('A1', { s: meta.title, st: 1 }) + '</row>';
    sd += '<row r="2">' + c('A2', { s: 'Fill in the white cells only: student name, university ID and the mark of every item (0 when the student got no mark). Excel refuses a mark outside 0 – max. Save, then upload this file on the Course Report page.', st: 2 }) + '</row>';
    var r3 = '';
    function gkey(it) { return it && it.p ? it.p.n + '|' + it.p.max : null; }
    items.forEach(function (it, i) {
      var key = gkey(it), L = colL(4 + i);
      if (!key) return;
      if (key !== gkey(items[i - 1])) { r3 += c(L + '3', { s: it.p.n + (num(it.p.max) !== null ? ' (' + it.p.max + ')' : ''), st: 9 }); var j = i; while (gkey(items[j + 1]) === key) j++; if (j > i) merges.push(L + '3:' + colL(4 + j) + '3'); }
      else r3 += c(L + '3', { s: '', st: 9 });
    });
    if (r3) sd += '<row r="3" ht="18" customHeight="1">' + r3 + '</row>';
    var h = c('A4', { s: 'No.', st: 3 }) + c('B4', { s: 'Student name', st: 3 }) + c('C4', { s: 'University ID', st: 3 });
    var mx = c('A5', { s: '', st: 4 }) + c('B5', { s: 'Max mark', st: 4 }) + c('C5', { s: '', st: 4 });
    var cl = c('A6', { s: '', st: 4 }) + c('B6', { s: 'CLOs measured', st: 4 }) + c('C6', { s: '', st: 4 });
    items.forEach(function (it, i) {
      var L = colL(4 + i);
      h += c(L + '4', { s: it.n, st: it.b ? 10 : 3 }); mx += c(L + '5', { n: num(it.max), st: 5 });
      cl += c(L + '6', { s: it.b ? 'Bonus – not in any CLO' : (it.nc ? 'Not in any CLO' : (it.c || []).join(', ')), st: 6 });
    });
    sd += '<row r="4" ht="30" customHeight="1">' + h + '</row><row r="5">' + mx + '</row><row r="6" ht="24" customHeight="1">' + cl + '</row>';
    for (var k = 0; k < rows; k++) {
      var r = MK.first + k, s = students[k] || null, line = c('A' + r, { n: k + 1, st: 7 });
      var id = s ? String(s.id == null ? '' : s.id).trim() : '';
      line += c('B' + r, s && s.name ? { s: s.name, st: 8 } : { st: 8 });
      line += /^\d+$/.test(id) ? c('C' + r, { n: id, st: 8 }) : c('C' + r, id ? { s: id, st: 8 } : { st: 8 });
      items.forEach(function (it, i) { var v = s ? num((s.m || [])[i]) : null; line += c(colL(4 + i) + r, v === null ? { st: 8 } : { n: v, st: 8 }); });
      sd += '<row r="' + r + '">' + line + '</row>';
    }
    var dv = items.map(function (it, i) {
      var L = colL(4 + i), m = num(it.max);
      return '<dataValidation type="decimal" operator="between" allowBlank="1" showErrorMessage="1" errorTitle="Mark out of range" error="' + xesc('Enter a number from 0 to ' + m + ' (the max mark of ' + it.n + ').') + '" sqref="' + L + MK.first + ':' + L + rEnd + '"><formula1>0</formula1><formula2>' + m + '</formula2></dataValidation>';
    }).join('');
    var cols = '<cols><col min="1" max="1" width="5" customWidth="1"/><col min="2" max="2" width="34" customWidth="1"/><col min="3" max="3" width="14" customWidth="1"/>' + (n ? '<col min="4" max="' + last + '" width="10" customWidth="1"/>' : '') + '</cols>';
    var sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheetViews><sheetView workbookViewId="0"><pane xSplit="3" ySplit="6" topLeftCell="D7" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>' + cols +
      '<sheetData>' + sd + '</sheetData>' +
      '<sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" formatRows="0" insertColumns="0" insertRows="0" deleteRows="0" sort="0" autoFilter="0"/>' +
      (merges.length ? '<mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' : '') +
      (dv ? '<dataValidations count="' + items.length + '">' + dv + '</dataValidations>' : '') +
      '<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/></worksheet>';
    var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="7"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="13"/><color rgb="FF4C3D8E"/><name val="Calibri"/></font><font><i/><sz val="10"/><color rgb="FF555555"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font><font><sz val="8"/><color rgb="FF555555"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FF4C3D8E"/><name val="Calibri"/></font></fonts>' +
      '<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF4C3D8E"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFC9A227"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8E4F3"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFBFBFBF"/></left><right style="thin"><color rgb="FFBFBFBF"/></right><top style="thin"><color rgb="FFBFBFBF"/></top><bottom style="thin"><color rgb="FFBFBFBF"/></bottom><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="11">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
      '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
      '<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
      '<xf numFmtId="0" fontId="4" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
      '<xf numFmtId="0" fontId="5" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyProtection="1"><protection locked="0"/></xf>' +
      '<xf numFmtId="0" fontId="6" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    var z = new JSZip();
    z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>');
    z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
    z.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets><sheet name="Marks" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>');
    z.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file('xl/worksheets/sheet1.xml', sheet);
    z.file('xl/styles.xml', styles);
    z.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + xesc('DQU-MARKS | ' + meta.code + ' | ' + meta.sem) + '</dc:title><dc:creator>Development and Quality Unit</dc:creator></cp:coreProperties>');
    return z;
  }
  /* reads the first sheet of any .xlsx (the marks sheet after Excel saved it): returns {cells: {A1: 'text'}} with numbers as text */
  function readXlsxCells(JSZip, data, parse) {
    return JSZip.loadAsync(data).then(function (z) {
      var wb = z.file('xl/workbook.xml'), rl = z.file('xl/_rels/workbook.xml.rels');
      if (!wb || !rl) throw new Error('not an Excel workbook');
      return Promise.all([wb.async('string'), rl.async('string'), z.file('xl/sharedStrings.xml') ? z.file('xl/sharedStrings.xml').async('string') : Promise.resolve('')]).then(function (a) {
        var W = parse(a[0]), Rl = parse(a[1]);
        function els(doc, name) { return [].slice.call(doc.getElementsByTagNameNS('*', name)); }
        var sh = els(W, 'sheet'), pick = sh.filter(function (x) { return x.getAttribute('name') === 'Marks'; })[0] || sh[0];
        if (!pick) throw new Error('no sheet');
        var rid = pick.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || pick.getAttribute('r:id');
        var rel = els(Rl, 'Relationship').filter(function (x) { return x.getAttribute('Id') === rid; })[0];
        var tgt = rel.getAttribute('Target').replace(/^\//, ''); if (!/^xl\//.test(tgt)) tgt = 'xl/' + tgt;
        var SS = a[2] ? els(parse(a[2]), 'si').map(function (si) { return els(si, 't').map(function (t) { return t.textContent; }).join(''); }) : [];
        return z.file(tgt).async('string').then(function (x) {
          var D = parse(x), out = {};
          els(D, 'c').forEach(function (c) {
            var ref = c.getAttribute('r'), t = c.getAttribute('t'), v = els(c, 'v')[0], val = '';
            if (t === 'inlineStr') val = els(c, 't').map(function (q) { return q.textContent; }).join('');
            else if (t === 's') val = v ? (SS[+v.textContent] || '') : '';
            else if (v) { val = v.textContent; if (t !== 'str' && t !== 'e' && t !== 'b' && isFinite(+val)) val = String(+(+val).toPrecision(12)); }
            if (String(val).trim() !== '') out[ref] = String(val).trim();
          });
          return { cells: out };
        });
      });
    });
  }
  /* checks the marks sheet against the items on the page; returns {students, errors} */
  /* checks the marks sheet against the items on the page; returns {students, errors, notes}.
     Tolerant of what instructors often do in Excel: extra columns of their own (a total, notes) anywhere, rows inserted
     or deleted between students, empty rows, sorting, formulas (their saved values are read), rows added above the table.
     Not tolerated: renaming, deleting or reordering the item columns, or changing a max mark – the sheet then no longer
     matches the items on the page. */
  function readMarks(cells, items) {
    var errors = [], notes = [], students = [], grid = {}, lastR = 0, lastC = 0;
    function cn(L) { var n = 0; for (var i = 0; i < L.length; i++) n = n * 26 + (L.charCodeAt(i) - 64); return n; }
    Object.keys(cells).forEach(function (ref) { var m = /^([A-Z]+)(\d+)$/.exec(ref); if (!m) return; var c = cn(m[1]), r = +m[2]; (grid[r] = grid[r] || {})[c] = cells[ref]; if (r > lastR) lastR = r; if (c > lastC) lastC = c; });
    function g(r, c) { return grid[r] && grid[r][c] !== undefined ? String(grid[r][c]).trim() : ''; }
    var LAYOUT = 'Download the marks sheet again from the page and copy your marks into it.';
    var maxR = 0, labC = 0;
    for (var r0 = 1; r0 <= Math.min(lastR, 40) && !maxR; r0++) for (var c0 = 1; c0 <= lastC; c0++) if (g(r0, c0) === 'Max mark') { maxR = r0; labC = c0; break; }
    if (!maxR) return { students: [], errors: ['This is not the marks sheet made on this page (the row “Max mark” was not found). ' + LAYOUT], notes: [], layout: true };
    var hr = maxR - 1, nameC = 0, idC = 0;
    for (var c1 = 1; c1 <= lastC; c1++) { if (g(hr, c1) === 'Student name' && !nameC) nameC = c1; if (g(hr, c1) === 'University ID' && !idC) idC = c1; }
    if (!nameC || !idC) return { students: [], errors: ['The columns “Student name” and “University ID” were not found. Do not rename the headers. ' + LAYOUT], notes: [], layout: true };
    var col = [], at = Math.max(nameC, idC) + 1, missing = [];
    items.forEach(function (it) {
      var found = 0;
      for (var c = at; c <= lastC; c++) if (g(hr, c) === String(it.n).trim() && num(g(maxR, c)) === num(it.max)) { found = c; break; }
      if (found) { col.push(found); at = found + 1; } else { col.push(0); missing.push(it.n + ' (' + it.max + ')'); }
    });
    if (missing.length) return { students: [], errors: ['These items of the page were not found in the file, in this order, with the same name and max mark: ' + missing.join(', ') + '. Item columns must not be renamed, deleted or moved, and max marks must not be changed. ' + LAYOUT], notes: [], layout: true };
    var start = g(maxR + 1, labC) === 'CLOs measured' ? maxR + 2 : maxR + 1;
    for (var r = start; r <= lastR; r++) {
      var name = g(r, nameC), id = g(r, idC), m = col.map(function (c) { return g(r, c); });
      if (!name && !id) { if (m.some(function (x) { return x !== ''; })) notes.push('Row ' + r + ' has marks but no name and no university ID, so it was left out (for example a total row).'); continue; }
      if (!name) errors.push('Row ' + r + ', column ' + colL(nameC) + ': the student name is empty.');
      if (!id) errors.push('Row ' + r + ', column ' + colL(idC) + ': the university ID is empty.');
      m.forEach(function (v, i) {
        var it = items[i], x = num(v), mx = num(it.max), L = colL(col[i]);
        if (v === '') errors.push('Row ' + r + ', column ' + L + ' (' + it.n + '): the mark is empty. Enter 0 where the student got no mark.');
        else if (x === null) errors.push('Row ' + r + ', column ' + L + ' (' + it.n + '): “' + v + '” is not a number.');
        else if (x < 0 || (mx !== null && x > mx)) errors.push('Row ' + r + ', column ' + L + ' (' + it.n + '): ' + v + ' is outside 0 – ' + mx + '.');
      });
      students.push({ name: name, id: id, m: m.map(function (v) { return v === '' ? '' : String(num(v) === null ? v : num(v)); }) });
    }
    var ids = {}; students.forEach(function (s0) { ids[s0.id] = (ids[s0.id] || 0) + 1; });
    Object.keys(ids).forEach(function (k) { if (k && ids[k] > 1) errors.push('The university ID ' + k + ' appears ' + ids[k] + ' times.'); });
    if (!students.length) errors.push('The file has no students. Fill in the rows under the table header.');
    return { students: students, errors: errors, notes: notes };
  }
  return { compute: compute, num: num, domains: domains, CRIT: CRIT, buildXlsx: buildXlsx, colL: colL, buildMarksXlsx: buildMarksXlsx, readXlsxCells: readXlsxCells, readMarks: readMarks };
}));
