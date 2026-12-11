/* Plan PDF reader for DLS Fixer.
   Reads ODOT plan "long line" subsummary tables and returns plan-limit rows
   [county, route, fromSLM, toSLM, fromDesc, toDesc] for the review screen.
   Layouts supported: D4 (260035 style), 642 long line (112698 style),
   D6 county subsummary (112268 style), D11 fast dry quantities (250450 style). */
(function (root) {
  'use strict';
  var CODES = { ADAMS:'ADA',ALLEN:'ALL',ASHLAND:'ASD',ASHTABULA:'ATB',ATHENS:'ATH',AUGLAIZE:'AUG',BELMONT:'BEL',BROWN:'BRO',BUTLER:'BUT',CARROLL:'CAR',CHAMPAIGN:'CHP',CLARK:'CLA',CLERMONT:'CLE',CLINTON:'CLI',COLUMBIANA:'COL',COSHOCTON:'COS',CRAWFORD:'CRA',CUYAHOGA:'CUY',DARKE:'DAR',DEFIANCE:'DEF',DELAWARE:'DEL',ERIE:'ERI',FAIRFIELD:'FAI',FAYETTE:'FAY',FRANKLIN:'FRA',FULTON:'FUL',GALLIA:'GAL',GEAUGA:'GEA',GREENE:'GRE',GUERNSEY:'GUE',HAMILTON:'HAM',HANCOCK:'HAN',HARDIN:'HAR',HARRISON:'HAS',HENRY:'HEN',HIGHLAND:'HIG',HOCKING:'HOC',HOLMES:'HOL',HURON:'HUR',JACKSON:'JAC',JEFFERSON:'JEF',KNOX:'KNO',LAKE:'LAK',LAWRENCE:'LAW',LICKING:'LIC',LOGAN:'LOG',LORAIN:'LOR',LUCAS:'LUC',MADISON:'MAD',MAHONING:'MAH',MARION:'MAR',MEDINA:'MED',MEIGS:'MEG',MERCER:'MER',MIAMI:'MIA',MONROE:'MOE',MONTGOMERY:'MOT',MORGAN:'MRG',MORROW:'MRW',MUSKINGUM:'MUS',NOBLE:'NOB',OTTAWA:'OTT',PAULDING:'PAU',PERRY:'PER',PICKAWAY:'PIC',PIKE:'PIK',PORTAGE:'POR',PREBLE:'PRE',PUTNAM:'PUT',RICHLAND:'RIC',ROSS:'ROS',SANDUSKY:'SAN',SCIOTO:'SCI',SENECA:'SEN',SHELBY:'SHE',STARK:'STA',SUMMIT:'SUM',TRUMBULL:'TRU',TUSCARAWAS:'TUS',UNION:'UNI','VAN WERT':'VAN',VINTON:'VIN',WARREN:'WAR',WASHINGTON:'WAS',WAYNE:'WAY',WILLIAMS:'WIL',WOOD:'WOO',WYANDOT:'WYA' };
  var CODESET = {}; Object.keys(CODES).forEach(function (k) { CODESET[CODES[k]] = 1; });
  var INTERSTATES = { 70:1,71:1,74:1,75:1,76:1,77:1,80:1,90:1,270:1,271:1,275:1,277:1,471:1,475:1,480:1,490:1,670:1,675:1,680:1,690:1 };
  var N = '(\\d+\\.\\d+)';
  function num(s) { return Math.round(parseFloat(s) * 1000) / 1000; }
  function clean(s) { return s.replace(/\s+/g, ' ').trim(); }

  /* ---- build text lines from pdf.js text content (y-grouped) ---- */
  function itemsToLines(items) {
    var rows = [];
    items.forEach(function (it) {
      if (!it.str || !it.str.trim()) return;
      var x = it.transform[4], y = it.transform[5], r = null;
      for (var i = 0; i < rows.length; i++) if (Math.abs(rows[i].y - y) < 2.5) { r = rows[i]; break; }
      if (!r) { r = { y: y, it: [] }; rows.push(r); }
      r.it.push({ x: x, s: it.str, w: it.width || 0 });
    });
    rows.sort(function (a, b) { return b.y - a.y; });
    return rows.map(function (r) {
      r.it.sort(function (a, b) { return a.x - b.x; });
      return clean(r.it.map(function (i) { return i.s; }).join(' '));
    }).filter(Boolean);
  }

  /* ---- per-layout row parsers; each returns a row object or null ---- */
  function routeOf(type, n) { return type + ' ' + n; }

  function parseD4(line, ctx) {            // ATB 6 0.00 1.55 1.55 0.70 ...   (no route prefix; NO WORK rows skipped)
    var m = line.match(new RegExp('^([A-Z]{3}) (\\d{1,3}[A-Z]?) ' + N + ' ' + N + '(?: (.*))?$'));
    if (!m || !CODESET[m[1]]) return null;
    var rest = m[5] || '';
    if (/NO WORK|\bNW\b/i.test(rest) || !/\d/.test(rest)) return { skip: 'nowork' };
    var n = m[2], ir = INTERSTATES[parseInt(n, 10)] && n.length >= 2;
    return { cty: m[1], route: routeOf(ir ? 'IR' : 'SR', n), from: num(m[3]), to: num(m[4]), fd: '', td: '', guess: true, layout: 'D4' };
  }
  function parse642(line) {                // ASD SR 3 BOTH 0.00 3.94 DESC... qty qty qty qty [comment]
    var m = line.match(new RegExp('^([A-Z]{3}) (SR|US|IR) (\\d{1,3}[A-Z]?) (BOTH|EB|WB|NB|SB) ' + N + ' ' + N + ' (.*)$'));
    if (!m || !CODESET[m[1]]) return null;
    var a = num(m[5]), b = num(m[6]), rest = m[7];
    var toks = rest.split(' '), k = 0;
    while (k < toks.length && !/^\d+\.\d+$/.test(toks[k])) k++;
    var desc = toks.slice(0, k).join(' '), qty = toks.slice(k, k + 4).map(parseFloat).filter(function (v) { return !isNaN(v); });
    var comment = toks.slice(k + 4).join(' ');
    if (/\bRAMP\b/i.test(desc) || /\b(ENTRANCE|EXIT) RAMP\b/i.test(desc)) return { skip: 'ramp' };
    if (!qty.length || !qty.some(function (v) { return v > 0; })) return { skip: 'noqty' };
    return { cty: m[1], route: routeOf(m[2], m[3]), from: Math.min(a, b), to: Math.max(a, b), fd: desc, td: '', flag: a > b ? 'begin/end were reversed' : '', layout: '642', dir: m[4] };
  }
  function parseD6(line, ctx) {            // SR 3 1.38 1.53 0.15 5 1 0.30 ... text  (county from page heading)
    var m = line.match(new RegExp('^(SR|US|IR) (\\d{1,3}[A-Z]?) ' + N + ' ' + N + ' ' + N + ' (\\d+) (\\d+) (.*)$'));
    if (!m) return null;
    var cty = ctx.pageCounty;
    if (!cty) return { skip: 'nocounty' };
    var toks = m[8].split(' '), k = toks.length;
    while (k > 0 && !/^\d+(\.\d+)?$/.test(toks[k - 1])) k--;     // trailing text after last number
    var desc = toks.slice(k).join(' ');
    return { cty: cty, route: routeOf(m[1], m[2]), from: num(m[3]), to: num(m[4]), fd: desc, td: '', layout: 'D6' };
  }
  function parseD11(line) {                // CARROLL SR 39 0.00 DESC 1.13 DESC 1.633 1.13 2.25
    var m = line.match(/^([A-Z][A-Z .]+?) (SR|US|IR) (\d{1,3}[A-Z]?) (\d+\.\d+) (.+)$/);
    if (!m) return null;
    var cname = m[1].trim(), code = CODES[cname]; if (!code) return null;
    var toks = m[5].split(' '), e = -1, i;
    function dec(t) { return /^\d+\.\d{1,2}$/.test(t); }
    for (i = 0; i < toks.length; i++) if (dec(toks[i]) && !/^MILES?$/i.test(toks[i + 1] || '')) { e = i; break; }
    if (e < 0) return null;
    var q = toks.length;
    for (i = e + 1; i < toks.length; i++) if (/^\d+\.\d+$/.test(toks[i]) && !/^MILES?$/i.test(toks[i + 1] || '')) { q = i; break; }
    var desc1 = toks.slice(0, e).join(' '), desc2 = toks.slice(e + 1, q).join(' ');
    var a = num(m[4]), b = num(toks[e]);
    return { cty: code, route: routeOf(m[2], m[3]), from: Math.min(a, b), to: Math.max(a, b), fd: desc1, td: desc2, flag: a > b ? 'begin/end were reversed' : '', layout: 'D11' };
  }

  /* ---- parse a whole plan: pages = array of arrays of lines ---- */
  function parsePlan(pages) {
    var raw = [], skipped = { nowork: 0, ramp: 0, noqty: 0, nocounty: 0 }, layouts = {};
    pages.forEach(function (lines, pi) {
      var ctx = { pageCounty: null };
      lines.forEach(function (l) {                       // county heading on the D6 pages
        var h = l.match(/^(.*) COUNTY SUBSUMMARY$/);
        if (h) { var t = h[1].trim().split(' '); var c2 = t.slice(-2).join(' '), c1 = t[t.length - 1]; if (CODES[c2]) ctx.pageCounty = CODES[c2]; else if (CODES[c1]) ctx.pageCounty = CODES[c1]; }
      });
      lines.forEach(function (l) {
        var r = parse642(l) || parseD11(l) || parseD6(l, ctx) || parseD4(l, ctx);
        if (!r) return;
        if (r.skip) { skipped[r.skip] = (skipped[r.skip] || 0) + 1; return; }
        r.page = pi + 1; layouts[r.layout] = (layouts[r.layout] || 0) + 1;
        raw.push(r);
      });
    });
    return { rows: mergeRows(raw), rawCount: raw.length, skipped: skipped, layouts: layouts };
  }

  /* merge touching or overlapping work rows on the same county + route (e.g. the two directions, split segments) */
  function mergeRows(raw) {
    var g = {}, order = [];
    raw.forEach(function (r) { var k = r.cty + '|' + r.route; if (!g[k]) { g[k] = []; order.push(k); } g[k].push(r); });
    var out = [];
    order.forEach(function (k) {
      var a = g[k].slice().sort(function (x, y) { return x.from - y.from || x.to - y.to; }), cur = null;
      a.forEach(function (r) {
        if (cur && r.from <= cur.to + 0.006) {
          if (r.to > cur.to) { cur.to = r.to; cur.td = r.td || cur.td; }
          cur.parts++; cur.pages[r.page] = 1; if (r.flag) cur.flag = r.flag; if (r.guess) cur.guess = true;
        } else {
          if (cur) out.push(cur);
          cur = { cty: r.cty, route: r.route, from: r.from, to: r.to, fd: r.fd, td: r.td, flag: r.flag || '', guess: !!r.guess, parts: 1, pages: {}, layout: r.layout };
          cur.pages[r.page] = 1;
        }
      });
      if (cur) out.push(cur);
    });
    out.forEach(function (r) { r.pages = Object.keys(r.pages).map(Number); r.from = Math.round(r.from * 1000) / 1000; r.to = Math.round(r.to * 1000) / 1000; });
    return out;
  }

  /* ---- browser: pdf.js loading and file reading ---- */
  var PDFJS_URL = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.min.js';
  var PDFJS_WORKER = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js';
  function loadPdfJs() {
    if (root.pdfjsLib) return Promise.resolve(root.pdfjsLib);
    return new Promise(function (res, rej) {
      var s = document.createElement('script'); s.src = PDFJS_URL;
      s.onload = function () { root.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS_WORKER; res(root.pdfjsLib); };
      s.onerror = function () { rej(new Error('Could not load the PDF reader')); };
      document.head.appendChild(s);
    });
  }
  /* readFile(arrayBuffer, onProgress) -> {pages, ...parsePlan result} */
  function readPdf(buf, onProgress, lib) {
    return (lib ? Promise.resolve(lib) : loadPdfJs()).then(function (pdfjs) {
      return pdfjs.getDocument({ data: buf }).promise.then(function (doc) {
        var pages = [], p = Promise.resolve();
        for (var i = 1; i <= doc.numPages; i++) (function (n) {
          p = p.then(function () {
            return doc.getPage(n).then(function (pg) { return pg.getTextContent(); }).then(function (tc) {
              pages.push(itemsToLines(tc.items)); if (onProgress) onProgress(n, doc.numPages);
            });
          });
        })(i);
        return p.then(function () { var r = parsePlan(pages); r.numPages = doc.numPages; return r; });
      });
    });
  }

  var API = { readPdf: readPdf, parsePlan: parsePlan, itemsToLines: itemsToLines, CODES: CODES, loadPdfJs: loadPdfJs };
  if (typeof module !== 'undefined' && module.exports) module.exports = API; else root.PLANPDF = API;
})(typeof window !== 'undefined' ? window : globalThis);
