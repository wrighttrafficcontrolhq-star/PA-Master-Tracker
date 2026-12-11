/* DLS Fixer (web version) - port of DLS_Fixer v2.9d (Excel macro).
   Revises Flow-Meter and Stroke-Counter DLS reports with their KML files and ODOT TIMS straight-line mileage (SLM).
   Usage:  DLS.setExcel(ExcelJS);  DLS.setFetcher(async url => textOrEmpty);
           const out = await DLS.processFile(xlsxArrayBuffer, kmlText|null, 'name.xlsx', ctx);  ctx = DLS.newContext(extraPlanRows) */
(function (root) {
'use strict';
const ORANGE = 'FFFFC7A0', AUTHOR = 'DLS Fixer';
const BRIDGE_MI = 0.2, JOIN_MI = 3, GAP_DEDUCT_MI = 0.5, SLM_TOL = 0.035, SNAP_MI = 0.1, MAX_OFF_FT = 300, SEARCH_M = 60;
const PLAN_SNAP = 0.1, CL_RESTART = 0.15, PLAN_SNAP_IN = 0.03, PLAN_CLIP = 0.25;
const TIMS_LAYER = 'https://collectorweb.dot.state.oh.us/arcgis/rest/services/OdotLrsTools/LRS_StateAndRamps/MapServer/0';
let EX = null, fetcher = null;

/* ---------------------------------------------------------------- small helpers */
const isNum = v => (typeof v === 'number' && isFinite(v)) || (typeof v === 'string' && v.trim() !== '' && isFinite(Number(v)));
const num = v => (isNum(v) ? Number(v) : 0);
const str = v => (v == null ? '' : String(v));
const trim = v => str(v).trim();
const up = v => str(v).toUpperCase();
const r2 = x => Math.round((x + 1e-12) * 100) / 100;
const f2 = x => (Math.round((x + 1e-12) * 100) / 100).toFixed(2);
const fmt = (x, d) => Number(x).toFixed(d === undefined ? 0 : d);
const fmtc = (x, d) => Number(x).toLocaleString('en-US', { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 });
const F6 = x => Number(x).toFixed(6);
const colLetter = n => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const D2R = 0.0174532925199433;
function hav(la1, lo1, la2, lo2) {
  const R = 3958.8;
  let h = Math.sin((la2 - la1) * D2R / 2) ** 2 + Math.cos(la1 * D2R) * Math.cos(la2 * D2R) * Math.sin((lo2 - lo1) * D2R / 2) ** 2;
  if (h > 1) h = 1;
  return 2 * R * Math.atan(Math.sqrt(h) / Math.sqrt(1 - h + 1e-15));
}

/* ---------------------------------------------------------------- cell access */
function cv(ws, r, c) {
  if (!c) return '';
  let v = ws.getCell(r, c).value;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if ('result' in v) v = v.result;
    else if (v.richText) v = v.richText.map(t => t.text).join('');
    else if (v.text != null) v = v.text;
    else v = '';
  }
  return v == null ? '' : v;
}
function cellFormula(cell) {
  const v = cell.value;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if (v.formula) return '=' + v.formula;
    if (v.sharedFormula) { try { const f = cell.formula; if (f) return '=' + f; } catch (e) { } }
  }
  return '';
}
function noteText(cell) {
  const n = cell.note;
  if (!n) return '';
  if (typeof n === 'string') return n;
  if (n.texts) return n.texts.map(t => t.text).join('');
  return '';
}
function setNote(cell, text) { cell.note = { texts: [{ text }], margins: { insetmode: 'custom', inset: [0.05, 0.05, 0.05, 0.05] } }; }

/* ---------------------------------------------------------------- per-run context */
function newContext(extraPlan) {
  const ctx = { log: [], seen: {}, geo: {}, meta: {}, timsOK: true, timsTried: false, plan: new Map(), np: [] };
  const P = (root.DLS_PLANS || { plan: [], np: [] });
  const add = row => planRow(ctx, row[0], row[1], row[2], row[3], row[4] || '', row[5] || '');
  P.plan.forEach(add);
  P.np.forEach(n => ctx.np.push([planKey(n[0], n[1]), n[2], n[3], up(n[4]), n[5]]));
  (extraPlan || []).forEach(add);
  return ctx;
}
function wlog(ctx, file, row, res, detail) { ctx.log.push({ file, row, result: res, detail }); }

/* ---------------------------------------------------------------- plan limits */
function planKey(cty, route) {
  const m = /(US|SR|IR|RT|ROUTE)\s*-?\s*0*(\d+)/i.exec(route || '');
  if (!m) return '';
  let pre = m[1].toUpperCase(); if (pre !== 'IR') pre = 'R';
  return up(trim(cty)) + '|' + pre + parseInt(m[2], 10);
}
function planRow(ctx, cty, route, a, b, fd, td) {
  const key = planKey(cty, route); if (!key) return;
  if (!ctx.plan.has(key)) ctx.plan.set(key, []);
  a = Number(a); b = Number(b);
  if (!(isFinite(a) && isFinite(b))) return;
  ctx.plan.get(key).push(a <= b ? [a, b, fd || '', td || ''] : [b, a, td || '', fd || '']);
}
function planFix(ctx, key, m) {
  const out = { val: m, why: '', forced: false };
  if (!key || !ctx.plan.has(key)) return out;
  const secs = ctx.plan.get(key);
  let inside = false, best = 0, bestD = 1e30, bestTxt = '';
  for (const s of secs) {
    if (m >= s[0] - 0.0001 && m <= s[1] + 0.0001) inside = true;
    if (Math.abs(m - s[0]) < bestD) { bestD = Math.abs(m - s[0]); best = s[0]; bestTxt = s[2]; }
    if (Math.abs(m - s[1]) < bestD) { bestD = Math.abs(m - s[1]); best = s[1]; bestTxt = s[3]; }
  }
  if (bestTxt) bestTxt = ' (' + bestTxt + ')';
  if (bestD <= (inside ? PLAN_SNAP_IN : PLAN_SNAP)) {
    out.val = best; out.forced = true;
    if (Math.abs(best - m) > 0.0049) out.why = ' Plan limit ' + f2(best) + bestTxt + ' used.';
  } else if (!inside) {
    if (bestD <= PLAN_CLIP) {
      out.val = best; out.forced = true;
      out.why = ' SLM ' + f2(m) + ' is outside the plan limits; cut back to ' + f2(best) + bestTxt + ' (not paid past the limit).';
    } else {
      out.why = ' ' + f2(m) + ' is outside every plan section (built-in list / extra plan rows) (nearest limit ' + f2(best) + bestTxt + ') - check the plan.';
    }
  }
  return out;
}
function planOutside(ctx, key, s, e, code, gapTxt) {
  const res = { out: 0, txt: '', np: '' };
  if (!key) return res;
  const lo = Math.min(s, e), hi = Math.max(s, e);
  if (hi - lo < 0.02) return res;
  if (!ctx.plan.has(key)) { res.txt = 'NOPLAN'; return res; }
  const iv = [];
  for (const sec of ctx.plan.get(key)) if (sec[1] > lo && sec[0] < hi) iv.push([Math.max(sec[0], lo), Math.min(sec[1], hi)]);
  for (const gp of str(gapTxt).replace(/ /g, '').split(',')) {
    const ab = gp.split('-');
    if (ab.length === 2 && isNum(ab[0]) && isNum(ab[1])) iv.push([Number(ab[0]), Number(ab[1])]);
  }
  iv.sort((x, y) => x[0] - y[0]);
  let cur = lo, out = 0, txt = '';
  for (const v of iv) {
    if (v[0] > cur + 0.01) { out += v[0] - cur; txt += (txt ? ', ' : '') + f2(cur) + '-' + f2(v[0]); }
    if (v[1] > cur) cur = v[1];
  }
  if (hi > cur + 0.01) { out += hi - cur; txt += (txt ? ', ' : '') + f2(cur) + '-' + f2(hi); }
  let npNote = '';
  for (const np of ctx.np) {
    if (np[0] === key && np[3] === up(code)) {
      const a = Math.max(np[1], lo), b = Math.min(np[2], hi);
      if (b - a > 0.01) { out += b - a; txt += (txt ? ', ' : '') + f2(a) + '-' + f2(b); npNote = np[4]; }
    }
  }
  return { out: r2(out), txt, np: npNote };
}

/* ---------------------------------------------------------------- KML */
function timeSecs(v) {
  if (v instanceof Date) return ((v.getUTCHours() * 3600 + v.getUTCMinutes() * 60 + v.getUTCSeconds()) % 43200);
  if (typeof v === 'number') return v < 1.5 ? Math.round(v * 86400) % 43200 : -1;
  const p = trim(v).split(':');
  if (p.length >= 3) return ((parseFloat(p[0]) * 3600 + parseFloat(p[1]) * 60 + parseFloat(p[2].slice(0, 2))) % 43200);
  return -1;
}
function readKml(txt) {
  const out = [];
  const parts = txt.split('<Placemark');
  for (let i = 1; i < parts.length; i++) {
    const p = parts[i];
    const t = timeSecs(simpleData(p, 'Start Time'));
    const lines = [];
    const re = /<coordinates>([\s\S]*?)<\/coordinates>/g; let m;
    while ((m = re.exec(p))) {
      const pts = [];
      m[1].trim().split(/\s+/).forEach(tok => {
        const xy = tok.split(',');
        if (xy.length >= 2) pts.push([parseFloat(xy[1]), parseFloat(xy[0])]);
      });
      if (pts.length) lines.push(pts);
    }
    out.push({ t, lines });
  }
  return out;
}
function simpleData(s, nm) {
  const tag = '<SimpleData name="' + nm + '">';
  let p = s.indexOf(tag); if (p < 0) return '';
  p += tag.length; const q = s.indexOf('<', p);
  return s.slice(p, q);
}
function matchPlacemark(pms, used, startCell) {
  if (!pms.length) return -1;
  const t = timeSecs(startCell); if (t < 0) return -1;
  for (let i = 0; i < pms.length; i++) {
    if (!used[i] && pms[i].t === t && pms[i].lines.length > 0) { used[i] = true; return i; }
  }
  return -1;
}
function measure(lines) {
  let painted = 0, covered = 0, gaps = '', last = null;
  for (const a of lines) {
    if (last) {
      const g = hav(last[0], last[1], a[0][0], a[0][1]);
      if (g < BRIDGE_MI) covered += g; else gaps += (gaps ? ', ' : '') + fmt(g, 2) + ' mi';
    }
    let seg = 0;
    for (let i = 1; i < a.length; i++) seg += hav(a[i - 1][0], a[i - 1][1], a[i][0], a[i][1]);
    painted += seg; covered += seg;
    last = a[a.length - 1];
  }
  return { painted, covered, gaps };
}
function endPoints(lines) {
  const a = lines[0], b = lines[lines.length - 1];
  const la1 = a[0][0], lo1 = a[0][1], la2 = b[b.length - 1][0], lo2 = b[b.length - 1][1];
  let maxd = 0;
  for (const l of lines) for (let i = 0; i < l.length; i += 5) { const d = hav(la1, lo1, l[i][0], l[i][1]); if (d > maxd) maxd = d; }
  const net = hav(la1, lo1, la2, lo2); if (net > maxd) maxd = net;
  return { la1, lo1, la2, lo2, outBack: net < 0.5 * maxd };
}

/* ---------------------------------------------------------------- TIMS access */
async function httpGet(ctx, url) {
  if (ctx.timsTried && !ctx.timsOK) return null;
  let txt = null;
  try { txt = await fetcher(url); } catch (e) { txt = undefined; }
  ctx.timsTried = true;
  if (txt === undefined) { ctx.timsOK = false; return null; }
  if (!txt || txt.indexOf('"error"') >= 0) return null;
  try { return JSON.parse(txt); } catch (e) { return null; }
}
async function loadGeometry(ctx, oid, nlf, county, rname) {
  if (ctx.geo[oid]) return true;
  const js = await httpGet(ctx, TIMS_LAYER + '/query?objectIds=' + oid + '&returnM=true&outSR=4326&maxAllowableOffset=0.00002&geometryPrecision=6&outFields=OBJECTID&f=json');
  if (!js || !js.features || !js.features.length) return false;
  const paths = ((js.features[0].geometry || {}).paths || []).filter(p => p.length > 1).map(p => p.map(pt => [pt[0], pt[1], pt[2] == null ? -1 : pt[2]]));
  if (!paths.length) return false;
  let mn = null, mx = null;
  for (const p of paths) for (const pt of p) { if (mn === null) { mn = mx = pt[2]; } if (pt[2] < mn) mn = pt[2]; if (pt[2] > mx) mx = pt[2]; }
  ctx.geo[oid] = paths;
  const shortName = rname || '';
  const nm = rname || nlf;
  ctx.meta[oid] = { route: up(county) + ' ' + nm, county: up(county), minM: mn, maxM: mx, rname: shortName };
  return true;
}
function projectM(paths, lat, lon) {
  let best = 1e30, m = 0; const k = Math.cos(lat * D2R);
  for (const p of paths) for (let i = 0; i < p.length - 1; i++) {
    const ax = (p[i + 1][0] - p[i][0]) * k, ay = p[i + 1][1] - p[i][1];
    const px = (lon - p[i][0]) * k, py = lat - p[i][1];
    const L = ax * ax + ay * ay; let t = L > 0 ? (px * ax + py * ay) / L : 0;
    if (t < 0) t = 0; if (t > 1) t = 1;
    const qx = p[i][0] + t * (p[i + 1][0] - p[i][0]), qy = p[i][1] + t * (p[i + 1][1] - p[i][1]);
    const d = hav(lat, lon, qy, qx) * 5280;
    if (d < best) { best = d; m = p[i][2] + t * (p[i + 1][2] - p[i][2]); }
  }
  return { m, off: best };
}
function pointAtM(paths, mWant) {
  let best = 1e30, lat = 0, lon = 0;
  for (const p of paths) for (let i = 0; i < p.length - 1; i++) {
    if ((p[i][2] - mWant) * (p[i + 1][2] - mWant) <= 0 && p[i + 1][2] !== p[i][2]) {
      const t = (mWant - p[i][2]) / (p[i + 1][2] - p[i][2]);
      return [p[i][1] + t * (p[i + 1][1] - p[i][1]), p[i][0] + t * (p[i + 1][0] - p[i][0])];
    }
    const d = Math.abs(p[i][2] - mWant);
    if (d < best) { best = d; lat = p[i][1]; lon = p[i][0]; }
  }
  return [lat, lon];
}
function routeNo(b) { const m = /(US|SR|IR|RT|ROUTE)\s*-?\s*0*(\d+)/i.exec(b || ''); return m ? parseInt(m[2], 10) : 0; }
async function findRoute(ctx, lat, lon, routeTxt) {
  const want = routeNo(routeTxt);
  const url = TIMS_LAYER + '/query?geometry=' + F6(lon) + ',' + F6(lat) + '&geometryType=esriGeometryPoint&inSR=4326&distance=' + SEARCH_M +
    '&units=esriSRUnit_Meter&outFields=OBJECTID,NLF_ID,COUNTY_CD,TRANS_ROUTE_CD,TRANS_ROUTE_ID,ROUTE_NAME&returnGeometry=false&f=json';
  const js = await httpGet(ctx, url);
  if (!js || !js.features) return { oid: 0, warn: '' };
  let bestOid = 0, bestOff = 1e30, bestRank = 99;
  for (const ft of js.features) {
    const a = ft.attributes || {};
    const oid = Math.round(num(a.OBJECTID)), cd = up(a.TRANS_ROUTE_CD), rid = Math.round(num(a.TRANS_ROUTE_ID)), nlf = str(a.NLF_ID);
    if (oid > 0 && cd !== 'RA') {
      if (await loadGeometry(ctx, oid, nlf, str(a.COUNTY_CD), str(a.ROUTE_NAME))) {
        const pr = projectM(ctx.geo[oid], lat, lon);
        const rank = ((rid === want && want > 0) ? 0 : 2) + (nlf.slice(-1) === 'C' ? 0 : 1);
        if (rank < bestRank || (rank === bestRank && pr.off < bestOff)) { bestRank = rank; bestOff = pr.off; bestOid = oid; }
      }
    }
  }
  let warn = '';
  if (bestOid > 0 && bestRank >= 2) warn = 'Sheet says "' + routeTxt + '" but the GPS is on ' + ctx.meta[bestOid].route + '. SLMs and route name taken from ' + ctx.meta[bestOid].route + ' - confirm the route.';
  return { oid: bestOid, warn };
}
async function nearestKind(ctx, lat, lon) {
  const url = TIMS_LAYER + '/query?geometry=' + F6(lon) + ',' + F6(lat) + '&geometryType=esriGeometryPoint&inSR=4326&distance=25&units=esriSRUnit_Meter' +
    '&outFields=OBJECTID,NLF_ID,COUNTY_CD,TRANS_ROUTE_CD,ROUTE_NAME&returnGeometry=false&f=json';
  const js = await httpGet(ctx, url);
  if (!js || !js.features) return '';
  let bestOff = 1e30, bestCd = '';
  for (const ft of js.features) {
    const a = ft.attributes || {}; const oid = Math.round(num(a.OBJECTID)), cd = up(a.TRANS_ROUTE_CD);
    if (oid > 0 && await loadGeometry(ctx, oid, str(a.NLF_ID), str(a.COUNTY_CD), str(a.ROUTE_NAME))) {
      const pr = projectM(ctx.geo[oid], lat, lon);
      if (pr.off < bestOff) { bestOff = pr.off; bestCd = cd; }
    }
  }
  if (!bestCd) return '';
  return bestCd === 'RA' ? 'RA' : 'MAIN';
}
async function rampVote(ctx, lines) {
  let nPts = 0; lines.forEach(a => { nPts += a.length; });
  if (nPts < 2) return 'RAMP';
  const want = []; for (let s = 0; s < 7; s++) want.push(Math.floor((nPts - 1) * s / 6));
  let nRamp = 0, nMain = 0, s = 0, seen = 0;
  for (const a of lines) for (let i = 0; i < a.length; i++) {
    while (s < 7) {
      if (want[s] !== seen) break;
      const k = await nearestKind(ctx, a[i][0], a[i][1]);
      if (k === 'RA') nRamp++; else if (k === 'MAIN') nMain++;
      s++;
    }
    seen++;
  }
  let nStr = 0, haveE = false, eLa = 0, eLo = 0;
  for (const a of lines) {
    if (!haveE) nStr = 1; else if (hav(eLa, eLo, a[0][0], a[0][1]) > 0.15) nStr++;
    eLa = a[a.length - 1][0]; eLo = a[a.length - 1][1]; haveE = true;
  }
  if (nStr >= 2) return 'RAMP';
  if (nMain >= 5 && nMain > nRamp) return 'MAIN';
  return 'RAMP';
}
function measureGaps(paths, lo, hi) {
  const n = paths.length; const res = { gap: 0, txt: '' };
  if (n < 2) return res;
  const iv = paths.map(p => { let a = p[0][2], b = p[0][2]; for (const pt of p) { if (pt[2] < a) a = pt[2]; if (pt[2] > b) b = pt[2]; } return [a, b]; });
  iv.sort((x, y) => x[0] - y[0]);
  let runMax = iv[0][1];
  for (let i = 1; i < n; i++) {
    if (iv[i][0] - runMax > 0.01 && runMax >= lo - 0.05 && iv[i][0] <= hi + 0.05) {
      res.gap += (r2(iv[i][0]) - r2(runMax));
      res.txt += (res.txt ? ', ' : '') + f2(runMax) + '-' + f2(iv[i][0]);
    }
    if (iv[i][1] > runMax) runMax = iv[i][1];
  }
  return res;
}

/* ---------------------------------------------------------------- TimsRun */
async function timsRun(ctx, lines, routeTxt, code, LF, fname, r) {
  let best = 0, bestLen = 0;
  for (let k = 0; k < lines.length; k++) {
    const a = lines[k]; let seg = 0;
    for (let i = 1; i < a.length; i++) seg += hav(a[i - 1][0], a[i - 1][1], a[i][0], a[i][1]);
    if (seg >= bestLen) { bestLen = seg; best = k; }
  }
  let a = lines[best]; let i = Math.floor((a.length - 1) / 2);
  const fr = await findRoute(ctx, a[i][0], a[i][1], routeTxt);
  let oid = fr.oid, warn = fr.warn;
  if (oid === 0) {
    wlog(ctx, fname, 'Row ' + r, 'NO TIMS', ctx.timsOK ? 'No ODOT route found within ' + SEARCH_M + ' m of the GPS - SLMs not checked.' : 'TIMS unreachable - SLMs not checked.');
    return null;
  }
  let paths = ctx.geo[oid];
  let tot5 = 0, on5 = 0;
  for (const aa of lines) for (let ii = 0; ii < aa.length; ii += 3) { tot5++; if (projectM(paths, aa[ii][0], aa[ii][1]).off <= MAX_OFF_FT) on5++; }
  if (tot5 >= 4 && on5 < tot5 * 0.5) {
    const aa = lines[Math.floor((lines.length + 1) / 2) - 1], ii = Math.floor((aa.length - 1) / 2);
    const f2r = await findRoute(ctx, aa[ii][0], aa[ii][1], '');
    if (f2r.oid > 0 && f2r.oid !== oid) {
      oid = f2r.oid; paths = ctx.geo[oid];
      warn = 'Sheet says "' + routeTxt + '" but most of the GPS (' + Math.round((1 - on5 / tot5) * 100) + '%) is off that route - it is on ' + ctx.meta[oid].route + '. SLMs and route name taken from ' + ctx.meta[oid].route + ' - confirm the route.';
    }
  }
  const meta = ctx.meta[oid];
  const nL = lines.length;
  const mMin = [], mMax = [], mFirst = [], mLast = [], pLen = [], ok = [];
  let far = 0;
  for (let k = 0; k < nL; k++) {
    a = lines[k]; let gotFirst = false; pLen[k] = 0;
    for (i = 0; i < a.length; i++) {
      const pr = projectM(paths, a[i][0], a[i][1]);
      if (pr.off <= MAX_OFF_FT) {
        if (!gotFirst) { mFirst[k] = pr.m; mMin[k] = pr.m; mMax[k] = pr.m; gotFirst = true; }
        if (pr.m < mMin[k]) mMin[k] = pr.m;
        if (pr.m > mMax[k]) mMax[k] = pr.m;
        mLast[k] = pr.m;
      } else far++;
      if (i > 0) pLen[k] += hav(a[i - 1][0], a[i - 1][1], a[i][0], a[i][1]);
    }
    ok[k] = gotFirst;
  }
  const idx = []; for (let k = 0; k < nL; k++) if (ok[k]) idx.push(k);
  const nOk = idx.length;
  if (nOk === 0) { wlog(ctx, fname, 'Row ' + r, 'NO TIMS', 'GPS is not on ' + meta.route + ' - SLMs not checked.'); return null; }
  idx.sort((x, y) => mMin[x] - mMin[y]);   // stable in modern engines, like the macro's insertion sort
  const grp = new Array(nL).fill(0), gLo = [0], gHi = [0], gLen = [0]; let nG = 0;
  for (const k of idx) {
    if (nG > 0 && mMin[k] <= gHi[nG] + JOIN_MI) {
      if (mMax[k] > gHi[nG]) gHi[nG] = mMax[k];
      gLen[nG] += pLen[k]; grp[k] = nG; continue;
    }
    nG++; gLo[nG] = mMin[k]; gHi[nG] = mMax[k]; gLen[nG] = pLen[k]; grp[k] = nG;
  }
  let mainG = 0, lo, hi, extra = '';
  for (let g = 1; g <= nG; g++) { if (mainG === 0) mainG = g; else if (gLen[g] > gLen[mainG]) mainG = g; }
  if (code === 'CHAN' || code === 'DOT') {
    lo = gLo[1]; hi = gHi[nG];
    for (const k of idx) grp[k] = mainG;
  } else {
    lo = gLo[mainG]; hi = gHi[mainG];
    for (let g = 1; g <= nG; g++) if (g !== mainG) extra += (extra ? ', ' : '') + f2(gLo[g]) + '-' + f2(gHi[g]);
  }
  const mg = measureGaps(paths, lo, hi);
  let gaps = '', runHi = 0, started = false, gapDed = 0, gapDedTxt = '';
  for (const k of idx) {
    if (grp[k] === mainG) {
      if (started) {
        const gg = measureGaps(paths, runHi, mMin[k]);
        const gNet = mMin[k] - runHi - gg.gap;
        if (gNet > BRIDGE_MI) gaps += (gaps ? ', ' : '') + f2(runHi) + '-' + f2(mMin[k]);
        if (gNet >= GAP_DEDUCT_MI) { gapDed += r2(gNet); gapDedTxt += (gapDedTxt ? ', ' : '') + f2(runHi) + '-' + f2(mMin[k]); }
        if (mMax[k] > runHi) runHi = mMax[k];
      } else { runHi = mMax[k]; started = true; }
    }
  }
  let sSigned = 0, sAbs = 0, firstK = -1;
  for (let k = 0; k < nL; k++) if (ok[k] && grp[k] === mainG) {
    sSigned += (mLast[k] - mFirst[k]); sAbs += Math.abs(mLast[k] - mFirst[k]);
    if (firstK < 0) firstK = k;
  }
  const outBack = (sAbs > 0.05 && Math.abs(sSigned) < 0.5 * sAbs);
  let sM, eM;
  if (Math.abs(mFirst[firstK] - hi) < Math.abs(mFirst[firstK] - lo)) { sM = hi; eM = lo; } else { sM = lo; eM = hi; }
  const inc = eM > sM;
  const p1 = pointAtM(paths, sM), p2 = pointAtM(paths, eM);
  const d = { route: meta.route, county: meta.county, rname: meta.rname || '', minM: meta.minM, maxM: meta.maxM, start: sM, end: eM, lo, hi, outBack, inc };
  d.dy = (p2[0] - p1[0]) * 69; d.dx = (p2[1] - p1[1]) * 69 * Math.cos(p1[0] * D2R);
  d.both = (outBack && (code === 'WEL' || code === 'YEL') && (hi - lo - mg.gap - gapDed) > 0.05 && LF / 5280 > 1.6 * (hi - lo - mg.gap - gapDed));
  d.gaps = gaps; d.extra = extra; d.far = far; d.routeWarn = warn;
  d.mgap = mg.gap; d.mgTxt = mg.txt; d.gapDed = gapDed; d.gapDedTxt = gapDedTxt;
  return d;
}

/* ---------------------------------------------------------------- marking type helpers */
function tokClass(t) {
  t = up(trim(t));
  if (t.indexOf('CHAN') >= 0) return 'CHAN';
  if (t.indexOf('DOT') >= 0) return 'DOT';
  let p = t.indexOf('='); if (p >= 0) t = trim(t.slice(0, p));
  p = t.indexOf(' '); if (p >= 0) t = t.slice(0, p);
  switch (t) {
    case 'CL': case 'C/L': case 'CENTER': return 'CL';
    case 'YEL': case 'LEL': case 'YL': return 'YEL';
    case 'WEL': case 'REL': case 'WL': case 'EDGE': return 'WEL';
    case 'LL': case 'LANE': return 'LL';
  }
  return '';
}
function classify(orig, color) {
  const parts = str(orig).split(','); let pick = '', hasEdge = false, guessed = false;
  if (color === 'Yellow') {
    for (const p of parts) { const t = tokClass(p); if (t === 'CL' || t === 'YEL') { pick = t; break; } if (t === 'WEL') hasEdge = true; }
    if (!pick) { pick = hasEdge ? 'YEL' : 'CL'; guessed = true; }
  } else {
    for (let i = parts.length - 1; i >= 0; i--) { const t = tokClass(parts[i]); if (t === 'WEL' || t === 'LL' || t === 'CHAN' || t === 'DOT') { pick = t; break; } }
    if (!pick) { pick = 'WEL'; guessed = true; }
  }
  return { code: pick, guessed };
}
function paintColor(F, ws, r) {
  const g1 = numC(F, ws, r, F.cG1), g2 = numC(F, ws, r, F.cG2), m1 = numC(F, ws, r, F.cM1), m2 = numC(F, ws, r, F.cM2);
  let c1 = F.cC1 ? trim(cv(ws, r, F.cC1)) : '', c2 = F.cC2 ? trim(cv(ws, r, F.cC2)) : '';
  if (!c1) c1 = 'Yellow'; if (!c2) c2 = 'White';
  let pc = '';
  if (g1 > 0 && g2 <= 0) pc = c1; else if (g2 > 0 && g1 <= 0) pc = c2;
  else if (g1 > 0 && g2 > 0) pc = g1 >= g2 ? c1 : c2;
  else if (m1 > 0 && m2 === 0) pc = c1; else if (m2 > 0 && m1 === 0) pc = c2;
  if (pc) pc = pc.charAt(0).toUpperCase() + pc.slice(1).toLowerCase();
  return pc;
}
function countyFromRoute(b) {
  const p = str(b).indexOf(':'); if (p < 0) return '';
  let s = trim(str(b).slice(0, p));
  if (/[0-9]/.test(s) || s.toLowerCase() === 'n/a' || s === '') return '';
  s = s.replace(/ county/i, '');
  return s.charAt(0).toUpperCase() + s.slice(1).toLowerCase();
}
function countyCode(s) {
  s = up(trim(s));
  if (/ COUNTY$/.test(s)) s = trim(s.slice(0, -7));
  switch (s) {
    case 'ASHLAND': return 'ASD'; case 'ASHTABULA': return 'ATB'; case 'CHAMPAIGN': return 'CHP'; case 'HARRISON': return 'HAS';
    case 'MEIGS': return 'MEG'; case 'MONROE': return 'MOE'; case 'MONTGOMERY': return 'MOT'; case 'MORGAN': return 'MRG'; case 'MORROW': return 'MRW';
  }
  return s.replace(/ /g, '').slice(0, 3);
}
function truckOf(f) { const m = /(tk|trk|truck)[\s_-]*(\d{2,3})(?!\d)/i.exec(f); return m ? m[2] : ''; }
function dirLabelOK(lab) {
  return ['N', 'S', 'E', 'W'].includes(lab) || /^(NB|SB|EB|WB|N-|S-|E-|W-|NORTH|SOUTH|EAST|WEST)/.test(lab);
}
function pickSlm(tims, entered, hasEntered, minM, maxM) {
  if (Math.abs(tims - minM) <= SNAP_MI) tims = minM;
  if (Math.abs(tims - maxM) <= SNAP_MI) tims = maxM;
  tims = r2(tims);
  if (!hasEntered) return tims;
  if (entered < r2(minM) - 0.005 || entered > r2(maxM) + 0.005) return tims;
  if (Math.abs(tims - entered) <= SLM_TOL) return entered;
  return tims;
}

/* ---------------------------------------------------------------- column map */
function findCol(ws, hdr, nm, miss) {
  for (let c = 1; c <= 80; c++) if (trim(cv(ws, hdr, c)).toLowerCase() === nm.toLowerCase()) return c;
  if (miss) miss.push(nm);
  return 0;
}
function setColumns(F, ws, hdr) {
  const miss = [], opt = [];
  F.cCounty = findCol(ws, hdr, 'County', miss); F.cRoute = findCol(ws, hdr, 'Route Number / Name', miss);
  F.cDir = findCol(ws, hdr, 'Direction', miss); F.cTime = findCol(ws, hdr, 'Start Time', miss);
  F.cS = findCol(ws, hdr, 'Start Hwy SLM', miss); F.cE = findCol(ws, hdr, 'End Hwy SLM', miss); F.cLen = findCol(ws, hdr, 'Road Length', miss);
  F.cType = F.cTypeL = F.cTypeR = F.cLF2 = F.cC1 = F.cC2 = F.cSC = F.cEC = F.cLat1 = F.cLon1 = F.cLat2 = F.cLon2 = 0;
  if (F.isSC) {
    F.cTypeL = findCol(ws, hdr, 'Left Line Type', miss); F.cTypeR = findCol(ws, hdr, 'Right Line Type', miss);
    F.cLF1 = findCol(ws, hdr, 'Yellow Linear Feet Painted', miss); F.cLF2 = findCol(ws, hdr, 'White Linear Feet Painted', miss);
    F.cG1 = findCol(ws, hdr, 'Yellow Gallons Used', miss); F.cG2 = findCol(ws, hdr, 'White Gallons Used', miss);
    F.cM1 = findCol(ws, hdr, 'Yellow Avg Mils', opt); F.cM2 = findCol(ws, hdr, 'White Avg Mils', opt);
    F.cLat1 = findCol(ws, hdr, 'Start Latitude', opt); F.cLon1 = findCol(ws, hdr, 'Start Longitude', opt);
    F.cLat2 = findCol(ws, hdr, 'End Latitude', opt); F.cLon2 = findCol(ws, hdr, 'End Longitude', opt);
  } else {
    F.cType = findCol(ws, hdr, 'Marking Type', miss);
    F.cLF1 = findCol(ws, hdr, 'Linear Feet Painted', miss);
    F.cG1 = findCol(ws, hdr, 'Tank 1 Gallons Used', miss); F.cG2 = findCol(ws, hdr, 'Tank 2 Gallons Used', miss);
    F.cM1 = findCol(ws, hdr, 'Tank 1 Avg Mils', opt); F.cM2 = findCol(ws, hdr, 'Tank 2 Avg Mils', opt);
    F.cC1 = findCol(ws, hdr, 'Tank 1 Color', opt); F.cC2 = findCol(ws, hdr, 'Tank 2 Color', opt);
    F.cSC = findCol(ws, hdr, 'Start Coordinate', opt); F.cEC = findCol(ws, hdr, 'End Coordinate', opt);
  }
  F.cWid = findCol(ws, hdr, 'Line Width', []);
  return miss;
}
const numC = (F, ws, r, c) => (c ? num(cv(ws, r, c)) : 0);
const rowLF = (F, ws, r) => numC(F, ws, r, F.cLF1) + numC(F, ws, r, F.cLF2);
function getType(F, ws, r) {
  if (!F.isSC) return trim(cv(ws, r, F.cType));
  const a = trim(cv(ws, r, F.cTypeL)), b = trim(cv(ws, r, F.cTypeR));
  return (a && b) ? a + ',' + b : a + b;
}

/* ---------------------------------------------------------------- cell edit / notes */
function editCell(F, ws, r, c, newVal, why, lenResult) {
  const cell = ws.getCell(r, c);
  const f0 = cellFormula(cell);
  const old = f0 || str(cv(ws, r, c));
  if (typeof newVal === 'string' && newVal.charAt(0) === '=') cell.value = { formula: newVal.slice(1), result: lenResult };
  else cell.value = (newVal === '' ? null : newVal);
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ORANGE } };
  setNote(cell, AUTHOR + ':\nWas: ' + (old === '' ? '(blank)' : old) + '\n' + why);
  if (c === F.cLen) F.lenVal[r] = lenResult !== undefined ? lenResult : num(newVal);
}
function addNote(cell, why) {
  const t = noteText(cell);
  setNote(cell, (t ? t + '\n' : AUTHOR + ':\n') + why);
}
// current numeric value of a row's Road Length (formulas are not recalculated by the library)
function rowLen(F, ws, r) {
  if (F.lenVal[r] !== undefined) return F.lenVal[r];
  const cell = ws.getCell(r, F.cLen), f = cellFormula(cell);
  const m = /^=ABS\(\$?([A-Z]+)\$?(\d+)-\$?([A-Z]+)\$?(\d+)\)$/.exec(f);
  if (m) {
    const colN = s => { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
    return Math.abs(num(cv(ws, +m[2], colN(m[1]))) - num(cv(ws, +m[4], colN(m[3]))));
  }
  return num(cv(ws, r, F.cLen));
}

/* ---------------------------------------------------------------- ramps / dots */
function addRamp(st, L, la, lo) {
  if (L < 0.02) return;
  st.n++; st.tot += r2(L);
  st.txt += '\nRamp ' + st.n + ': ' + fmt(L, 2) + ' mi, starts ' + fmt(la, 4) + ', ' + fmt(lo, 4);
}
function rampFix(ctx, F, ws, r, lines, fname) {
  const st = { n: 0, tot: 0, txt: '' };
  let curL = 0, sLa = 0, sLo = 0, eLa = 0, eLo = 0, started = false;
  for (const a of lines) {
    let L = 0;
    for (let i = 1; i < a.length; i++) L += hav(a[i - 1][0], a[i - 1][1], a[i][0], a[i][1]);
    if (started) {
      const gp = hav(eLa, eLo, a[0][0], a[0][1]);
      if (gp > 0.15) { addRamp(st, curL, sLa, sLo); curL = 0; sLa = a[0][0]; sLo = a[0][1]; }
      else curL += gp;
    } else { started = true; sLa = a[0][0]; sLo = a[0][1]; }
    curL += L;
    eLa = a[a.length - 1][0]; eLo = a[a.length - 1][1];
  }
  if (started) addRamp(st, curL, sLa, sLo);
  editCell(F, ws, r, F.cLen, st.tot, 'Ramps: ' + st.n + ' ramp(s) painted, measured along each ramp (GPS, gaps under 0.15 mi included), not mainline SLMs.' + st.txt + '\nConfirm the ramps are in the plan / priority list.', st.tot);
  wlog(ctx, fname, 'Row ' + r, 'RAMPS', st.n + ' ramp(s), ' + fmt(st.tot, 2) + ' mi total:' + st.txt.replace(/\n/g, '  |  ') + '  - confirm against plan/priority list.');
}
function dotNote(lines, paintedLF) {
  let c = 0, last = null;
  for (const a of lines) {
    if (last) { const g = hav(last[0], last[1], a[0][0], a[0][1]); if (g < 50 / 5280) c += g; }
    for (let i = 1; i < a.length; i++) c += hav(a[i - 1][0], a[i - 1][1], a[i][0], a[i][1]);
    last = a[a.length - 1];
  }
  return 'Dotted line paid by line length including gaps (CMS 641.12): ' + fmtc(paintedLF * 4) + ' LF line length (DLS painted dots = ' + fmtc(paintedLF, 1) +
    ' LF x 4 for the 1:3 dot/gap pattern; GPS run length ' + fmtc(c * 5280) + ' LF).';
}

/* ---------------------------------------------------------------- Stroke Counter type fix */
function isColorClass(cls, color) { return color === 'Yellow' ? (cls === 'CL' || cls === 'YEL') : (cls === 'WEL' || cls === 'LL' || cls === 'CHAN' || cls === 'DOT'); }
function fixTypeSC(F, ws, r, color, code, guessed) {
  if (numC(F, ws, r, F.cG1) > 0 && numC(F, ws, r, F.cG2) > 0) return false;
  const tL = trim(cv(ws, r, F.cTypeL)), tR = trim(cv(ws, r, F.cTypeR));
  let keep, other;
  if (isColorClass(tokClass(tL), color)) { keep = F.cTypeL; other = F.cTypeR; }
  else if (isColorClass(tokClass(tR), color)) { keep = F.cTypeR; other = F.cTypeL; }
  else if (color === 'Yellow') { keep = F.cTypeL; other = F.cTypeR; }
  else { keep = F.cTypeR; other = F.cTypeL; }
  let changed = false;
  if (up(trim(cv(ws, r, keep))) !== code) {
    editCell(F, ws, r, keep, code, color + ' paint used: recorded as ' + code + '.' + (guessed ? ' Line type entered ("' + getType(F, ws, r) + '") does not match the paint color.' : ''));
    changed = true;
  }
  if (trim(cv(ws, r, other)) !== '') {
    editCell(F, ws, r, other, '', 'Only ' + color.toLowerCase() + ' paint was used on this run; this line was not painted.');
    changed = true;
  }
  return changed;
}

/* ---------------------------------------------------------------- FixRow */
async function fixRow(ctx, F, ws, r, pms, used, fname, cnt) {
  const sL = colLetter(F.cS), eL = colLetter(F.cE);
  const LF = rowLF(F, ws, r), gal1 = numC(F, ws, r, F.cG1), gal2 = numC(F, ws, r, F.cG2);
  let F0 = 0, G0 = 0, span = 0, hasSpan = false;
  const sv = cv(ws, r, F.cS), ev = cv(ws, r, F.cE);
  if (isNum(sv) && isNum(ev)) { F0 = Number(sv); G0 = Number(ev); span = Math.abs(G0 - F0); hasSpan = true; }

  if (trim(cv(ws, r, F.cCounty)) === '') {
    const cty = countyFromRoute(str(cv(ws, r, F.cRoute)));
    if (cty) editCell(F, ws, r, F.cCounty, cty, 'County was blank; taken from the route name.');
  }
  const pmIdx = matchPlacemark(pms, used, cv(ws, r, F.cTime));
  const lines = pmIdx >= 0 ? pms[pmIdx].lines : null;

  if (LF < 100 && gal1 + gal2 < 5) {
    editCell(F, ws, r, F.cLen, 0, 'Test spray / no production (' + fmt(LF, 1) + ' LF, ' + fmt(gal1 + gal2, 1) + ' gal). No road miles; recommend voiding this row.', 0);
    cnt[4]++; return;
  }

  let color = paintColor(F, ws, r), code, orig = getType(F, ws, r), guessed = false;
  if (!color) {
    wlog(ctx, fname, 'Row ' + r, 'CHECK', 'No paint usage recorded on this run - marking type not changed.');
    code = up(orig);
  } else {
    const cl = classify(orig, color); code = cl.code; guessed = cl.guessed;
    if (color === 'White' && F.cWid > 0 && code !== 'CHAN' && code !== 'DOT') {
      if (parseFloat(str(cv(ws, r, F.cWid))) >= 8) { code = 'CHAN'; guessed = true; }
    }
    if (F.isSC) { if (fixTypeSC(F, ws, r, color, code, guessed)) cnt[1]++; }
    else if (up(orig) !== code) {
      editCell(F, ws, r, F.cType, code, color + ' paint used: recorded as ' + code + '.' + (guessed ? ' Marking type entered ("' + orig + '") does not match the paint color.' : ''));
      cnt[1]++;
    }
  }

  if (pmIdx >= 0 && LF < 1000) {
    const ts = measure(lines);
    if (ts.covered < 0.05) {
      editCell(F, ws, r, F.cLen, 0, 'Test spray / no production: ' + fmtc(LF, 1) + ' LF with the truck almost stationary (GPS ' + fmt(ts.covered * 5280) + ' ft travelled). No road miles; recommend voiding this row.', 0);
      cnt[4]++; return;
    }
  }

  // ---- ramps
  if (pmIdx >= 0) {
    const rTxt = up(cv(ws, r, F.cDir) + ' ' + cv(ws, r, F.cRoute));
    if (rTxt.indexOf('RAMP') >= 0 && code === 'DOT') {
      addNote(ws.getCell(r, F.cLen), dotNote(lines, LF));
      wlog(ctx, fname, 'Row ' + r, 'RAMPS', 'DOT on ramps: ' + dotNote(lines, LF));
      return;
    } else if (rTxt.indexOf('RAMP') >= 0 && code === 'CHAN') {
      addNote(ws.getCell(r, F.cLen), 'Ramps: ' + code + ' is paid in FEET - quantity is ' + fmtc(LF, 1) + ' LF painted, not road miles.');
      wlog(ctx, fname, 'Row ' + r, 'RAMPS', code + ' on ramps: ' + fmtc(LF) + ' LF (paid by the foot).');
      return;
    } else if (rTxt.indexOf('RAMP') >= 0) {
      const rv = ctx.timsOK ? await rampVote(ctx, lines) : 'RAMP';
      if (rv !== 'MAIN') { rampFix(ctx, F, ws, r, lines, fname); cnt[3]++; return; }
      addNote(ws.getCell(r, F.cRoute), 'Route says RAMPS but the GPS is on the mainline (not an ODOT ramp) - measured SLM to SLM.');
      wlog(ctx, fname, 'Row ' + r, 'RAMPS?', 'Row is labelled RAMPS but the GPS runs on the mainline - measured SLM to SLM like any other row.');
    }
  }

  // ---- TIMS path
  if (pmIdx >= 0 && ctx.timsOK) {
    const t = await timsRun(ctx, lines, str(cv(ws, r, F.cRoute)), code, LF, fname, r);
    if (t) {
      cnt[7]++;
      const sNew = t.start, eNew = t.end;
      const pKey = planKey(t.county, t.rname);
      const sPo = planFix(ctx, pKey, sNew), ePo = planFix(ctx, pKey, eNew);
      let sFinal = pickSlm(sPo.val, F0, hasSpan, t.minM, t.maxM), eFinal = pickSlm(ePo.val, G0, hasSpan, t.minM, t.maxM);
      if (sPo.forced) sFinal = r2(sPo.val);
      if (ePo.forced) eFinal = r2(ePo.val);
      if (sPo.why && !sPo.forced) wlog(ctx, fname, 'Row ' + r, 'PLAN', 'Start SLM ' + f2(sNew) + ':' + sPo.why);
      if (ePo.why && !ePo.forced) wlog(ctx, fname, 'Row ' + r, 'PLAN', 'End SLM ' + f2(eNew) + ':' + ePo.why);
      if (sPo.forced && sPo.why.indexOf('outside') >= 0) wlog(ctx, fname, 'Row ' + r, 'PLAN', 'Start SLM ' + f2(sNew) + ':' + sPo.why);
      if (ePo.forced && ePo.why.indexOf('outside') >= 0) wlog(ctx, fname, 'Row ' + r, 'PLAN', 'End SLM ' + f2(eNew) + ':' + ePo.why);
      if (hasSpan && Math.abs(sNew - G0) <= SLM_TOL && Math.abs(eNew - F0) <= SLM_TOL && t.outBack && !(sPo.forced || ePo.forced)) { sFinal = F0; eFinal = G0; }
      if (!hasSpan || Math.abs(sFinal - F0) > 0.0049) {
        editCell(F, ws, r, F.cS, sFinal, 'TIMS ' + t.route + ': GPS start of this run is at SLM ' + fmt(sNew, 2) + '.' + (sPo.forced ? sPo.why : ''));
        cnt[5]++;
      }
      if (!hasSpan || Math.abs(eFinal - G0) > 0.0049) {
        editCell(F, ws, r, F.cE, eFinal, 'TIMS ' + t.route + ': GPS end of this run is at SLM ' + fmt(eNew, 2) + '.' + (ePo.forced ? ePo.why : ''));
        cnt[5]++;
      }
      if (countyCode(str(cv(ws, r, F.cCounty))) !== t.county) {
        editCell(F, ws, r, F.cCounty, t.county, 'TIMS: the GPS for this run is on ' + t.route + ' (county ' + t.county + ').');
        cnt[6]++;
      }
      if (t.routeWarn) {
        wlog(ctx, fname, 'Row ' + r, 'ROUTE', t.routeWarn);
        if (t.rname && t.rname.indexOf('*') < 0) {
          let cn = trim(cv(ws, r, F.cCounty)); if (!cn) cn = t.county;
          const newB = cn.charAt(0).toUpperCase() + cn.slice(1).toLowerCase() + ':' + t.rname;
          if (trim(cv(ws, r, F.cRoute)).toLowerCase() !== newB.toLowerCase()) {
            editCell(F, ws, r, F.cRoute, newB, 'The GPS for this run is on ' + t.route + ', not the route written. Route taken from TIMS.');
            cnt[8]++;
          }
        }
      }
      // direction
      if (!t.outBack && Math.abs(t.end - t.start) > 0.05) {
        const lab = up(trim(cv(ws, r, F.cDir)));
        if (dirLabelOK(lab)) {
          const L1 = lab.charAt(0), ddx = t.dx, ddy = t.dy, disp = Math.sqrt(ddx * ddx + ddy * ddy);
          const comp = (L1 === 'N' || L1 === 'S') ? ddy : ddx;
          const okConv = (t.inc && (L1 === 'N' || L1 === 'E')) || (!t.inc && (L1 === 'S' || L1 === 'W'));
          const okPhys = ((L1 === 'N' || L1 === 'E') ? comp : -comp) > 0 && Math.abs(comp) >= 0.25 * disp;
          if (disp > 0.05 && !(okConv || okPhys)) {
            let want;
            if (Math.abs(comp) >= 0.25 * disp) want = (L1 === 'N' || L1 === 'S') ? (comp > 0 ? 'North' : 'South') : (comp > 0 ? 'East' : 'West');
            else if (Math.abs(ddx) >= Math.abs(ddy)) want = ddx > 0 ? 'East' : 'West';
            else want = ddy > 0 ? 'North' : 'South';
            if (want.charAt(0) !== L1) {
              editCell(F, ws, r, F.cDir, want, 'TIMS: this run goes from SLM ' + fmt(sNew, 2) + ' to ' + fmt(eNew, 2) + ' and the truck travelled ' + want.toLowerCase() + ' (' + fmt(Math.abs(ddx), 1) + ' mi E-W, ' + fmt(Math.abs(ddy), 1) + ' mi N-S).');
              cnt[2]++;
            }
          }
        }
      }
      // road length
      let mg = t.mgap, jForm = '=ABS(' + eL + r + '-' + sL + r + ')', mgNote = '';
      let value = Math.abs(eFinal - sFinal);
      if (mg > 0.004) {
        jForm += '-' + f2(mg); value -= r2(mg);
        mgNote = ' Less ' + f2(mg) + ' mi: ' + t.route + ' has no SLMs at ' + t.mgTxt + ' (overlap with another route), not painted as this route.';
        wlog(ctx, fname, 'Row ' + r, 'OVERLAP', t.route + ' has no SLMs at ' + t.mgTxt + ' - ' + f2(mg) + ' mi taken off the road length. Confirm the overlap was not painted.');
      }
      if (t.gapDed > 0.004) {
        jForm += '-' + f2(t.gapDed); value -= r2(t.gapDed);
        mgNote += ' Less ' + f2(t.gapDed) + ' mi not painted at SLM ' + t.gapDedTxt + '.';
        wlog(ctx, fname, 'Row ' + r, 'GAP DEDUCTED', code + ' not painted at SLM ' + t.gapDedTxt + ' - ' + f2(t.gapDed) + ' mi taken off the road length. Confirm whether it is outside the contract or still to be painted.');
        mg += t.gapDed;
      }
      const po = planOutside(ctx, pKey, sFinal, eFinal, code, t.gapDedTxt);
      if (po.out > 0.004) {
        jForm += '-' + f2(po.out); value -= po.out;
        mgNote += ' Less ' + f2(po.out) + ' mi outside the contract limits at SLM ' + po.txt + (po.np ? ' (' + po.np + ')' : '') + '.';
        wlog(ctx, fname, 'Row ' + r, 'OUTSIDE PLAN', t.route + ' SLM ' + po.txt + ' is not in the contract plan limits' + (po.np ? ' - ' + po.np : '') + '. ' + f2(po.out) + ' mi taken off the road length. Confirm with ODOT (work order / priority list?) before billing.');
        mg += po.out;
      } else if (po.txt === 'NOPLAN') {
        wlog(ctx, fname, 'Row ' + r, 'PLAN', t.route + ' is not in any contract plan list in the app - confirm it is in the contract.');
      }
      const cellLen = ws.getCell(r, F.cLen);
      if (code === 'DOT') {
        editCell(F, ws, r, F.cLen, 0, dotNote(lines, LF) + ' Between SLM ' + fmt(t.lo, 2) + ' and ' + fmt(t.hi, 2) + '.', 0); cnt[3]++;
      } else if (code === 'CHAN') {
        editCell(F, ws, r, F.cLen, 0, code + ' is paid per linear foot: ' + fmtc(LF, 1) + ' LF between SLM ' + fmt(t.lo, 2) + ' and ' + fmt(t.hi, 2) + '. Not road miles.', 0); cnt[3]++;
      } else if (t.both) {
        editCell(F, ws, r, F.cLen, '=2*(' + jForm.slice(1) + ')', 'Edge line painted on BOTH sides in this one record (out and back, ' + fmtc(LF) + ' LF). Counted as ' + fmt(Math.abs(eFinal - sFinal) - mg, 2) + ' road miles in each direction.' + mgNote, 2 * value); cnt[3]++;
      } else if (!cellFormula(cellLen) || cellFormula(cellLen).replace(/\$/g, '') !== jForm) {
        editCell(F, ws, r, F.cLen, jForm, 'Road length = SLM to SLM.' + mgNote, value); cnt[3]++;
      } else {
        F.lenVal[r] = value;
        cellLen.value = { formula: jForm.slice(1), result: value };
      }
      if (t.gaps) {
        addNote(ws.getCell(r, F.cLen), 'Unpainted inside this run: SLM ' + t.gaps + '.');
        wlog(ctx, fname, 'Row ' + r, 'GAPS', code + ' not painted at SLM ' + t.gaps + ' - confirm intersection / village / bridge vs. miss (split the row if it will be painted later).');
      }
      if (t.extra) wlog(ctx, fname, 'Row ' + r, 'EXTRA', 'This record also painted at SLM ' + t.extra + ' on ' + t.route + ' (separate from the main run; not in this row\'s SLMs).');
      if (t.far > 0) wlog(ctx, fname, 'Row ' + r, 'CHECK', t.far + ' GPS points were more than ' + MAX_OFF_FT + ' ft from ' + t.route + ' (ramps / side roads) and were ignored.');
      return;
    }
  }

  // ---- fallback (no KML or no TIMS)
  let la1 = 0, lo1 = 0, la2 = 0, lo2 = 0, okPts = false, outBack = false;
  if (pmIdx >= 0) {
    const ep = endPoints(lines); la1 = ep.la1; lo1 = ep.lo1; la2 = ep.la2; lo2 = ep.lo2; outBack = ep.outBack; okPts = true;
  } else if (F.isSC) {
    la1 = numC(F, ws, r, F.cLat1); lo1 = numC(F, ws, r, F.cLon1); la2 = numC(F, ws, r, F.cLat2); lo2 = numC(F, ws, r, F.cLon2);
    okPts = (la1 !== 0 && lo1 !== 0 && la2 !== 0 && lo2 !== 0);
  } else if (F.cSC > 0 && F.cEC > 0) {
    const a = parseCoord(str(cv(ws, r, F.cSC))), b = parseCoord(str(cv(ws, r, F.cEC)));
    if (a && b) { la1 = a[0]; lo1 = a[1]; la2 = b[0]; lo2 = b[1]; okPts = true; }
  }
  if (okPts && !outBack) {
    const lab2 = up(trim(cv(ws, r, F.cDir)));
    const dy = (la2 - la1) * 69, dx = (lo2 - lo1) * 69 * Math.cos(la1 * D2R);
    if (dirLabelOK(lab2)) {
      let want2 = '';
      const c0 = lab2.charAt(0);
      if ((c0 === 'N' || c0 === 'S') && Math.abs(dy) > 0.05 && Math.abs(dy) >= Math.abs(dx)) want2 = dy > 0 ? 'North' : 'South';
      if ((c0 === 'E' || c0 === 'W') && Math.abs(dx) > 0.05 && Math.abs(dx) >= Math.abs(dy)) want2 = dx > 0 ? 'East' : 'West';
      if (want2 && want2.charAt(0) !== c0) {
        editCell(F, ws, r, F.cDir, want2, 'GPS start/end shows this run travelling ' + want2.toLowerCase() + '.'); cnt[2]++;
      }
    }
  }
  let road = 0, setIt = false, why = '';
  if (pmIdx >= 0) {
    const m = measure(lines);
    road = (code === 'CL' || code === 'LL' || code === 'DOT') ? m.covered : m.painted;
    road = r2(road);
    if (!hasSpan || Math.abs(road - span) > Math.max(0.1, 0.1 * road)) {
      setIt = true;
      why = 'TIMS not available. Road length from the GPS: ' + fmt(road, 2) + ' mi. SLM span entered = ' + (hasSpan ? fmt(span, 2) : 'blank') + '. Check SLMs in TIMS.';
    }
    if (m.gaps) wlog(ctx, fname, 'Row ' + r, 'GAPS', 'Unpainted gaps of ' + m.gaps + ' in this ' + code + ' run.');
  } else {
    let est = 0, hasEst = false;
    if (code === 'WEL' || code === 'YEL') { est = LF / 5280; hasEst = true; }
    else if (code === 'LL') { est = LF * 4 / 5280; hasEst = true; }
    if (code === 'CL') {
      if (!hasSpan || span > LF * 4 / 5280 * 1.2 + 0.2 || span < LF / 5280 / 2 * 0.8 - 0.1) {
        road = r2(LF / 5280); setIt = true;
        why = 'No GPS file. SLM span ' + (hasSpan ? fmt(span, 2) : 'blank') + ' is not possible for ' + fmtc(LF) + ' LF of center line; set to LF/5280 as an estimate. Verify SLMs against TIMS.';
      }
    } else if (hasEst) {
      if (!hasSpan || Math.abs(span - est) > Math.max(0.15, 0.15 * est)) {
        road = r2(est); setIt = true;
        why = 'No GPS file. SLM span ' + (hasSpan ? fmt(span, 2) : 'blank') + ' does not match ' + fmtc(LF) + ' LF painted; set to ' + fmt(est, 2) + ' mi estimated from footage. Verify SLMs against TIMS.';
      }
    }
  }
  if (setIt) { editCell(F, ws, r, F.cLen, road, why, road); cnt[3]++; }
}
function parseCoord(s) {
  const p = s.split(','); if (p.length < 2 || !isNum(p[0]) || !isNum(p[1])) return null;
  return [parseFloat(p[0]), parseFloat(p[1])];
}

/* ---------------------------------------------------------------- overlap pass (v2.8 / v2.9d) */
function overlapPass(ctx, F, ws, rows, fname, cnt) {
  const n = rows.length; if (n < 2) return;
  const rr = rows, cd = [], rk = [], dr = [], lo = [], hi = [];
  for (let i = 0; i < n; i++) {
    let t;
    if (F.isSC) {
      const tl = up(trim(cv(ws, rr[i], F.cTypeL))), tr = up(trim(cv(ws, rr[i], F.cTypeR)));
      t = (tl && tr) ? '' : tl + tr;
    } else t = up(trim(cv(ws, rr[i], F.cType)));
    cd[i] = (t === 'CL' || t === 'LL' || t === 'WEL' || t === 'YEL') ? t : '';
    rk[i] = up(trim(cv(ws, rr[i], F.cCounty))) + '|' + up(trim(cv(ws, rr[i], F.cRoute)).replace(/ /g, ''));
    dr[i] = up(trim(cv(ws, rr[i], F.cDir)).charAt(0));
    const a = num(cv(ws, rr[i], F.cS)), b = num(cv(ws, rr[i], F.cE));
    if (a <= b) { lo[i] = a; hi[i] = b; } else { lo[i] = b; hi[i] = a; }
    if (rowLen(F, ws, rr[i]) <= 0) cd[i] = '';
  }
  for (let i = 1; i < n; i++) {
    if (!cd[i]) continue;
    const pcs = []; let txt = '';
    for (let j = 0; j < i; j++) {
      if (cd[j] === cd[i] && rk[j] === rk[i] && (cd[i] === 'CL' || (dr[j] === dr[i] && dr[i] !== '' && dr[i] !== 'B'))) {
        if (hi[j] > lo[i] && lo[j] < hi[i]) { pcs.push([Math.max(lo[j], lo[i]), Math.min(hi[j], hi[i])]); txt += (txt ? ', ' : '') + 'row ' + rr[j]; }
      }
    }
    if (!pcs.length) continue;
    pcs.sort((a, b) => a[0] - b[0]);
    let ov = 0, cLo = pcs[0][0], cHi = pcs[0][1];
    for (let p = 1; p < pcs.length; p++) {
      if (pcs[p][0] <= cHi) { if (pcs[p][1] > cHi) cHi = pcs[p][1]; } else { ov += cHi - cLo; cLo = pcs[p][0]; cHi = pcs[p][1]; }
    }
    ov = r2(ov + (cHi - cLo));
    if (ov >= 0.01) {
      const cel = ws.getCell(rr[i], F.cLen), cur = rowLen(F, ws, rr[i]);
      const f = cellFormula(cel) ? cellFormula(cel) + '-' + fmt(ov, 2) : '=' + cur + '-' + fmt(ov, 2);
      editCell(F, ws, rr[i], F.cLen, f, 'Same ' + cd[i] + ' already painted on this route today (' + txt + ') over ' + fmt(ov, 2) + ' mi of these SLMs - overlap taken off so it is paid once.' +
        (cd[i] === 'CL' ? ' (Only one yellow center line is paid, whichever direction it was painted.)' : ''), cur - ov);
      wlog(ctx, fname, 'Row ' + rr[i], 'OVERLAP', cd[i] + ' overlaps ' + txt + ' by ' + fmt(ov, 2) + ' mi - taken off this row\'s road length.');
      cnt[3]++;
    }
  }
}

/* ---------------------------------------------------------------- one file */
async function processFile(buf, kmlText, fname, ctx) {
  if (!EX) throw new Error('ExcelJS not loaded');
  const wb = new EX.Workbook();
  await wb.xlsx.load(buf);
  const ws = wb.worksheets[0];
  const F = { lenVal: {} };
  const fm = trim(cv(ws, 1, 1));
  if (/^DLS Report Format - Flow Meter/.test(fm)) F.isSC = false;
  else if (/^DLS Report Format - Stroke Counter/.test(fm)) F.isSC = true;
  else { wlog(ctx, fname, '', 'SKIPPED', 'Not a Flow-Meter or Stroke Counter DLS report (Skip-Line format is not handled).'); return null; }
  let hdr = 0;
  for (let r = 1; r <= 30 && !hdr; r++) for (let c = 1; c <= 5; c++) if (trim(cv(ws, r, c)) === 'County') { hdr = r; break; }
  if (!hdr) { wlog(ctx, fname, '', 'SKIPPED', "Could not find the 'County' header row."); return null; }
  const miss = setColumns(F, ws, hdr);
  if (miss.length) { wlog(ctx, fname, '', 'SKIPPED', 'Column(s) not found in header row ' + hdr + ': ' + miss.join(', ')); return null; }
  const head = {};
  for (let r = 1; r <= 12; r++) for (let c = 20; c <= 30; c++) {
    const cl = ws.getCell(r, c);
    if (cl.isMerged && cl.master && cl.master.address !== cl.address) continue;   // merged-away cells read as blank in Excel
    const v = str(cv(ws, r, c));
    if (v.slice(0, 10) === 'Days Total') head[trim(v.slice(10))] = [r, c + 2];
  }
  const rows = [];
  for (let r = hdr + 1; r <= hdr + 40; r++) if (trim(cv(ws, r, F.cRoute)) !== '' || rowLF(F, ws, r) > 0) rows.push(r);
  if (!rows.length) { wlog(ctx, fname, '', 'SKIPPED', 'No runs found.'); return null; }
  const hasKml = !!kmlText;
  const pms = hasKml ? readKml(kmlText) : [];
  const used = new Array(pms.length).fill(false);
  let totLF = 0; rows.forEach(r => { totLF += rowLF(F, ws, r); });
  const key = truckOf(fname) + '|' + str(cv(ws, 5, 3)) + '|' + fmt(totLF);
  if (ctx.seen[key]) wlog(ctx, fname, '', 'DUPLICATE', 'Same truck, date and footage as ' + ctx.seen[key] + '. Revised anyway - submit only one.');
  else ctx.seen[key] = fname;
  if (!hasKml) wlog(ctx, fname, '', 'NO KML', 'No GPS file - SLMs cannot be checked; road miles estimated from footage only where the SLMs entered are impossible.');

  const cnt = [0, 0, 0, 0, 0, 0, 0, 0, 0];
  for (const r of rows) await fixRow(ctx, F, ws, r, pms, used, fname, cnt);
  overlapPass(ctx, F, ws, rows, fname, cnt);

  const lo = rows[0], hi = rows[rows.length - 1];
  for (const k of Object.keys(head)) {
    if (['CL', 'LL', 'WEL', 'YEL', 'CHAN'].includes(k)) {
      const Rg = c => colLetter(c) + lo + ':' + colLetter(c) + hi;
      const f = F.isSC
        ? '=SUMIF(' + Rg(F.cTypeL) + ',"' + k + '",' + Rg(F.cLen) + ')+SUMIF(' + Rg(F.cTypeR) + ',"' + k + '",' + Rg(F.cLen) + ')'
        : '=SUMIF(' + Rg(F.cType) + ',"' + k + '",' + Rg(F.cLen) + ')';
      let sum = 0;
      for (const r of rows) {
        const tl = F.isSC ? [up(trim(cv(ws, r, F.cTypeL))), up(trim(cv(ws, r, F.cTypeR)))] : [up(trim(cv(ws, r, F.cType)))];
        tl.forEach(t => { if (t === k) sum += rowLen(F, ws, r); });
      }
      const [hr, hc] = head[k];
      editCell(F, ws, hr, hc, f, 'Road miles: sum of Road Length (col ' + colLetter(F.cLen) + ') for ' + k + ' rows.', sum);
    }
  }
  if (!F.isSC) {
    for (let r = hi + 1; r <= hdr + 25; r++) {
      const cell = ws.getCell(r, 20), f = cellFormula(cell);
      if (f && f.indexOf('IFERROR') < 0 && trim(cv(ws, r, 16)) === '') cell.value = { formula: 'IFERROR(' + f.slice(1) + ',"")', result: '' };
    }
  }
  wb.calcProperties = Object.assign(wb.calcProperties || {}, { fullCalcOnLoad: true });
  const out = await wb.xlsx.writeBuffer();
  wlog(ctx, fname, '', 'DONE', rows.length + ' runs (' + cnt[7] + ' checked in TIMS) | SLM fixes: ' + cnt[5] + ' | County fixes: ' + cnt[6] + ' | Route name fixes: ' + cnt[8] +
    ' | Marking type fixes: ' + cnt[1] + ' | Direction fixes: ' + cnt[2] + ' | Road length fixes: ' + cnt[3] + ' | Test sprays zeroed: ' + cnt[4] + (hasKml ? '' : ' | no KML'));
  return { buffer: out, name: fname.replace(/\.[^.]+$/, '') + '_revised.xlsx', counts: cnt };
}

const api = {
  setExcel: e => { EX = e; }, setFetcher: f => { fetcher = f; }, newContext, processFile, planKey, readKml, version: '2.9d-web',
  TIMS_LAYER
};
root.DLS = api;
if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
