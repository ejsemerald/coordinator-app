/* تصدير التقرير الشهري على قالب الشركة نفسه (template.docx): الغلاف والهيدر والفوتر وصفحة الختام بيفضلوا زي ما هم، والجدول بيتبني من البيانات */
(function (root) {
'use strict';
const A = root.APPDATA;
const MONTHS = ['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
const MN = 'يناير|فبراير|مارس|ابريل|أبريل|مايو|يونيو|يوليو|اغسطس|أغسطس|سبتمبر|اكتوبر|أكتوبر|نوفمبر|ديسمبر';
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const has = v => v !== undefined && v !== null && v !== '';

/* ---------- ملء النقط داخل الجمل ---------- */
function termOf(mm) { return (mm >= 2 && mm <= 6) ? 'الثاني' : 'الأول'; }
function monthFill(s, M, mm) {
  if (!s) return s;
  s = s.replace(new RegExp('((?<![\\u0621-\\u064A])شهر\\s*:?\\s*)(?:[.…]{2,}|(?:' + MN + ')(?![\\u0621-\\u064A]))', 'g'), '$1' + M);
  s = s.replace(/(بنك\s*)[.…]{2,}/g, '$1مصر');
  s = s.replace(/(الفصل الدراسى|الفصل الدراسي)\s*[.…]{2,}/g, '$1 ' + termOf(mm));
  return s;
}
function showText(s, M, mm) { return monthFill(s, M, mm).replace(/[.…]{3,}/g, '……'); }
function fillCount(q, count, names) {
  let out = q, placed = false;
  const inParen = (str, i) => { const b = str.slice(0, i); return b.lastIndexOf('(') > b.lastIndexOf(')'); };
  if (names && names.length) {
    const pr = /\(([^()]*[.…]{3,}[^()]*)\)/;
    if (pr.test(out)) { out = out.replace(pr, '(' + names.join('، ') + ')'); placed = true; }
  }
  if (count !== null && count !== undefined) {
    const rs = [...out.matchAll(/[.…]{3,}/g)].filter(m => !inParen(out, m.index));
    if (rs.length) { const m = rs[rs.length - 1]; out = out.slice(0, m.index) + count + out.slice(m.index + m[0].length); }
    else out = out.replace(/\s*$/, '') + ' ' + count;
  }
  return { text: out, placed };
}
function singleQ(q, ty, st, txt, ctx) {
  st = st || {}; let s = monthFill(q, ctx.M, ctx.mm), names = [], count = null; const extra = [];
  if (ty === 'rate') { if (st.y) s = s.replace(/\s*[.…]{3,}[\s\S]*$/, ' ' + st.y); }
  else if (ty === 'yn') { if (st.y) extra.push(st.y); }
  else if (ty === 'ps') {
    const ps = st.ps || {}, ks = Object.keys(ps).filter(k => +ps[k] > 0);
    if (ks.length) { count = ks.reduce((a, k) => a + (+ps[k]), 0); extra.push(ks.map(k => k + ' (' + ps[k] + ')').join('، ')); }
  } else if (ty === 'num' || ty === 'sch') {
    names = ty === 'sch' ? (st.s || []) : [];
    if (has(st.n)) count = +st.n; else if (names.length) count = names.length;
  }
  let placed = false;
  if (count !== null || names.length) { const r = fillCount(s, count, names); s = r.text; placed = r.placed; }
  if (names.length && !placed) extra.push(names.join('، '));
  const t = String(txt || '').trim(); if (t) extra.push(t);
  return { text: s, detail: extra.join(' – ') };
}
function aggQ(q, ty, rows, ctx) {
  let s = monthFill(q, ctx.M, ctx.mm); const lines = [];
  if (ty === 'yn' || ty === 'rate') {
    if (ty === 'yn') {
      const vs = rows.map(r => (r.st || {}).y).filter(Boolean), y = vs.filter(v => v === 'نعم').length, n = vs.filter(v => v === 'لا').length;
      if (y || n) lines.push('نعم: ' + y + ' | لا: ' + n);
    }
    rows.forEach(r => { const v = (r.st || {}).y, t = String(r.txt || '').trim(); if (v || t) lines.push(r.who + ': ' + [v, t].filter(Boolean).join(' – ')); });
    return { text: s, lines };
  }
  if (ty === 'txt' || !ty) {
    rows.forEach(r => { const t = String(r.txt || '').trim(); if (t) lines.push(r.who + ': ' + t); });
    return { text: s, lines };
  }
  let total = null, names = [];
  rows.forEach(r => {
    const st = r.st || {}; let n = null, nm = [], det = [];
    if (ty === 'ps') {
      const ps = st.ps || {}, ks = Object.keys(ps).filter(k => +ps[k] > 0);
      if (ks.length) { n = ks.reduce((a, k) => a + (+ps[k]), 0); det = ks.map(k => k + ' (' + ps[k] + ')'); }
    } else {
      nm = ty === 'sch' ? (st.s || []) : [];
      if (has(st.n) && !isNaN(+st.n)) n = +st.n; else if (nm.length) n = nm.length;
      det = nm;
    }
    const t = String(r.txt || '').trim();
    if (n !== null || t) {
      if (n !== null) total = (total || 0) + n;
      names = names.concat(nm);
      lines.push(r.who + ': ' + [n !== null ? String(n) + (det.length ? ' (' + det.join('، ') + ')' : '') : '', t].filter(Boolean).join(' – '));
    }
  });
  names = [...new Set(names)];
  if (total !== null) s = fillCount(s, total, names).text;
  return { text: s, lines };
}

/* ---------- مقاطع XML (نفس خصائص خلايا القالب) ---------- */
const RF = '<w:rFonts w:asciiTheme="minorBidi" w:hAnsiTheme="minorBidi"/>';
const rpr = (sz, color) => '<w:rPr>' + RF + '<w:b/><w:bCs/>' + (color ? '<w:color w:val="' + color + '"/>' : '') + '<w:sz w:val="' + sz + '"/><w:szCs w:val="' + sz + '"/><w:rtl/><w:lang w:bidi="ar-EG"/></w:rPr>';
const run = (t, sz, color) => '<w:r>' + rpr(sz, color) + '<w:t xml:space="preserve">' + esc(t) + '</w:t></w:r>';
function pCenter(t, sz, color, ind) {
  return '<w:p><w:pPr><w:bidi/>' + (ind ? '<w:ind w:left="113" w:right="113"/>' : '') + '<w:jc w:val="center"/>' + rpr(sz, color) + '</w:pPr>' + (t ? run(t, sz, color) : '') + '</w:p>';
}
function pList(t, sz, color, bullet) {
  return '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/>' + (bullet ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>' : '') + '<w:bidi/>' + rpr(sz, color) + '</w:pPr>' + (t ? run(t, sz, color) : '') + '</w:p>';
}
function pBoth(t, sz) { return '<w:p><w:pPr><w:bidi/><w:jc w:val="both"/>' + rpr(sz) + '</w:pPr>' + (t ? run(t, sz) : '') + '</w:p>'; }
function tc(w, inner, o) {
  o = o || {}; let pr = '<w:tcW w:w="' + w + '" w:type="dxa"/>';
  if (o.span) pr += '<w:gridSpan w:val="' + o.span + '"/>';
  if (o.vm === 'restart') pr += '<w:vMerge w:val="restart"/>'; else if (o.vm === 'cont') pr += '<w:vMerge/>';
  if (o.fill) pr += '<w:shd w:val="clear" w:color="auto" w:fill="' + o.fill + '"/>';
  if (o.dir) pr += '<w:textDirection w:val="' + o.dir + '"/>';
  if (o.va) pr += '<w:vAlign w:val="' + o.va + '"/>';
  return '<w:tc><w:tcPr>' + pr + '</w:tcPr>' + (inner || '<w:p/>') + '</w:tc>';
}
function tr(cells, h, cant) {
  return '<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="7" w:type="dxa"/>' + (cant ? '<w:cantSplit/>' : '') + '<w:trHeight w:val="' + h + '"/><w:jc w:val="center"/></w:trPr>' + cells + '</w:tr>';
}
const W0 = [2018, 1431, 2418, 11615, 2127, 1694];

/* ---------- بناء جدول واحد ---------- */
/* تجهيز بيانات الجدول (مشترك بين الوورد والـPDF) */
function prepare(job, ym) {
  const [yy, mm] = ym.split('-').map(Number), M = MONTHS[mm - 1], ctx = { M, mm };
  const AG = job.AG || null, entry = job.entry || {}, fill = f => f.fill || (f.num % 2 === 0 ? 'FFF2CC' : 'E2EFD9');
  const title = 'التقرير الشهرى لفريق المنسقين عن شهر ' + M + ' لسنة ' + yy + 'م' + (job.label ? ' – ' + job.label : '');
  const flat = [];
  job.tpl.forEach(f => f.items.forEach(it => flat.push({ f, it })));
  const rows = flat.map((x, k) => {
    const { f, it } = x, prev = flat[k - 1];
    const qp = [], dp = [];
    it.qs.forEach((q, i) => {
      const ty = (it.ty || [])[i] || 'txt';
      let r;
      if (AG) {
        r = aggQ(q, ty, AG.map(a => ({ who: a.who, st: (((a.entry.s || {})[it.id]) || [])[i], txt: ((a.entry.a || {})[it.id] || [])[i] })), ctx);
        r.lines.forEach(l => dp.push(l));
      } else {
        r = singleQ(q, ty, (((entry.s || {})[it.id]) || [])[i], ((entry.a || {})[it.id] || [])[i], ctx);
        if (r.detail) dp.push(r.detail);
      }
      qp.push(r.text);
    });
    let nl = [];
    if (AG) {
      if (it.note && it.note.trim()) nl.push(it.note.trim());
      AG.forEach(a => { const nt = (a.entry.n || {})[it.id]; if (nt && nt.trim() && nt.trim() !== (it.note || '').trim()) nl.push(a.who + ': ' + nt.trim()); });
    } else {
      const note = (entry.n && entry.n[it.id] != null) ? entry.n[it.id] : (it.note || '');
      nl = String(note).split(/\r?\n/).map(v => v.trim()).filter(Boolean);
    }
    return { num: f.num, fname: monthFill(f.name, M, mm), iname: monthFill(it.name, M, mm), color: fill(f),
      mStart: !prev || prev.f.ng !== f.ng, fStart: !prev || prev.f !== f, qp, dp, nl };
  });
  const pts = AG ? [].concat(...AG.map(a => (a.entry.p || []).filter(v => v && String(v).trim()).map(v => a.who + ': ' + String(v).trim()))) : (entry.p || []);
  return { title, rows, pts: pts.map(v => (v ? String(v) : '')), AG: !!AG, M, yy, mm };
}

/* ---------- بناء جدول واحد (وورد) ---------- */
function buildTable(job, ym, tblPr, grid0, hdr0) {
  const P = prepare(job, ym), AG = P.AG;
  const W = AG ? [2018, 1431, 2418, 8400, 5400, 1636] : W0;      // التجميع: عمود التفاصيل أوسع عشان سطور المنسقين
  const grid = AG ? '<w:tblGrid>' + [7, W[0], 845, 586, W[2], W[3], W[4], W[5]].map(w => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>' : grid0;
  const hdrRow = AG ? hdr0.replace('w:w="11615"', 'w:w="' + W[3] + '"').replace('w:w="2127"', 'w:w="' + W[4] + '"').replace('w:w="1694"', 'w:w="' + W[5] + '"') : hdr0;
  let rows = '<w:tr><w:trPr><w:trHeight w:val="806"/><w:jc w:val="center"/></w:trPr>' +
    tc(21310, pCenter(P.title, 68, '2B2B00'), { span: 8, fill: 'FFD966', va: 'bottom' }) + '</w:tr>' + hdrRow;
  P.rows.forEach(r => {
    rows += tr(
      tc(W[0], r.mStart ? pCenter(String(r.num), 32) : '<w:p/>', { vm: r.mStart ? 'restart' : 'cont', fill: r.color, va: 'center' }) +
      tc(W[1], r.fStart ? pCenter(r.fname, 32, null, true) : '<w:p/>', { span: 2, vm: r.fStart ? 'restart' : 'cont', fill: r.color, dir: 'btLr', va: 'center' }) +
      tc(W[2], pCenter(r.iname, 32), { fill: r.color, va: 'center' }) +
      tc(W[3], r.qp.map(t => pList(t, 32, '000000', true)).join(''), { fill: r.color, va: 'center' }) +
      tc(W[4], (r.dp.length ? r.dp : ['']).map(t => pList(t, 32, '002060', true)).join(''), { fill: r.color, va: 'center' }) +
      tc(W[5], (r.nl.length ? r.nl : ['']).map(t => pList(t, 32)).join(''), { fill: r.color, va: 'center' }), 1134, true);
  });
  const N = Math.max(10, P.pts.length);
  for (let i = 0; i < N; i++) {
    rows += tr(
      tc(W[0], i === 0 ? pCenter('نقاط تحتاج اعادة النظر', 44, '000000', true) : '<w:p/>', { vm: i === 0 ? 'restart' : 'cont', dir: i === 0 ? 'btLr' : null }) +
      tc(845, pCenter(String(i + 1), 28)) +
      tc(586 + W[2] + W[3] + W[4], pBoth(P.pts[i] || '', 28), { span: 4 }) +
      tc(W[5], '<w:p/>'), 428, true);
  }
  return '<w:tbl>' + tblPr + grid + rows + '</w:tbl>';
}

/* ---------- ترحيل بيانات القالب القديم للجديد ---------- */
function oldTy(o) { return o.ty; }
function migrate(e) {
  e = e || {}; if ((e.tv || 0) >= 2) return e;
  const out = { a: {}, n: {}, p: e.p || [], s: {}, u: e.u || 0, tv: 2 };
  Object.keys(A.MIG || {}).forEach(nid => {
    (A.MIG[nid] || []).forEach((src, i) => {
      if (!src) return; const oa = (e.a || {})[src[0]], os = (e.s || {})[src[0]];
      if (oa && has(oa[src[1]]) && oa[src[1]] !== '') (out.a[nid] = out.a[nid] || [])[i] = oa[src[1]];
      if (os && os[src[1]]) (out.s[nid] = out.s[nid] || [])[i] = os[src[1]];
    });
  });
  Object.keys(e.n || {}).forEach(id => { out.n[id] = e.n[id]; });
  (A.ORPH || []).forEach(o => {
    const oa = (e.a || {})[o.id], os = (e.s || {})[o.id], st = os && os[o.i], t = oa && oa[o.i];
    const txt = fmtLegacy(oTy(o), st, t);
    if (txt) { const cur = out.n[o.id] || ''; out.n[o.id] = cur + (cur ? '\n' : '') + '(من القالب القديم) ' + o.q + ': ' + txt; }
  });
  ['a', 's', 'n'].forEach(k => Object.keys(e[k] || {}).forEach(id => { if (/^c/.test(id)) out[k][id] = e[k][id]; }));
  return out;
}
function fmtLegacy(ty, st, txt) {
  st = st || {}; let s = '';
  if (ty === 'yn') s = st.y || '';
  else if (ty === 'ps') { const ps = st.ps || {}, ks = Object.keys(ps).filter(k => +ps[k] > 0); if (ks.length) s = ks.reduce((a, k) => a + (+ps[k]), 0) + ' : ' + ks.map(k => k + ' (' + ps[k] + ')').join('، '); }
  else if (ty === 'num' || ty === 'sch') { const names = st.s || []; if (has(st.n) || names.length) { s = String(has(st.n) ? st.n : names.length); if (names.length) s += ' : ' + names.join('، '); } }
  return [s, String(txt || '').trim()].filter(Boolean).join(' – ');
}
function oTy(o) { return o.ty === 'sch' || o.ty === 'num' || o.ty === 'yn' || o.ty === 'ps' ? o.ty : 'txt'; }

/* ---------- تجميع الملف ---------- */
async function build(tplBuf, jobs, ym, opt) {
  opt = opt || {};
  const zip = await root.JSZip.loadAsync(tplBuf);
  const xml = await zip.file('word/document.xml').async('string');
  const i = xml.indexOf('<w:tbl>'), j = xml.indexOf('</w:tbl>') + 8;
  let pre = xml.slice(0, i); const tbl = xml.slice(i, j), suf = xml.slice(j);
  const tblPr = tbl.match(/<w:tblPr>[\s\S]*?<\/w:tblPr>/)[0], grid = tbl.match(/<w:tblGrid>[\s\S]*?<\/w:tblGrid>/)[0];
  const hdr = tbl.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g)[1];
  const [yy, mm] = ym.split('-').map(Number), M = MONTHS[mm - 1];
  pre = pre.replace(/(<w:t(?: [^>]*)?>)\.{7}(<\/w:t>)/g, '$1' + M + '$2').replace(/2026م/g, yy + 'م');
  const body = jobs.map(job => buildTable(job, ym, tblPr, grid, hdr)).join('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
  zip.file('word/document.xml', pre + body + suf);
  return zip.generateAsync({ type: opt.type || 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
}

root.MDoc = { build, prepare, migrate, monthFill, showText, fillCount, singleQ, aggQ, MONTHS };
})(typeof window !== 'undefined' ? window : globalThis);
