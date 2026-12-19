/* تصدير شيت الحضور والانصراف على نفس ملف الإكسيل بتاعك (attendance.xlsx): الشكل والألوان زي ما هي */
(function (root) {
'use strict';
const DAYN = ['الأحد','الإثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت'];
const MONTHS = ['يناير','فبراير','مارس','أبريل','مايو','يونيو','يوليو','أغسطس','سبتمبر','أكتوبر','نوفمبر','ديسمبر'];
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const pd = s => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
const iso = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
const serial = s => { const [y, m, d] = s.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000); };
const frac = t => { if (!t) return null; const [h, m] = t.split(':').map(Number); return (h * 60 + m) / 1440; };
const S = (r, s, t) => t ? '<c r="' + r + '" s="' + s + '" t="inlineStr"><is><t xml:space="preserve">' + esc(t) + '</t></is></c>' : '<c r="' + r + '" s="' + s + '"/>';
const N = (r, s, v) => v == null ? '<c r="' + r + '" s="' + s + '"/>' : '<c r="' + r + '" s="' + s + '"><v>' + v + '</v></c>';
function placeText(e) {
  if (!e || !e.k) return '';
  if (e.k === 'sch') return e.s || '';
  if (e.k === 'adm') return 'ادارى';
  if (e.k === 'mis') return 'مأمورية' + (e.s ? ' – ' + e.s : '');
  if (e.k === 'lv') return 'إجازة';
  return '';
}
/* فترة الشهر: من 21 الشهر اللي قبله إلى 20 الشهر نفسه */
function period(ym) {
  const [y, m] = ym.split('-').map(Number);
  const to = new Date(y, m - 1, 20), from = new Date(y, m - 2, 21), days = [];
  for (let d = new Date(from); d <= to; d.setDate(d.getDate() + 1)) days.push(iso(d));
  return { from: iso(from), to: iso(to), days, M: MONTHS[m - 1], y };
}
const dmy = s => { const [y, m, d] = s.split('-').map(Number); return d + '/' + m + '/' + y; };
function rowsOf(days, P) {
  return P.days.map(d => {
    const e = (days || {})[d] || {}, dow = pd(d).getDay(), weekend = dow === 5 || dow === 6;
    const off = e.k === 'lv' || (weekend && !e.k), work = !!e.k && e.k !== 'lv';
    return { d, dow, day: DAYN[dow], place: placeText(e), i: work ? (e.ai || e.i) : '', o: work ? (e.ao || e.o) : '', n: e.n || '', off, work };
  });
}
async function attendance(tplBuf, o) {
  const P = period(o.ym), zip = await root.JSZip.loadAsync(tplBuf);
  let x = await zip.file('xl/worksheets/sheet1.xml').async('string');
  const title = 'مواعيد حضور وانصراف الاستاذ/ ' + (o.name || '') + ' '.repeat(40) + (o.job || '');
  const sub = 'عن شهر ' + P.M + ' ' + P.y + ' في الفترة من ' + dmy(P.from) + ' الى ' + dmy(P.to);
  x = x.replace(/<c r="A2" s="12" t="s"><v>\d+<\/v><\/c>/, S('A2', 12, title)).replace(/<c r="A3" s="13" t="s"><v>\d+<\/v><\/c>/, S('A3', 13, sub));
  let rows = '';
  rowsOf(o.days, P).forEach((q, k) => {
    const r = 5 + k, st = q.off ? { a: 3, c: 7, d: 8, e: 8, f: 8 } : { a: 4, c: 11, d: 6, e: 6, f: 9 };
    rows += '<row r="' + r + '" spans="1:6" ht="24" thickBot="1" x14ac:dyDescent="0.4">' +
      S('A' + r, st.a, q.day) + N('B' + r, 5, serial(q.d)) + S('C' + r, st.c, q.place) +
      N('D' + r, st.d, q.work ? frac(q.i) : null) + N('E' + r, st.e, q.work ? frac(q.o) : null) + S('F' + r, st.f, q.n) + '</row>';
  });
  const a = x.indexOf('<row r="5"'), b = x.indexOf('</sheetData>');
  x = x.slice(0, a) + rows + x.slice(b);
  x = x.replace(/<dimension ref="[^"]*"\/>/, '<dimension ref="A1:F' + (4 + P.days.length) + '"/>');
  zip.file('xl/worksheets/sheet1.xml', x);
  return zip.generateAsync({ type: o.type || 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', compression: 'DEFLATE' });
}
root.XDoc = { attendance, period, rowsOf, placeText, dmy, DAYN, MONTHS, iso, pd };
})(typeof window !== 'undefined' ? window : globalThis);
