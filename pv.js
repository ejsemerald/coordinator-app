/* تصدير PDF: بنبني صفحة طباعة بنفس شكل التقرير وبنشغّل طباعة المتصفح (حفظ كـ PDF) — من غير أي برنامج تاني */
(function (root) {
'use strict';
const A = root.APPDATA, B = root.Builder, X = root.XDoc, MD = root.MDoc;
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const br = s => esc(s).replace(/\r?\n/g, '<br>');
const CSS = '*{box-sizing:border-box}html,body{margin:0;padding:0}' +
  'body{direction:rtl;font-family:Dubai,"Noto Naskh Arabic","Noto Sans Arabic","Segoe UI",Tahoma,Arial,sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact;color:#000;font-size:11pt}' +
  'table{border-collapse:collapse}img{max-width:100%}.pg{width:100%}.pg>thead{display:table-header-group}.pg>tfoot{display:table-footer-group}' +
  '.hb{display:block;width:100%}.fb{border-top:3px solid #286b35;color:#286b35;font-weight:bold;font-size:8pt;text-align:center;padding:2mm 0;margin-top:2mm}' +
  '.bd{padding:2mm 8mm 0}.brk{break-after:page;page-break-after:always}tr{break-inside:avoid;page-break-inside:avoid}.ltr{direction:ltr;unicode-bidi:isolate}' +
  '.t{width:100%}.t td,.t th{border:1px solid #000;padding:1.5mm 2mm;vertical-align:middle}.c{text-align:center}.b{font-weight:bold}';
function wrap(inner, footer) {
  return '<table class="pg"><thead><tr><td><img class="hb" src="banner.png" alt=""></td></tr></thead><tbody><tr><td class="bd">' + inner +
    '</td></tr></tbody><tfoot><tr><td><div class="fb">' + footer + '</div></td></tr></tfoot></table>';
}
const FOOT_D = '7 شارع تاج الدين السبكي، أرض الجولف، مدينة نصر، القاهرة &nbsp;|&nbsp; <span class="ltr">+02 (2) 24141192 / 24180313</span> &nbsp;|&nbsp; <span class="ltr">info@emerald.education</span>';
const FOOT_M = 'فيلا رقم 5 - شارع رقم 4 متفرع من ميدان النافورة بالهضبة العليا، المقطم، القاهرة &nbsp;|&nbsp; <span class="ltr">+02 (2) 25085200 / 28467000</span> &nbsp;|&nbsp; <span class="ltr">info@emerald.education</span>';
function page(title, body, size, extra) {
  return '<!DOCTYPE html><html lang="ar" dir="rtl"><head><meta charset="utf-8"><title>' + esc(title) + '</title><style>@page{size:' + size + ';margin:0}' + CSS + (extra || '') + '</style></head><body>' + body + '</body></html>';
}
const t12 = t => { if (!t) return ''; const [h, m] = t.split(':').map(Number); return (h % 12 || 12) + ':' + String(m).padStart(2, '0'); };

/* ---------- التقرير اليومي ---------- */
function daily(d, photos, cfg) {
  cfg = cfg || {}; const day = d.date ? B.dayName(d.date) : '', dt = d.date ? B.dmy(d.date) : '';
  let h = '<h2 class="c" style="text-decoration:underline;margin:3mm 0">التقرير اليومي</h2>' +
    '<div class="b">*اسم المدرسة:- ' + esc(B.schoolFull(d.school)) + '</div>' +
    '<table style="width:100%;margin:1mm 0 3mm" class="b"><tr><td>*اسم الموظف :- ' + esc(d.emp) + '</td><td>*الوظيفة:- ' + esc(d.job) + '</td></tr>' +
    '<tr><td>اليوم :- ' + esc(day) + '</td><td>*التاريخ :- <span class="ltr">' + esc((d.date || '').replace(/-/g, '/')) + '</span></td></tr></table>';
  h += '<table class="t"><thead><tr style="background:#d9d9d9"><th style="width:11%">البند</th><th style="width:47%"><div class="ltr" style="direction:rtl">اليوم ' + esc(day) + ' ' + esc(dt) + '</div><div>' + esc(t12(d.from)) + ' الى ' + esc(t12(d.to)) + '</div></th><th style="width:42%">الردود والملاحظات</th></tr></thead><tbody>';
  A.SECTIONS.forEach(sec => {
    let items = '', resp = '';
    sec.items.forEach((it, i) => {
      items += '<div class="b" style="margin:1mm 0">' + (i + 1) + '- ' + esc(it) + '</div>';
      if (sec.id === 'hr' && i === 0) {
        items += '<table class="t" style="font-size:7pt;margin:1mm 0"><tr>' + A.ATT.map(l => '<th>' + esc(l) + '</th>').join('') + '</tr><tr>' + A.ATT.map((l, k) => '<td class="c b" style="font-size:10pt">' + esc((d.att || [])[k] || '0') + '</td>').join('') + '</tr></table>';
      }
      const r = (d.f || {})[sec.id + '_' + i];
      if (r && r.trim()) resp += '<div class="b" style="margin:1mm 0">' + (i + 1) + '- ' + br(r.trim()) + '</div>';
    });
    h += '<tr><td class="c b">' + esc(sec.title) + '</td><td style="vertical-align:top">' + items + '</td><td style="vertical-align:top">' + resp + '</td></tr>';
  });
  h += '<tr><td class="c b" style="font-size:9pt">أحداث وما يستجد خلال الزيارة</td><td colspan="2" style="height:25mm;vertical-align:top">' + br(d.events || '') + '</td></tr></tbody></table>';
  if (photos && photos.length) {
    h += '<div class="brk"></div><table class="t" style="margin-top:3mm"><tr><td colspan="2" class="c" style="background:#5b9bd5;color:#f00;font-size:15pt;border:1px solid #000">ألبوم الصور من الزيارة</td></tr>';
    photos.forEach((p, i) => { h += '<tr style="break-inside:avoid"><td style="background:#5b9bd5;width:22%;vertical-align:bottom;text-decoration:underline" class="b">' + (i + 1) + ' – ' + esc((p.caption || '').trim() || 'متابعه') + '</td><td class="c" style="background:#5b9bd5"><img src="' + p.url + '" style="max-height:95mm;max-width:100%"></td></tr>'; });
    h += '</table>';
  }
  h += '<table style="width:100%;margin-top:14mm" class="b"><tr><td>مقدم التقرير :- ' + esc(d.emp) + '</td><td>يعتمد :- ' + esc(cfg.approver || '') + '</td></tr><tr><td>مسئول قطاع :- ' + esc(cfg.sector || '') + '</td><td>مدير ادارة المنسق</td></tr><tr><td style="padding-top:8mm">التوقيع/</td><td style="padding-top:8mm">التوقيع/</td></tr></table>';
  return page('تقرير_' + (d.school || '') + '_' + (d.date || ''), wrap(h, FOOT_D), 'A4 portrait');
}

/* ---------- التقرير الشهري (غلاف + جدول + ختام) ---------- */
function monthly(jobs, ym) {
  const [yy, mm] = ym.split('-').map(Number), Mn = MD.MONTHS[mm - 1];
  let body = '<div class="brk" style="position:relative;width:420mm;height:297mm"><img src="cover.jpg" style="width:420mm;height:297mm;display:block">' +
    '<div style="position:absolute;left:41.3%;width:19%;top:80.2%;height:6%;display:flex;align-items:center;justify-content:center;font-size:24pt;font-weight:bold;white-space:nowrap">شهر ' + esc(Mn) + ' ' + yy + 'م</div></div>';
  jobs.forEach((job, ji) => {
    const P = MD.prepare(job, ym), AG = P.AG, widths = AG ? [9.5, 6.7, 11.3, 39.4, 25.3, 7.8] : [9.5, 6.7, 11.3, 54.5, 10, 8];
    const span = (k, key) => { let n = 1; while (P.rows[k + n] && !P.rows[k + n][key]) n++; return n; };
    let t = '<table class="t" style="font-size:13pt"><colgroup>' + widths.map(w => '<col style="width:' + w + '%">').join('') + '</colgroup><thead>' +
      '<tr><th colspan="6" style="background:#ffd966;font-size:26pt;color:#2b2b00">' + esc(P.title) + '</th></tr>' +
      '<tr style="background:#b4c6e7;font-size:17pt"><th>م</th><th>اسم الملف</th><th>بنود الملف</th><th>ما تم انجازه</th><th>التفاصيل والاجراءات التى تمت</th><th>ملاحظات</th></tr></thead><tbody>';
    P.rows.forEach((r, k) => {
      const bg = 'background:#' + r.color;
      t += '<tr style="' + bg + '">' + (r.mStart ? '<td rowspan="' + span(k, 'mStart') + '" class="c b" style="' + bg + '">' + r.num + '</td>' : '') +
        (r.fStart ? '<td rowspan="' + span(k, 'fStart') + '" class="c b" style="' + bg + '"><div style="writing-mode:vertical-rl;transform:rotate(180deg);margin:auto;white-space:normal;max-height:120mm">' + esc(r.fname) + '</div></td>' : '') +
        '<td class="c b">' + esc(r.iname) + '</td><td class="b">' + r.qp.map(q => '<div>- ' + esc(q) + '</div>').join('') + '</td>' +
        '<td class="b" style="color:#002060">' + (r.dp.length ? r.dp.map(q => '<div>- ' + esc(q) + '</div>').join('') : '') + '</td><td class="b">' + r.nl.map(q => '<div>' + esc(q) + '</div>').join('') + '</td></tr>';
    });
    const N = Math.max(10, P.pts.length);
    for (let i = 0; i < N; i++) t += '<tr>' + (i === 0 ? '<td rowspan="' + N + '" class="c b"><div style="writing-mode:vertical-rl;transform:rotate(180deg);margin:auto;font-size:15pt">نقاط تحتاج اعادة النظر</div></td>' : '') + '<td class="c b">' + (i + 1) + '</td><td colspan="3" style="height:9mm">' + esc(P.pts[i] || '') + '</td><td></td></tr>';
    t += '</tbody></table><img src="closing.jpg" style="width:100%;margin-top:4mm">';
    body += wrap('<div style="padding:0 4mm">' + t + '</div>', FOOT_M) + (ji < jobs.length - 1 ? '<div class="brk"></div>' : '');
  });
  return page('التقرير_الشهري_' + Mn + '_' + yy, body, 'A3 landscape', '.bd{padding:2mm 10mm 0}.hb{width:50%;margin:0 auto}.fb{font-size:12pt}');
}

/* ---------- شيت الحضور والانصراف ---------- */
function attendance(o) {
  const P = X.period(o.ym), rows = X.rowsOf(o.days, P);
  let h = '<h3 class="c" style="margin:4mm 0 1mm;white-space:pre-wrap">مواعيد حضور وانصراف الاستاذ/ ' + esc(o.name) + ' &nbsp;&nbsp;&nbsp;&nbsp; ' + esc(o.job) + '</h3><div class="c b" style="margin-bottom:3mm">عن شهر ' + esc(P.M) + ' ' + P.y + ' في الفترة من ' + esc(X.dmy(P.from)) + ' الى ' + esc(X.dmy(P.to)) + '</div>' +
    '<table class="t" style="font-size:11pt"><tr style="background:#eee"><th>اليوم</th><th>التاريخ</th><th>المدرسة</th><th>موعد الحضور</th><th>موعد الانصراف</th><th>ملاحظات</th></tr>';
  rows.forEach(q => {
    const bg = q.off ? 'background:#ff0000;color:#fff' : '';
    h += '<tr class="c b" style="height:8mm"><td style="' + bg + '">' + q.day + '</td><td>' + esc(X.dmy(q.d)) + '</td><td style="' + bg + '">' + esc(q.place) + '</td><td style="' + bg + '">' + t12(q.i) + '</td><td style="' + bg + '">' + t12(q.o) + '</td><td style="' + bg + '">' + esc(q.n) + '</td></tr>';
  });
  return page('حضور_وانصراف_' + (o.name || ''), h + '</table>', 'A4 portrait', '.t td,.t th{padding:1mm 2mm}body{padding:8mm}');
}

/* ---------- جدول الأسبوع ---------- */
function schedule(o) {
  let h = '<h3 class="c" style="margin:4mm 0 1mm">جدول زيارات الأسبوع</h3><div class="c b" style="margin-bottom:3mm">' + esc(o.name) + ' — من ' + esc(o.fromLabel) + ' إلى ' + esc(o.toLabel) + '</div><table class="t" style="font-size:12pt"><tr style="background:#e8f1ea"><th>اليوم</th><th>المكان</th><th>الحضور</th><th>الانصراف</th><th>ملاحظات</th></tr>';
  o.days.forEach(q => {
    const bg = q.k === 'lv' ? 'background:#fdecea' : q.k === 'mis' ? 'background:#fff3cd' : '';
    h += '<tr style="' + bg + ';height:11mm"><td class="b">' + esc(q.day) + ' ' + esc(q.label) + '</td><td>' + esc(q.place) + '</td><td class="c">' + t12(q.i) + '</td><td class="c">' + t12(q.o) + '</td><td>' + esc(q.n) + '</td></tr>';
  });
  return page('جدول_الأسبوع_' + (o.name || ''), h + '</table>', 'A4 portrait', 'body{padding:8mm}');
}

/* ---------- الطباعة (حفظ كـ PDF) ---------- */
function print(title, html) {
  return new Promise(res => {
    const f = document.createElement('iframe');
    f.setAttribute('style', 'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0');
    document.body.appendChild(f);
    const w = f.contentWindow, d = w.document; d.open(); d.write(html); d.close();
    const old = document.title; let fin = false;
    const done = () => { if (fin) return; fin = true; document.title = old; setTimeout(() => f.remove(), 1500); res(); };
    Promise.all([...d.images].map(i => i.complete ? 0 : new Promise(r => { i.onload = i.onerror = r; }))).then(() => {
      document.title = String(title).replace(/\s+/g, '_');
      w.onafterprint = done;
      setTimeout(() => { try { w.focus(); w.print(); } catch (e) { done(); } setTimeout(done, 90000); }, 300);
    });
  });
}
root.PV = { daily, monthly, attendance, schedule, print };
})(typeof window !== 'undefined' ? window : globalThis);
