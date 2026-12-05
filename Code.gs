/**
 * استقبال درجات طالبات الصف العاشر (وحدة تصميم مواقع الويب) في Google Sheets
 * - يُرسل التقدم تلقائيًا بعد كل خطوة/سؤال (حتى لو لم تُكمل الطالبة المراحل).
 * - صف واحد لكل محاولة، يتحدث باستمرار، مع تفصيل كل مرحلة (✔ صحيحة ودرجتها / ✖ خاطئة).
 * - محاولتان فقط لكل طالبة، ويُغلق التسليم بعد الإرسال النهائي.
 * ---------------------------------------------------------------
 * الخطوات:
 * 1) الصقي هذا الكود كاملًا في Apps Script واحفظي (Ctrl+S)
 * 2) شغّلي الدالة setup مرة واحدة (وافقي على الصلاحيات)
 * 3) نشر (Deploy) ← إدارة عمليات النشر (Manage deployments) ← تعديل (قلم)
 *    ← الإصدار: إصدار جديد (New version) ← نشر. (الرابط /exec يبقى نفسه)
 * لفتح محاولة جديدة لطالبة: احذفي صفها من ورقة «المحاولات»، وصفها من ورقة «النتائج».
 */
const RESULTS = 'النتائج';
const ATTEMPTS = 'المحاولات';
const TZ = 'Asia/Muscat';
const MAX_ATTEMPTS = 2;
const DONE = 'مسلّمة';
const H_RES = ['آخر تحديث','أول حرفين','الاسم','الصف','رقم المحاولة','الحالة','النشاط العملي (20)','الاختبار القصير (10)','النشاط الإثرائي (10)','المجموع (40)','تفصيل النشاط العملي','تفصيل الاختبار القصير','تفصيل النشاط الإثرائي','المعرّف','المفتاح'];
const H_ATT = ['التاريخ والوقت','المفتاح','الصف','الاسم'];
const REPORT = 'التقرير';
const H_REP = ['المعرّف','المفتاح','الاسم','الصف','المحاولة','المرحلة','م','البند','النتيجة','الدرجة','من','ملاحظات','آخر تحديث'];
const TEXT_COLS_RES = [1,2,3,4,6,11,12,13,14,15];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [[RESULTS, H_RES, TEXT_COLS_RES], [ATTEMPTS, H_ATT, [1,2,3,4]], [REPORT, H_REP, [1,2,3,4,8,9,12,13]]].forEach(function (a) {
    const sh = ss.getSheetByName(a[0]) || ss.insertSheet(a[0]);
    // ترحيل: إن كانت الترويسة القديمة مختلفة تُفرَّغ الورقة (بيانات تجريبية فقط)
    if (sh.getLastRow() > 0 && String(sh.getRange(1, 1).getValue()) !== a[1][0] && a[0] === RESULTS) sh.clear();
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, a[1].length).setValues([a[1]])
      .setFontWeight('bold').setBackground('#0b6e4f').setFontColor('#ffffff').setHorizontalAlignment('center').setWrap(true);
    sh.setFrozenRows(1);
    a[2].forEach(function (c) { sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('@'); });
    sh.setColumnWidths(1, a[1].length, 130);
  });
  ss.getSheetByName(REPORT).setColumnWidths(8, 1, 320);
  ss.getSheetByName(REPORT).setColumnWidth(12, 380);
  const r = ss.getSheetByName(RESULTS);
  r.setColumnWidths(11, 3, 330);
  r.getRange(2, 11, r.getMaxRows() - 1, 3).setWrap(true).setVerticalAlignment('top');
  r.setColumnWidth(14, 90); r.setColumnWidth(15, 160);
}

function col_(sh, c) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, c, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
}
function status_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const att = col_(ss.getSheetByName(ATTEMPTS), 2).filter(function (x) { return x === key; }).length;
  const res = ss.getSheetByName(RESULTS), keys = col_(res, 15), st = col_(res, 6);
  let submitted = false;
  for (let i = 0; i < keys.length; i++) if (keys[i] === key && st[i] === DONE) { submitted = true; break; }
  return { attempts: att, submitted: submitted };
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'status') return out_(status_(String(p.key || '')));
  return out_({ ok: true, msg: 'خدمة استقبال النتائج تعمل' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const res = ss.getSheetByName(RESULTS), att = ss.getSheetByName(ATTEMPTS);
    if (!res || !att) return out_({ ok: false, error: 'شغّلي الدالة setup أولًا' });
    const key = clean_(d.key, 120), now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const st = status_(key);

    if (d.action === 'start') {
      if (st.submitted || st.attempts >= MAX_ATTEMPTS) return out_({ ok: false, blocked: true, attempts: st.attempts, submitted: st.submitted });
      att.appendRow([now, key, clean_(d.cls, 12), clean_(d.name, 60)]);
      return out_({ ok: true, attempts: st.attempts + 1 });
    }

    const isSubmit = d.action === 'submit';
    if (st.submitted) return out_({ ok: false, duplicate: isSubmit, locked: true, error: 'تم التسليم سابقًا' });
    if (isSubmit && st.attempts < 1) return out_({ ok: false, error: 'لا توجد محاولة مسجّلة' });

    const p = num_(d.practical, 20), q = num_(d.quiz, 10), r = num_(d.enrichment, 10);
    const status = isSubmit ? DONE : (String(d.status) === 'أنهت المراحل' ? 'أنهت المراحل' : 'جارية');
    const id = clean_(d.id, 60);
    const row = [now, clean_(d.two, 4), clean_(d.full, 60), clean_(d.cls, 12), num_(d.attempt, 2), status, p, q, r, p + q + r,
      clean_(d.d1, 1200), clean_(d.d2, 1200), clean_(d.d3, 1200), id, key];
    const idx = col_(res, 14).indexOf(id);
    if (idx === -1) res.appendRow(row);
    else res.getRange(idx + 2, 1, 1, row.length).setValues([row]);
    if (Array.isArray(d.items) && d.items.length) writeReport_(ss, id, key, d, now);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/** يكتب بنود التقرير (صف لكل بند) ويحدّثها في مكانها لنفس المحاولة */
function writeReport_(ss, id, key, d, now) {
  let sh = ss.getSheetByName(REPORT);
  if (!sh) { setup(); sh = ss.getSheetByName(REPORT); }
  const rows = d.items.slice(0, 60).map(function (x) {
    return [id, key, clean_(d.full || d.two, 60), clean_(d.cls, 12), num_(d.attempt, 2), num_(x.stage, 3), num_(x.no, 99),
      clean_(x.item, 200), clean_(x.res, 20), num_(x.got, 20), num_(x.max, 20), clean_(x.note, 300), now];
  });
  const first = col_(sh, 1).indexOf(id);
  if (first === -1) sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  else sh.getRange(first + 2, 1, rows.length, rows[0].length).setValues(rows);
}

function num_(v, max) { v = Number(v); return isFinite(v) ? Math.min(Math.max(Math.round(v * 2) / 2, 0), max) : 0; }
function clean_(v, n) {
  v = String(v == null ? '' : v).trim().slice(0, n);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // حماية من حقن المعادلات
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
