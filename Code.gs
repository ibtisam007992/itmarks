/**
 * استقبال درجات طالبات الصف العاشر (وحدة تصميم مواقع الويب) في Google Sheets
 * مع تحديد محاولتين فقط لكل طالبة، ومنع التسليم أكثر من مرة.
 * ---------------------------------------------------------------
 * الخطوات:
 * 1) افتحي Google Sheets جديدًا ← الإضافات (Extensions) ← Apps Script
 * 2) احذفي الكود الموجود والصقي هذا الكود كاملًا ثم احفظي (Ctrl+S)
 * 3) شغّلي الدالة setup مرة واحدة (وافقي على الصلاحيات) لإنشاء الأوراق والأعمدة
 * 4) نشر (Deploy) ← نشر جديد (New deployment) ← النوع: تطبيق ويب (Web app)
 *      - Execute as: Me (أنا)
 *      - Who has access: Anyone (أي شخص)
 *    ثم انسخي رابط /exec وضعيه في المتغير SCRIPT_URL داخل ملف index.html
 * عند تعديل الكود لاحقًا: Deploy ← Manage deployments ← تعديل ← إصدار جديد (New version).
 * لفتح محاولة جديدة لطالبة: احذفي صفها من ورقة «المحاولات» (وصفها من ورقة «النتائج» إن سلّمت).
 */
const RESULTS = 'النتائج';
const ATTEMPTS = 'المحاولات';
const TZ = 'Asia/Muscat';
const MAX_ATTEMPTS = 2;
const H_RES = ['التاريخ والوقت','أول حرفين من الاسم','الاسم (اختياري)','الصف','النشاط العملي (20)','الاختبار القصير (10)','النشاط الإثرائي (10)','المجموع (40)','المعرّف','المفتاح','رقم المحاولة'];
const H_ATT = ['التاريخ والوقت','المفتاح','الصف','الاسم'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  [[RESULTS, H_RES, [1,2,3,4,9,10]], [ATTEMPTS, H_ATT, [1,2,3,4]]].forEach(function (a) {
    const sh = ss.getSheetByName(a[0]) || ss.insertSheet(a[0]);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, a[1].length).setValues([a[1]])
      .setFontWeight('bold').setBackground('#0b6e4f').setFontColor('#ffffff').setHorizontalAlignment('center');
    sh.setFrozenRows(1);
    a[2].forEach(function (c) { sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('@'); }); // نص عادي
    sh.setColumnWidths(1, a[1].length, 150);
  });
}

function col_(sh, c) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, c, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
}
function count_(arr, v) { return arr.filter(function (x) { return x === v; }).length; }

function status_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return {
    attempts: count_(col_(ss.getSheetByName(ATTEMPTS), 2), key),
    submitted: col_(ss.getSheetByName(RESULTS), 10).indexOf(key) !== -1
  };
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

    // submit
    if (st.submitted) return out_({ ok: false, duplicate: true, error: 'تم التسليم سابقًا' });
    if (st.attempts < 1) return out_({ ok: false, error: 'لا توجد محاولة مسجّلة' });
    const p = num_(d.practical, 20), q = num_(d.quiz, 10), r = num_(d.enrichment, 10);
    res.appendRow([now, clean_(d.two, 4), clean_(d.full, 60), clean_(d.cls, 12), p, q, r, p + q + r, clean_(d.id, 60), key, st.attempts]);
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function num_(v, max) { v = Number(v); return isFinite(v) ? Math.min(Math.max(Math.round(v * 2) / 2, 0), max) : 0; }
function clean_(v, n) {
  v = String(v == null ? '' : v).trim().slice(0, n);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // حماية من حقن المعادلات
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
