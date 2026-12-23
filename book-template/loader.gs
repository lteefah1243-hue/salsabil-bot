/* ================== قالب بوت الكتاب ==================
 * انسخ هذا الملف كله إلى مشروع Google Apps Script جديد، وعدّل بطاقة الكتاب فقط.
 * الشرح خطوة خطوة في README.md بجانب هذا الملف.
 * لا تكتب الرموز السرية هنا؛ مكانها: إعدادات المشروع ← خصائص النص البرمجي.
 */
const BOOK = {
  name: 'ضع اسم الكتاب كاملًا',
  shortName: 'ضع الاسم المختصر',       // يظهر في «اسأل …» و«بودكاست …»
  author: 'ضع اسم المؤلف',
  about: '',                            // تعريف قصير، مثل: وهو شرح على «…» في الفقه الشافعي
  channel: '@ضع_معرف_القناة',
  botUser: 'ضع معرف البوت بلا @',
  adminChat: 'ضع رقم حسابك',            // تعرفه بتشغيل myId
  fiqh: true,                           // false لكتاب ليس فيه أقوال وترجيح (عقيدة، تفسير، آداب…)
  dailyMax: 5,                          // عدد الفوائد في اليوم
  defaultKitab: '',                     // يُستعمل إن تُرك عمود «الكتاب» فارغًا
  examples: '',                         // أمثلة للبحث، مثل: نواقض الوضوء • صلاة المسافر
  askExample: '',                       // مثال لسؤال كامل
  hide: [],                             // أزرار تُخفى: 'quiz' و'hadith' و'listen'
  madhhab: '',                          // للفقه المذهبي، مثل: الشافعي
  madhhabMarks: []                      // عبارات الكتاب الدالة على قول المذهب، مثل: ['وهو المذهب']
};

const CODE_URL = 'https://raw.githubusercontent.com/lteefah1243-hue/salsabil-bot/main/salsabil.gs';
const CODE_CACHE_SEC = 300;   // يُعاد جلب الكود كل ٥ دقائق
let APP_ = null;

function app_() {
  if (APP_) return APP_;
  const cache = CacheService.getScriptCache();
  const props = PropertiesService.getScriptProperties();
  const join = (store, prefix, n) => {
    const keys = []; for (let i = 0; i < n; i++) keys.push(prefix + i);
    const got = store === 'c' ? cache.getAll(keys) : props.getProperties();
    return keys.every(k => got[k] != null) ? keys.map(k => got[k]).join('') : null;
  };
  let src = null;
  const cn = Number(cache.get('src_n') || 0);
  if (cn) src = join('c', 'src_', cn);
  if (!src) {
    try {
      const res = UrlFetchApp.fetch(CODE_URL + '?t=' + Date.now(), { muteHttpExceptions: true });
      if (res.getResponseCode() === 200 && res.getContentText().indexOf('function doPost') !== -1) src = res.getContentText();
    } catch (e) { console.error(e); }
    const pn = Number(props.getProperty('code_n') || 0);
    if (src) {
      // نسخة احتياطية في خصائص المشروع إن تعطّل GitHub يومًا
      const parts = src.match(/[\s\S]{1,4000}/g);
      if (join('p', 'code_', pn) !== src) {
        const o = {}; parts.forEach((p, i) => o['code_' + i] = p); o.code_n = String(parts.length);
        props.setProperties(o);
      }
      const cparts = src.match(/[\s\S]{1,45000}/g), co = { src_n: String(cparts.length) };
      cparts.forEach((p, i) => co['src_' + i] = p);
      cache.putAll(co, CODE_CACHE_SEC);
    } else if (pn) {
      src = join('p', 'code_', pn);
    }
  }
  if (!src) throw new Error('تعذّر تحميل كود البوت من GitHub ولا توجد نسخة احتياطية.');
  const names = [];
  src.replace(/^function\s+([A-Za-z0-9_$]+)\s*\(/gm, (m, n) => { names.push(n); return m; });
  APP_ = (new Function('BOOK', src + '\n;return {' + names.join(',') + '};'))(BOOK);
  return APP_;
}

/* الدوال التي تستدعيها تيليجرام والمشغّلات والصفحة والمحرر */
function doPost(e) { return app_().doPost(e); }
function doGet(e) { return app_().doGet(e); }
function newBookSheet() { return app_().newBookSheet(); }
function myId() { return app_().myId(); }
function checkBook() { return app_().checkBook(); }
function siteData() { return app_().siteData(); }
function postBatch() { return app_().postBatch(); }
function setup() { return app_().setup(); }
function testAdmin() { return app_().testAdmin(); }
function askSetWebhook() { return app_().askSetWebhook(); }
function askTest() { return app_().askTest(); }
function aiTest() { return app_().aiTest(); }
function cardTest() { return app_().cardTest(); }
function seasonPreview() { return app_().seasonPreview(); }
function pdfTest() { return app_().pdfTest(); }

/* شغّلها إن أردت أن يُطبَّق آخر تحديث فورًا دون انتظار ٥ دقائق */
function updateNow() {
  CacheService.getScriptCache().remove('src_n');
  APP_ = null;
  const n = Object.keys(app_()).length;
  console.log('✅ تم تحميل آخر نسخة من GitHub (' + n + ' دالة).');
}

/* لا تُستدعى أبدًا: وجودها يجعل Apps Script يطلب الصلاحيات التي يحتاجها الكود */
function scopes_() {
  SpreadsheetApp.openById; DocumentApp.create; DriveApp.getFileById; SlidesApp.openById;
  ScriptApp.newTrigger; UrlFetchApp.fetch; HtmlService.createHtmlOutput; LockService.getScriptLock;
}
