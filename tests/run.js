/* اختبار المحرك ببيئة Google وتيليجرام وهمية (لا يتصل بالشبكة).
 * node tests/run.js              يختبر كتابًا جديدًا عبر المحمّل، ويتأكد أن لا أثر للسلسبيل فيه
 * node tests/run.js نسخة_قديمة.gs   ويقارن أيضًا كل ما يرسله بوت السلسبيل بين النسختين */
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert');
const root = path.join(__dirname, '..'), read = f => fs.readFileSync(f, 'utf8');
const engine = read(path.join(root, 'salsabil.gs'));

const T = (bab, title, win) => ['📚 ' + bab, '✦ ' + title, '', '🔹 القول الأول: نعم، وهو المذهب.', 'الدليل:', '- قال: «نص تجريبي للحديث هنا» (١)', '',
  '🔹 القول الثاني: لا.', 'الدليل:', '- دليل آخر', '', '⚖️ الترجيح: القول ' + win, 'سببه: كذا.', '', '📖 المرجع ١/٢٥', 'ــــــــــ', '(١) رواه البخاري (١)، ومسلم (٢).'].join('\n');
const table = () => [['', '', '', '', ''], ['1', T('باب المياه', 'مسألة أولى', 'الثاني'), '11', '', ''], ['2', T('باب المياه', 'مسألة ثانية', 'الأول'), '12', '', ''],
  ['3', T('باب مسح الخفين', 'المسح في المطر', 'الثاني'), '13', '', ''], ['4', T('باب مسح الخفين', 'مسألة رابعة', 'الثاني'), '', '', ''],
  ['5', T('باب الأذان', 'مسألة خامسة', 'الأول'), '', '', 'كتاب الصلاة'], ['6', T('باب الأذان', 'مسألة سادسة', 'الثاني'), '', '', 'كتاب الصلاة']];

function world(props, hour) {
  const log = [], cache = {}, sheets = {};
  const deep = name => new Proxy(function () {}, {              // كائن وهمي يسجل ما يُستدعى عليه
    get: (_, k) => k === Symbol.toPrimitive ? () => 1 : k === 'getId' ? () => 'ID' : k === 'getPageWidth' ? () => 405 : k === 'getPageHeight' ? () => 720 : deep(name + '.' + String(k)),
    apply: (_, __, a) => { log.push([name, a.map(x => typeof x === 'function' ? 'fn' : typeof x === 'object' && x ? 'obj' : x)]); return /getParagraphs$/.test(name) ? [deep('p')] : deep(name + '()'); } });
  const mk = (name, data) => {
    const s = { data, getName: () => name, setName: n => { name = n; }, getLastRow: () => data.length, appendRow: r => data.push(r), setRightToLeft() {}, hideSheet() {}, setFrozenRows() {},
      getDataRange: () => ({ getValues: () => data.map(r => r.slice()) }),
      getRange: (a, b, c, d) => {
        if (typeof a === 'string') return { getValue: () => (data.A1 || ''), getValues: () => [[5], ['تشغيل'], [''], [''], ['']], setValues: v => { data.site = v; } };
        return { getValues: () => data.slice(a - 1, a - 1 + (c || 1)).map(r => r.slice(b - 1, b - 1 + (d || 1))), setValue: v => { data[a - 1][b - 1] = v; log.push(['cell', a, b, v]); }, setValues: v => { data[a - 1] = v[0]; } };
      } };
    return s;
  };
  let id = 100;
  const list = [mk('main', table()), mk('site', [])];
  const ss = { getSheets: () => list, getSheetByName: n => list.find(s => s.getName() === n) || null, insertSheet: n => { const s = mk(n, []); list.push(s); return s; }, getId: () => 'NEW', getUrl: () => 'URL' };
  const blob = { getBytes: () => [1], setName(n) { log.push(['blob', n]); return this; } };
  const wav = Buffer.from([1, 0, 2, 0]).toString('base64');
  class D extends Date { constructor(...a) { a.length ? super(...a) : super(2026, 11, 23, hour, 0, 0); } static now() { return 1.79e12; } }
  const M = Object.create(Math); M.random = () => 0;
  const g = { Date: D, Math: M, console: { log: (...a) => log.push(['log', ...a]), error: e => log.push(['error', String(e && e.message || e)]) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => k in props ? props[k] : null, setProperty: (k, v) => { props[k] = String(v); log.push(['prop', k, String(v)]); }, setProperties: o => Object.assign(props, o), getProperties: () => ({ ...props }), deleteProperty: k => { delete props[k]; }, getKeys: () => Object.keys(props) }) },
    CacheService: { getScriptCache: () => ({ get: k => k in cache ? cache[k] : null, put: (k, v) => { cache[k] = v; }, remove: k => { delete cache[k]; }, getAll: ks => Object.fromEntries(ks.filter(k => k in cache).map(k => [k, cache[k]])), putAll: o => Object.assign(cache, o) }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock() {} }), getUserLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    SpreadsheetApp: { openById: i => { assert(i, 'openById بلا رقم'); log.push(['open', i]); return ss; }, flush() {}, create: n => { log.push(['createSheet', n]); list.length = 0; list.push(mk('main', [])); return ss; } },
    ScriptApp: { getProjectTriggers: () => [], newTrigger: n => { log.push(['trigger', n]); return deep('trigger'); }, getOAuthToken: () => 'O', TriggerSource: { CLOCK: 1 } },
    Session: { getScriptTimeZone: () => 'Asia/Riyadh' },
    Utilities: { formatDate: () => '2026-12-23', sleep() {}, base64Encode: () => 'AA', base64Decode: b => [...Buffer.from(b, 'base64')].map(x => x > 127 ? x - 256 : x), newBlob: (b, t, n) => { log.push(['newBlob', n]); return blob; } },
    HtmlService: { createHtmlOutput: h => { log.push(['html', h]); return deep('html'); } },
    DocumentApp: { create: n => { log.push(['doc', n]); return deep('doc'); }, HorizontalAlignment: { LEFT: 1, RIGHT: 2, CENTER: 3, JUSTIFY: 4 } },
    DriveApp: { getFileById: () => ({ getAs: () => blob, setTrashed() {} }) }, SlidesApp: { create: n => { log.push(['slides', n]); return { getId: () => 'P', getPageWidth: () => 405, getPageHeight: () => 720 }; }, openById: () => ({ getId: () => 'P', getPageWidth: () => 405, getPageHeight: () => 720 }) },
    UrlFetchApp: { fetch: (u, o) => {
      if (/raw\.githubusercontent/.test(u)) return { getResponseCode: () => 200, getContentText: () => engine };
      log.push(['fetch', u, o && (typeof o.payload === 'string' ? JSON.parse(o.payload) : o.payload)]);
      let r = { ok: true, result: { message_id: ++id, username: 'mybook_bot', id: 7, status: 'administrator', can_post_messages: true, file_path: 'x', photo: [{ file_id: 'ph' }], document: { file_id: 'd' }, audio: { file_id: 'a' } } };
      if (/\/models\?/.test(u)) r = { models: [{ name: 'models/gemini-3-flash', supportedGenerationMethods: ['generateContent'] }] };
      else if (/generateContent/.test(u)) r = { candidates: [{ content: { parts: [/AUDIO/.test(o.payload) ? { inlineData: { mimeType: 'audio/L16;rate=24000', data: wav } } : { text: /JSON فقط/.test(o.payload) ? '{"rows":[3,4]}' : /حوارًا/.test(o.payload) ? 'المقدم: ' + 'كلام '.repeat(50) + '\nالشارح: جواب' : 'نص الجواب' }] } }] };
      else if (/open-meteo/.test(u)) r = { results: [{ name: 'تبوك', latitude: 1, longitude: 2 }], current: {}, daily: { precipitation_sum: [5], weather_code: [61], temperature_2m_min: [2], temperature_2m_max: [10], wind_speed_10m_max: [9], windspeed_10m_max: [9] } };
      return { getResponseCode: () => 200, getContentText: () => JSON.stringify(r), getBlob: () => blob };
    } } };
  g.globalThis = g;
  return { g, log, list, props };
}
const load = (src, w) => { const names = [...src.matchAll(/^function\s+([A-Za-z0-9_$]+)\s*\(/gm)].map(m => m[1]); return vm.runInNewContext(src + '\n;({' + names.join(',') + '})', w.g); };

/* يمر على كل ميزات البوت */
function drive(app, admin, channel) {
  let u = 0;
  const say = (text, x) => app.doPost({ postData: { contents: JSON.stringify({ update_id: ++u, message: { chat: { id: 9 }, from: { id: 9, first_name: 'س' }, text, ...x } }) } });
  const tap = data => app.doPost({ postData: { contents: JSON.stringify({ update_id: ++u, callback_query: { id: 'q', data, message: { chat: { id: 9 }, message_id: 5 } } }) } });
  ['/start', '/index', '/random', '/quiz', '/season', '/khilaf', '/hadith', '/weather', 'تبوك', '/weather', '/ask', 'السلام عليكم', 'المسح المطر', 'زززز', 'ما حكم المسح على الخفين في المطر؟', 'حديث نص تجريبي', '/start m3', '/start w', '/listen', '2-3', 'قف'].forEach(t => say(t));
  say('✦ مسألة أولى', { forward_origin: { type: 'channel', chat: { username: channel }, message_id: 11 } });
  app.doPost({ postData: { contents: JSON.stringify({ update_id: ++u, message: { chat: { id: 9 }, from: { id: 9 }, voice: { file_id: 'f', duration: 5 } } }) } });
  app.doPost({ postData: { contents: JSON.stringify({ update_id: ++u, inline_query: { id: 'i', query: 'المطر' } }) } });
  ['r:3', 'K', 'k:0', 'b:0:0:0', 'q', 'c:3', 's:0', 'pm:3', 'pb:0:0', 'pk:0', 'v:3', 'va', 'xk', 'x:0:0', 'hm', 'hs:bm:0', 'hi:0', 'wo'].forEach(tap);
  ['/menu', '/stats', '/podcast', '/podcast2', '/pinwhere', '/buttons'].forEach(t => say(t, { chat: { id: admin }, from: { id: admin } }));
  ['setup', 'testAdmin', 'askSetWebhook', 'postBatch', 'postBatch', 'seasonPreview', 'weatherDaily_', 'siteData', 'doGet'].forEach(f => app[f] && app[f]({}));
}
const keys = () => ({ BOT_TOKEN: 'B', ASK_TOKEN: 'A', GEMINI_KEY: 'G', WEBAPP_URL: 'https://x' });

/* ١) السلسبيل: مطابقة تامة للنسخة القديمة */
if (process.argv[2]) for (const hour of [7, 19]) {
  const run = src => { const w = world(keys(), hour); w.list[1].data.A1 = '<html>'; drive(load(src, w), '5403719', 'salsabil_fawaid'); return w.log; };
  const a = run(read(process.argv[2])), b = run(engine);
  a.forEach((x, i) => assert.deepStrictEqual(JSON.stringify(b[i]), JSON.stringify(x)));
  assert.strictEqual(b.length, a.length);
  console.log('✅ السلسبيل مطابق للنسخة السابقة (الساعة ' + hour + '): ' + a.length + ' عملية، منها أخطاء مسجلة: ' + a.filter(x => x[0] === 'error').length);
  a.filter(x => x[0] === 'error').forEach(x => console.log('   ', x[1]));
}

/* ٢) كتاب جديد عبر المحمّل نفسه */
const tpl = read(path.join(root, 'book-template', 'loader.gs'));
for (const fiqh of [true, false]) for (const hour of [7, 19]) {
  const card = { name: 'كتاب التجربة الكبير', shortName: 'التجربة', author: 'فلان', channel: '@mybook', botUser: 'mybook_bot', adminChat: '777', fiqh };
  const src = tpl.replace(/const BOOK = \{[\s\S]*?\n\};/, () => 'const BOOK = ' + JSON.stringify(card) + ';');
  const w = world({ ...keys(), SHEET_ID: 'MINE' }, hour);
  const L = load(src, w), app = vm.runInContext ? L.app_() : null;
  assert(/كل شيء جاهز/.test(L.checkBook()), L.checkBook());
  drive({ ...app, doPost: L.doPost, postBatch: L.postBatch }, '777', 'mybook');
  const leak = w.log.map(x => JSON.stringify(x)).filter(x => /سلسبيل|salsabil|الخثلان|حنبل|حنابل|دليل الطالب|شرح الدليل|5403719|1ciukcs|undefined|\bnull\b.*مسألة/.test(x));
  assert.deepStrictEqual(leak, []);
  const errs = w.log.filter(x => x[0] === 'error'); assert.deepStrictEqual(errs, []);
  assert(w.log.filter(x => x[0] === 'open').every(x => x[1] === 'MINE'));
  const posts = w.log.filter(x => x[0] === 'fetch' && x[2] && x[2].chat_id === '@mybook' && /فائدة اليوم/.test(x[2].text || ''));
  assert.strictEqual(posts.length, 3); assert(posts[0][2].text.includes('(٤)'), posts[0][2].text);
  console.log('✅ كتاب جديد ' + (fiqh ? '(فقه)' : '(عام)') + ' الساعة ' + hour + ': ' + w.log.length + ' عملية بلا أثر للسلسبيل');
}

/* ٣) بطاقة ناقصة لا تنشر ولا تقع على جدول السلسبيل، والجدول الجديد يُنشأ */
{
  const w = world(keys(), 7), L = load(tpl, w);
  assert.throws(() => L.setup(), /غير مكتملة/); assert.throws(() => L.askSetWebhook(), /غير مكتملة/); assert.throws(() => L.postBatch());
  assert(!w.log.some(x => /1ciukcs|salsabil_fawaid|5403719/.test(JSON.stringify(x))));
  L.newBookSheet(); assert.strictEqual(w.props.SHEET_ID, 'NEW');
  assert.deepStrictEqual(w.list.map(s => s.getName()), ['الفوائد', 'مثال', 'site']); assert.strictEqual(w.list[0].data.length, 1);
  console.log('✅ البطاقة الناقصة تُرفض، والجدول الجديد يُنشأ');
}
