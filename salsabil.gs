/* ================== بطاقة الكتاب ==================
 * هذا المحرك واحد لكل الكتب. إن مرّر المحمّل بطاقة باسم BOOK عمل البوت لذلك الكتاب،
 * وإلا عمل لـ«السلسبيل». وكتاب له بطاقة لا يأخذ شيئًا من هوية السلسبيل ولو نقصت بطاقته.
 * شرح الحقول في: book-template/README.md
 */
const SALSABIL_BOOK = {
  sheetId: '1ciukcs7808TMXknHsHebRJ9rReyZb7gTvs5iG-PGBiM',
  channel: '@salsabil_fawaid',
  adminChat: '5403719',
  botUser: 'salsabil_ask_bot',
  name: 'السلسبيل في شرح الدليل',
  shortName: 'السلسبيل',
  author: 'أ. د. الشيخ سعد بن تركي الخثلان',
  about: 'وهو شرح على «دليل الطالب» في الفقه الحنبلي',
  fiqh: true,
  madhhab: 'الحنبلي',
  madhhabMarks: ['وهو المذهب', 'هو المذهب', 'الصحيح من مذهب الحنابلة', 'المشهور عند الحنابلة', 'المذهب عند الحنابلة', 'وهو مذهب الحنابلة'],
  matnAuthor: 'صاحب الدليل',
  defaultKitab: 'كتاب الطهارة',
  firstRow: 5,
  numberOffset: 2,
  dailyMax: 5,
  examples: 'المسح على الجوارب • نواقض الوضوء • صلاة المسافر • زكاة الحلي',
  askExample: 'ولدتُ ولادة قيصرية، ونزلت علامة الطهر بعد الأربعين بثلاثة أيام فاغتسلت، ثم رجع الدم. هل هو استحاضة أو نفاس؟',
  fileSlug: 'salsabil'
};
const IS_TEMPLATE = typeof BOOK !== 'undefined' && !!BOOK;
const BK = IS_TEMPLATE ? BOOK : SALSABIL_BOOK;

const SHEET_ID = BK.sheetId || (IS_TEMPLATE && PropertiesService.getScriptProperties().getProperty('SHEET_ID')) || '';
const CHANNEL = String(BK.channel || '');
const CHANNEL_URL = 'https://t.me/' + CHANNEL.replace('@', '') + '/';
const ADMIN_CHAT = String(BK.adminChat || '');
const BM_BOT = String(BK.botUser || '').replace('@', '');
const BOOK_NAME = BK.name || 'الكتاب';
const BOOK_SHORT = BK.shortName || BOOK_NAME;
const BOT_TITLE = BK.botTitle || 'اسأل ' + BOOK_SHORT;
const PODCAST = BK.podcastTitle || 'بودكاست ' + BOOK_SHORT;
const FIQH = BK.fiqh !== false;              // كتاب فقه فيه أقوال وترجيح، أو كتاب عام
const FILE_SLUG = BK.fileSlug || 'book';
const FIRST_ROW = BK.firstRow || 2;          // أول صف يُنشر من الجدول
const NUM_OFFSET = BK.numberOffset === undefined ? 1 : BK.numberOffset;   // رقم الفائدة = رقم الصف − هذا
const DEFAULT_KITAB = BK.defaultKitab || BOOK_NAME;
const EXAMPLES = BK.examples || '';
const ASK_EXAMPLE = BK.askExample || 'ما أهم ما ذكره المؤلف في أول الكتاب؟';
const HIDDEN = BK.hide || (FIQH ? [] : ['quiz']);   // ميزات تُخفى أزرارها: quiz hadith listen
const shown_ = f => HIDDEN.indexOf(f) === -1;

function setup() {
  bookRequire_();
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('postBatch').timeBased().everyDays(1).atHour(6).nearMinute(45).create();
  ScriptApp.newTrigger('postBatch').timeBased().everyDays(1).atHour(18).nearMinute(30).create();
  sendTelegram_(ADMIN_CHAT, '✅ تم ضبط نشر فوائد ' + BOOK_SHORT + ' (كل المجلدات): دفعة صباحية ودفعة مسائية يوميًّا.', 'plain');
}

function testAdmin() {
  sendTelegram_(ADMIN_CHAT, 'تجربة: البوت متصل بنجاح ✅', 'plain');
}

/* عدد الفوائد في اليوم كله (صباحًا ومساءً معًا) */
const DAILY_MAX = BK.dailyMax || 5;

/* الإعدادات من ورقة site: B1 = (لم يعد مستعملًا؛ العدد اليومي في DAILY_MAX)، B2 = تشغيل / إيقاف */
function settings_() {
  try {
    const v = SpreadsheetApp.openById(SHEET_ID).getSheetByName('site').getRange('B1:B5').getValues();
    const n = Number(v[0][0]);
    const off = i => String(v[i][0]).trim() === 'إيقاف';
    return { batch: n >= 1 && n <= 30 ? n : 5, paused: off(1), seasonOff: off(2), podcastOff: off(3), weatherOff: off(4) };
  } catch (e) {
    return { batch: 5, paused: false, seasonOff: false, podcastOff: false, weatherOff: false };
  }
}

function sheet_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
}

function postBatch() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    const conf = settings_();
    if (conf.paused) return;
    // لا يزيد المجموع اليومي على DAILY_MAX مهما تكرر التشغيل: أكثره صباحًا والباقي مساءً
    const props = PropertiesService.getScriptProperties();
    const dayKey = 'daily_' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const postedToday = Number(props.getProperty(dayKey) || 0);
    const left = Math.max(0, DAILY_MAX - postedToday);
    const BATCH = new Date().getHours() < 12 ? Math.min(Math.ceil(DAILY_MAX / 2), left) : left;
    const sh = sheet_();
    const last = sh.getLastRow();
    const data = sh.getRange(1, 1, last, 5).getValues(); // A..E
    const cell = r => data[r - 1];
    const kitabOf = r => (r <= last && String(cell(r)[4] || '').trim()) || DEFAULT_KITAB;

    if (BATCH <= 0) {                                   // اكتمل نصيب اليوم
      seasonDaily_(conf);
      morningExtras_(conf, [], data);
      return;
    }
    const rows = [];
    for (let r = FIRST_ROW; r <= last && rows.length < BATCH; r++) {
      const [a, b, c] = cell(r);
      if (String(a).trim() !== '' && String(c).trim() === '') rows.push(r);
    }
    if (rows.length === 0) {
      sendTelegram_(ADMIN_CHAT, 'تنبيه: انتهت فوائد ' + BOOK_SHORT + ' المحمّلة في الجدول؛ لا يوجد ما يُنشر.', 'plain');
      seasonDaily_(conf);
      morningExtras_(conf, [], data);
      return;
    }

    for (const r of rows) {
      const text = String(cell(r)[1] || '').trim();
      if (!text) {
        sendTelegram_(ADMIN_CHAT, 'تنبيه: فائدة ' + BOOK_SHORT + ' (صف ' + r + ') نصها فارغ في الجدول.', 'plain');
        return;
      }
      const bab = babName_(text);
      const kitab = kitabOf(r);
      const msg = '🌿 فائدة اليوم (' + arabicDigits_(r - NUM_OFFSET) + ') من «' + BOOK_NAME + '» — ' + kitab + '\n'
                + text + '\n\n' + hashtag_(bab);
      const id = sendTelegram_(CHANNEL, msg, 'plain', bmMarkup_(r));
      sh.getRange(r, 3).setValue(id);
      data[r - 1][2] = id;
      SpreadsheetApp.flush();
      props.setProperty(dayKey, String(Number(props.getProperty(dayKey) || 0) + 1));

      const hasNext = r < last && String(cell(r + 1)[1] || '').trim() !== '';
      const nextText = hasNext ? String(cell(r + 1)[1]).trim() : '';
      const babDone = !hasNext || babName_(nextText) !== bab || kitabOf(r + 1) !== kitab;
      if (babDone) {
        const idxId = postBabIndex_(data, r, bab, kitab, kitabOf);
        sh.getRange(r, 4).setValue(idxId);
        data[r - 1][3] = idxId;
        sendTelegram_(ADMIN_CHAT, 'نُشر فهرس باب ' + bab + ' في القناة؛ ثبّته إن أحببت: ' + CHANNEL_URL + idxId, 'plain');
      }
      if (hasNext && kitabOf(r + 1) !== kitab) {
        const kId = postKitabIndex_(data, r, kitab, kitabOf);
        sendTelegram_(ADMIN_CHAT, 'نُشر فهرس ' + kitab + ' في القناة: ' + CHANNEL_URL + kId, 'plain');
      }
      if (!hasNext) {
        sendTelegram_(ADMIN_CHAT, 'تنبيه: نُشرت آخر فائدة محمّلة في الجدول (صف ' + r + '). حمّل المجلد التالي.', 'plain');
      }
    }
    seasonDaily_(conf);
    morningExtras_(conf, rows, data);
  } catch (e) {
    try { sendTelegram_(ADMIN_CHAT, 'تنبيه: تعذّر نشر دفعة ' + BOOK_SHORT + ': ' + e.message, 'plain'); } catch (_) {}
    throw e;
  } finally {
    lock.releaseLock();
  }
}

function postBabIndex_(data, lastRow, bab, kitab, kitabOf) {
  // يبدأ من آخر صف ويرجع ما دام الباب نفسه
  let start = lastRow;
  while (start - 1 >= 2) {
    const t = String(data[start - 2][1] || '').trim();
    if (!t || babName_(t) !== bab || kitabOf(start - 1) !== kitab) break;
    start--;
  }
  const items = [];
  for (let r = start; r <= lastRow; r++) {
    const [a, b, c] = data[r - 1];
    if (String(c).trim() === 'مستبعد') continue;
    items.push({ title: titleOf_(String(b)), id: String(c).trim() });
  }
  const head = '🗂 <b>فهرس باب «' + esc_(bab) + '»</b>\n' + esc_(kitab) + ' — «' + BOOK_NAME + '»\n\n';
  const foot = '\nاضغط على المسألة لتنتقل إلى فائدتها.\n#فهرس ' + hashtag_(bab);
  const lines = items.map((it, i) => arabicDigits_(i + 1) + '. ' +
    (/^\d+$/.test(it.id)
      ? '<a href="' + CHANNEL_URL + it.id + '">' + esc_(it.title) + '</a>'
      : esc_(it.title)));
  return sendChunks_(head, lines, foot, '🗂 <b>تابع فهرس باب «' + esc_(bab) + '»</b>\n\n');
}

function postKitabIndex_(data, lastRow, kitab, kitabOf) {
  const babs = [];
  for (let r = 2; r <= lastRow; r++) {
    if (kitabOf(r) !== kitab) continue;
    const t = String(data[r - 1][1] || '').trim();
    const d = String(data[r - 1][3] || '').trim();
    if (t && /^\d+$/.test(d)) babs.push({ name: babName_(t), id: d });
  }
  const head = '📚 <b>فهرس ' + esc_(kitab) + '</b>\n«' + BOOK_NAME + '»\n\n';
  const foot = '\nاضغط على الباب لتنتقل إلى فهرسه.\n#فهرس_' + kitab.replace(/\s+/g, '_');
  const lines = babs.map((b, i) => arabicDigits_(i + 1) + '. <a href="' + CHANNEL_URL + b.id + '">' + esc_(b.name) + '</a>');
  return sendChunks_(head, lines, foot, '📚 <b>تابع فهرس ' + esc_(kitab) + '</b>\n\n');
}

function sendChunks_(head, lines, foot, contHead) {
  const msgs = [];
  let cur = head;
  for (const l of lines) {
    if ((cur + l + '\n' + foot).length > 3800) { msgs.push(cur); cur = contHead; }
    cur += l + '\n';
  }
  msgs.push(cur + foot);
  let first = null;
  for (const m of msgs) {
    const id = sendTelegram_(CHANNEL, m, 'html');
    if (first === null) first = id;
  }
  return first;
}

function sendTelegram_(chat, text, mode, markup) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) throw new Error('لم يُضبط BOT_TOKEN في خصائص النص البرمجي');
  const payload = { chat_id: chat, text: text, disable_web_page_preview: true };
  if (mode === 'html') payload.parse_mode = 'HTML';
  if (markup) payload.reply_markup = markup;
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  const j = JSON.parse(res.getContentText());
  if (!j.ok) throw new Error('Telegram: ' + j.description);
  return j.result.message_id;
}

function babName_(text) {
  return text.split('\n')[0].replace(/^📚\s*/, '').trim();
}
function titleOf_(text) {
  const l = text.split('\n').find(x => x.trim().startsWith('✦'));
  return l ? l.trim().replace(/^✦\s*/, '') : babName_(text);
}
function hashtag_(name) {
  return '#' + name.replace(/\s+/g, '_').replace(/[^\p{L}\p{N}_]/gu, '');
}
function arabicDigits_(n) {
  return String(n).replace(/\d/g, d => '٠١٢٣٤٥٦٧٨٩'[d]);
}
function esc_(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
/* ================== بوت «اسأل السلسبيل» — الإصدار الثاني ==================
 * يُلصق في آخر الكود الموجود (لا تحذف كود النشر اليومي).
 * الخصائص المطلوبة: ASK_TOKEN (رمز البوت)، WEBAPP_URL (رابط تطبيق الويب).
 */

const ASK_MAX_RESULTS = 6;
const ASK_PAGE = 8;
const ASK_LOG_SHEET = 'سجل البوت';
const ASK_BTN = { ai: '🤖 اسأل بسؤالك', khilaf: '📌 مخالفات المذهب', hadith: '📜 فهرس الأحاديث', weather: '🌦️ أحكام الطقس', season: '🗓️ مسائل الموسم', idx: '📚 الفهرس', rnd: '🎲 فائدة عشوائية', quiz: '🧠 اختبرني', listen: '🎧 استمع لفوائد', help: 'ℹ️ طريقة الاستعمال' };
const ASK_STOP = new Set(('ما ماذا هل حكم في من على عن الى إلى او أو و ثم اذا إذا ان أن إن هو هي هذا هذه ذلك تلك التي الذي ' +
  'كيف متى لماذا لم لا يجوز يجب يصح مع بعد قبل عند كل بين اريد أريد ابي ابغى غير سؤال مسألة مساله السلام عليكم شيخ يا').split(' ').map(w => askNorm_(w)));

/* ---------- استقبال رسائل تلجرام ---------- */
function doPost(e) {
  try {
    const u = JSON.parse(e.postData.contents);
    const cache = CacheService.getScriptCache();
    const key = 'u' + u.update_id;
    if (cache.get(key)) return;          // منع التكرار
    cache.put(key, '1', 21600);
    if (u.message && u.message.text) askHandleText_(u.message);
    else if (u.message && (u.message.voice || u.message.audio)) askVoice_(u.message);
    else if (u.callback_query) askHandleCallback_(u.callback_query);
    else if (u.inline_query) askHandleInline_(u.inline_query);
  } catch (err) {
    console.error(err);
  }
}

/* ---------- الرسائل النصية ---------- */
function askHandleText_(m) {
  const chat = m.chat.id;
  let q = String(m.text).trim();
  if (/^\/\s*[A-Za-z]/.test(q)) q = q.replace(/^\/\s*/, '/').replace(/^\/[A-Za-z_]+/, c => c.toLowerCase()).replace(/@\w+bot\b/i, '');   // /Start و / start ← /start
  if (/^\/start [mw]\d*$/.test(q)) return bmStart_(m, q.split(' ')[1]);
  if (q === '/start' || q === '/help' || q === ASK_BTN.help) return askWelcome_(chat);
  if (/^\/buttons(\s*_?\s*reset)?$/.test(q) && String(chat) === ADMIN_CHAT) return bmBackfill_(chat, /reset/.test(q));
  if (q === '/menu' && String(chat) === ADMIN_CHAT) {
    askApi_('setMyCommands', { commands: [{ command: 'start', description: 'طريقة الاستعمال' }, { command: 'ask', description: 'اسأل بسؤالك كاملًا' },
      { command: 'index', description: 'فهرس الكتب والأبواب' }, { command: 'hadith', description: 'فهرس الأحاديث' }, { command: 'listen', description: 'استمع لفوائد من رقم إلى رقم' }, { command: 'quiz', description: 'اختبرني' }].filter(c => shown_(c.command)) });
    return askSend_(chat, '✅ حُدّثت قائمة الأوامر.');
  }
  if (q === '/pinwhere' && String(chat) === ADMIN_CHAT) return bmPin_(chat);
  if (q === '/index' || q === ASK_BTN.idx) return askShowKitabs_(chat);
  if (q === '/random' || q === ASK_BTN.rnd) {
    const d = askData_();
    return askSendFaida_(chat, d[Math.floor(Math.random() * d.length)]);
  }
  if (q === '/quiz' || q === ASK_BTN.quiz) return askQuiz_(chat);
  if (q === '/season' || q === ASK_BTN.season) return askSeason_(chat, null, 0);
  if (q === '/khilaf' || q === ASK_BTN.khilaf) return askKhilafKitabs_(chat, null);
  if (q === '/hadith' || q === ASK_BTN.hadith) return askHadithMenu_(chat, null);
  if (q === '/weather' || q === ASK_BTN.weather) return askWeather_(m);
  if (/^(\/stop|قف|توقف|أوقف|اوقف|إيقاف|ايقاف|وقف|stop)[.!؟\s]*$/i.test(q)) return lsStop_(chat);
  if (q === '/listen' || q === ASK_BTN.listen) return lsAsk_(chat);
  if (CacheService.getScriptCache().get('st_ls_' + chat) && /\d|[٠-٩]/.test(q)) return lsStart_(chat, q);
  if (/^(استمع|اسمع|اقرأ|اقرا)\s*(من)?\s*[\d٠-٩]/.test(q)) return lsStart_(chat, q);
  if (CacheService.getScriptCache().get('st_city_' + chat)) return weatherSetCity_(m, q);
  if (/^(حديث|الحديث)\s+\S/.test(q)) return askHadithSearch_(chat, q.replace(/^(حديث|الحديث)\s+/, ''));
  if (q === '/stats' && String(chat) === ADMIN_CHAT) return askStats_(chat);
  if (q === '/podcast2' && String(chat) === ADMIN_CHAT) { askSend_(chat, '⏳ أجهّز حلقة حوارية تجريبية بصوتين…'); try { podcastDaily_([], null, chat, true); } catch (e) { askSend_(chat, 'خطأ: ' + e.message); } return; }
  if (q === '/podcast' && String(chat) === ADMIN_CHAT) { askSend_(chat, '⏳ أجهّز حلقة تجريبية…'); try { podcastDaily_([], null, chat); } catch (e) { askSend_(chat, 'خطأ: ' + e.message); } return; }
  if (q === '/ask' || q === ASK_BTN.ai) {
    return askSend_(chat, '🤖 اكتب سؤالك كاملًا كما تسأل الشيخ، مثل:\n\n«' + ASK_EXAMPLE + '»\n\nوأبحث لك في «' + BOOK_NAME + '» وأجيبك منه.');
  }
  // تحية أو شكر: رد لطيف بدل البحث في الكتاب
  const small = askSmallTalk_(q);
  if (small) return askSend_(chat, small);
  // فائدة أُعيد توجيهها من القناة: تُعرف المسألة ويُعرض زر الصورة
  if (askFromChannel_(m, q)) return;
  if (askIsQuestion_(q) && PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) {
    return askAI_(m, q);
  }

  const data = askData_();
  const res = askSearch_(data, q);
  askLog_(m, q, res.length ? res[0].item.title : '');
  if (res.length === 0) {
    askSend_(chat, 'لم أجد مسألة تطابق «' + q + '».\nجرّب كلمة أخرى أو أقصر، أو تصفّح ' + ASK_BTN.idx + '.');
    return;
  }
  // كلمة واحدة لا توجد في عنوان مسألة ولا في بابها: تُعرض المسائل التي ذُكرت فيها بدل اختيار واحدة قد لا تكون المقصودة
  if (askNorm_(q).split(' ').filter(w => w.length > 1 && !ASK_STOP.has(w)).length === 1 && res[0].s < 14) {
    const kb = res.map(x => [{ text: '✦ ' + x.item.title.slice(0, 60), callback_data: 'r:' + x.item.row }]);
    return askApi_('sendMessage', { chat_id: chat, text: 'لم أجد مسألة عنوانها «' + q + '»، لكن الكلمة وردت في هذه المسائل:', reply_markup: { inline_keyboard: kb } });
  }
  askSendFaida_(chat, res[0].item);
  if (res.length > 1) {
    const kb = res.slice(1).map(x => [{ text: '✦ ' + x.item.title.slice(0, 60), callback_data: 'r:' + x.item.row }]);
    askApi_('sendMessage', { chat_id: chat, text: '🔎 مسائل أخرى قريبة من سؤالك:', reply_markup: { inline_keyboard: kb } });
  }
}

function askSmallTalk_(q) {
  const n = askNorm_(q);
  if (n.split(' ').length > 8) return '';
  const rest = n.replace(/السلام عليكم|سلام عليكم|ورحمه الله|وبركاته|جزاك الله|جزاكم الله|الله يجزاك|بارك الله|يعطيك العافيه|ما قصرت|صباح الخير|مساء الخير|شكرا|جزيلا|مشكور|احسنت|خيرا|خير|فيك|فيكم|لك|شيخ|مرحبا|اهلا|هلا|يا|و/g, ' ');
  if (rest.split(' ').some(w => w.length >= 3)) return '';      // فيها سؤال مع التحية: يُجاب السؤال
  if (/^(السلام عليكم|سلام عليكم)/.test(n)) return 'وعليكم السلام ورحمة الله وبركاته 🌿\nاكتب مسألتك أو سؤالك متى شئت.';
  if (/^(شكرا|مشكور|جزاك الله|جزاكم الله|الله يجزاك|بارك الله|يعطيك العافيه|احسنت|ما قصرت)/.test(n)) return 'وإياك، بارك الله فيك 🌿\nلا تنسَ مؤلف الكتاب من دعائك.';
  if (/^(مرحبا|اهلا|هلا|صباح الخير|مساء الخير)$/.test(n)) return 'أهلًا بك 🌿\nاكتب موضوع المسألة بكلمات قليلة، أو سؤالك كاملًا.';
  return '';
}

function askFromChannel_(m, q) {
  const fo = m.forward_origin || {};
  const ch = (fo.type === 'channel' && fo.chat && fo.chat.username) || (m.forward_from_chat && m.forward_from_chat.username) || '';
  if (ch.toLowerCase() !== CHANNEL.replace('@', '').toLowerCase() && !q.startsWith('🌿 فائدة اليوم')) return false;
  const d = askData_();
  const id = String(fo.message_id || m.forward_from_message_id || '');
  let it = id ? d.find(x => x.msg === id) : null;
  if (!it) {
    const tl = (q.split('\n').find(l => l.trim().startsWith('✦')) || '').replace(/^\s*✦\s*/, '').trim();
    it = tl ? d.find(x => x.title === tl) : null;
  }
  if (!it) return false;
  askApi_('sendMessage', { chat_id: m.chat.id, text: '✦ ' + it.title + '\n' + it.kitab + ' — ' + it.bab + '\n\nاضغط الزر لتصلك صورة المسألة لحالات الواتساب:',
    reply_markup: { inline_keyboard: [[{ text: '🖼️ صورة للحالات', callback_data: 'c:' + it.row }]] } });
  askLog_(m, '↪️ من القناة: ' + it.title, it.title);
  return true;
}

function askWelcome_(chat) {
  askApi_('sendMessage', {
    chat_id: chat,
    text: '🌿 أهلًا بك في «' + BOT_TITLE + '»\n\n' +
      'اكتب موضوع المسألة بكلمات قليلة، وأرسل لك ما في «' + BOOK_NAME + '»: ' + (FIQH ? 'الأقوال وأدلتها والترجيح وموضعه من الكتاب' : 'نصه وموضعه من الكتاب') + '.\n\n' +
      (EXAMPLES ? 'أمثلة: ' + EXAMPLES + '\n\n' : '') +
      ASK_BTN.ai + ': اكتب سؤالك كاملًا بحالتك وتفاصيلها، فأجيبك من الكتاب\n' +
      '🎙️ أرسل سؤالك رسالةً صوتية، فأجيبك صوتًا ونصًّا\n' +
      (!shown_('hadith') ? '' : ASK_BTN.hadith + ': أحاديث الكتاب مرتبة بمصادرها، أو اكتب: حديث + كلمات منه\n') +
      ASK_BTN.idx + ': تصفح الكتب والأبواب\n' +
      '🖼️ تحت كل مسألة زر يصنع منها صورة جميلة لحالات الواتساب\n' +
      '📄 ملف PDF منسّق للمسألة أو الباب أو الكتاب (من الفهرس)\n' +
      (!shown_('listen') ? '' : ASK_BTN.listen + ': تسمع فوائد القناة من رقم إلى رقم بأسلوب البودكاست\n') +
      (!shown_('quiz') ? '' : ASK_BTN.quiz + ': سؤال اختبار من مسائل الكتاب\n') +
      '\n' +
      '💡 تستطيع البحث من أي محادثة: اكتب معرّف البوت ثم المسألة، وأرسل الفائدة لمن تشاء.\n\n' +
      'قناة الفوائد اليومية: ' + CHANNEL,
    reply_markup: { keyboard: [['ai'], ['listen'], ['idx', 'hadith'], ['quiz', 'help']].map(r => r.filter(shown_).map(f => ({ text: ASK_BTN[f] }))).filter(r => r.length),
                    resize_keyboard: true, is_persistent: true }
  });
}

/* ---------- الأزرار ---------- */
function askHandleCallback_(cq) {
  askApi_('answerCallbackQuery', { callback_query_id: cq.id });
  const chat = cq.message.chat.id, mid = cq.message.message_id;
  const p = String(cq.data || '').split(':');
  if (p[0] === 'r') {
    const r = askData_().find(x => x.row === +p[1]);
    if (r) askSendFaida_(chat, r);
  } else if (p[0] === 'K') askShowKitabs_(chat, mid);
  else if (p[0] === 'k') askShowBabs_(chat, mid, +p[1]);
  else if (p[0] === 'b') askShowMasail_(chat, mid, +p[1], +p[2], +(p[3] || 0));
  else if (p[0] === 'q') askQuiz_(chat);
  else if (p[0] === 'c') askCard_(chat, +p[1]);
  else if (p[0] === 's') askSeason_(chat, mid, +(p[1] || 0));
  else if (p[0] === 'pm' || p[0] === 'pb' || p[0] === 'pk') askPdf_(chat, p);
  else if (p[0] === 'v') askListenMasala_(chat, +p[1]);
  else if (p[0] === 'va') askListenAnswer_(chat);
  else if (p[0] === 'xk') askKhilafKitabs_(chat, mid);
  else if (p[0] === 'x') askKhilafList_(chat, mid, +p[1], +(p[2] || 0));
  else if (p[0] === 'hm') askHadithMenu_(chat, mid);
  else if (p[0] === 'hs') askHadithList_(chat, mid, p[1], +(p[2] || 0));
  else if (p[0] === 'hi') askHadithShow_(chat, +p[1]);
  else if (p[0] === 'lsx') lsStop_(chat);
  else if (p[0] === 'wc') { CacheService.getScriptCache().put('st_city_' + chat, '1', 600); askSend_(chat, '🌦️ اكتب اسم مدينتك، مثل: تبوك'); }
  else if (p[0] === 'wo') weatherOff_(chat);
}

/* ---------- الفهرس: كتاب ← باب ← مسألة ---------- */
function askTree_() {
  const tree = [];
  for (const it of askData_()) {
    let k = tree[tree.length - 1];
    if (!k || k.name !== it.kitab) { k = { name: it.kitab, babs: [] }; tree.push(k); }
    let b = k.babs[k.babs.length - 1];
    if (!b || b.name !== it.bab) { b = { name: it.bab, items: [] }; k.babs.push(b); }
    b.items.push(it);
  }
  return tree;
}

function askMenu_(chat, mid, text, kb) {
  const p = { chat_id: chat, text: text, reply_markup: { inline_keyboard: kb } };
  if (mid) { p.message_id = mid; const r = askApi_('editMessageText', p); if (r.ok) return; delete p.message_id; }
  askApi_('sendMessage', p);
}

function askShowKitabs_(chat, mid) {
  const kb = askTree_().map((k, i) => [{ text: '📗 ' + k.name + ' (' + askAr_(k.babs.reduce((s, b) => s + b.items.length, 0)) + ')', callback_data: 'k:' + i }]);
  askMenu_(chat, mid, '📚 فهرس «' + BOOK_NAME + '»\nاختر الكتاب:', kb);
}

function askShowBabs_(chat, mid, ki) {
  const k = askTree_()[ki]; if (!k) return;
  const kb = k.babs.map((b, i) => [{ text: '📚 ' + b.name.slice(0, 55) + ' (' + askAr_(b.items.length) + ')', callback_data: 'b:' + ki + ':' + i + ':0' }]);
  kb.push([{ text: '📄 ملف PDF لـ' + k.name, callback_data: 'pk:' + ki }]);
  kb.push([{ text: '↩️ الكتب', callback_data: 'K' }]);
  askMenu_(chat, mid, '📗 ' + k.name + '\nاختر الباب:', kb);
}

function askShowMasail_(chat, mid, ki, bi, pg) {
  const k = askTree_()[ki]; if (!k) return;
  const b = k.babs[bi]; if (!b) return;
  const pages = Math.ceil(b.items.length / ASK_PAGE);
  const kb = b.items.slice(pg * ASK_PAGE, pg * ASK_PAGE + ASK_PAGE)
    .map(it => [{ text: '✦ ' + it.title.slice(0, 60), callback_data: 'r:' + it.row }]);
  const nav = [];
  if (pg > 0) nav.push({ text: '→ السابق', callback_data: 'b:' + ki + ':' + bi + ':' + (pg - 1) });
  if (pg < pages - 1) nav.push({ text: 'التالي ←', callback_data: 'b:' + ki + ':' + bi + ':' + (pg + 1) });
  if (nav.length) kb.push(nav);
  kb.push([{ text: '📄 ملف PDF لهذا الباب', callback_data: 'pb:' + ki + ':' + bi }]);
  kb.push([{ text: '↩️ أبواب ' + k.name, callback_data: 'k:' + ki }]);
  askMenu_(chat, mid, '📚 ' + b.name + '\n' + k.name + (pages > 1 ? ' — صفحة ' + askAr_(pg + 1) + ' من ' + askAr_(pages) : '') + '\nاختر المسألة:', kb);
}

/* ---------- اختبرني ---------- */
const ASK_ORD = { 'الأول': 0, 'الثاني': 1, 'الثالث': 2, 'الرابع': 3, 'الخامس': 4 };

function askQuiz_(chat, tries) {
  tries = tries || 0;
  const pool = askData_().map(askQuizOf_).filter(Boolean);
  if (!pool.length) return askSend_(chat, 'لا توجد أسئلة الآن.');
  const z = pool[Math.floor(Math.random() * pool.length)];
  const r = askApi_('sendPoll', {
    chat_id: chat, type: 'quiz', is_anonymous: false,
    question: ('❓ ما الراجح عند المؤلف في: ' + z.title).slice(0, 300),
    options: z.options.map(o => ({ text: o })),
    correct_option_id: z.correct,
    explanation: ('📖 ' + z.kitab + ' — ' + z.page).slice(0, 200)
  });
  if (!r.ok) return tries < 3 ? askQuiz_(chat, tries + 1) : askSend_(chat, 'تعذّر إنشاء السؤال، حاول مرة أخرى.');
  askApi_('sendMessage', { chat_id: chat, text: 'بعد أن تجيب:', reply_markup: { inline_keyboard: [
    [{ text: '📖 المسألة كاملة بأدلتها', callback_data: 'r:' + z.row }],
    [{ text: '🧠 سؤال آخر', callback_data: 'q' }]] } });
}

function askQuizOf_(it) {
  const lines = it.text.split('\n');
  const qs = lines.filter(l => l.startsWith('🔹 القول'));
  const rl = lines.find(l => l.startsWith('⚖️ الترجيح: القول'));
  if (qs.length < 2 || qs.length > 10 || !rl) return null;
  const m = rl.match(/القول (الأول|الثاني|الثالث|الرابع|الخامس)/);
  if (!m || !(m[1] in ASK_ORD) || ASK_ORD[m[1]] >= qs.length) return null;
  const options = qs.map(l => {
    let t = l.replace(/^🔹 القول [^:]+:\s*/, '');
    t = t.split(/[.؛]/)[0].replace(/\([٠-٩]+\)/g, '').trim();
    return t.length > 100 ? t.slice(0, 97) + '…' : t;
  });
  if (options.some(o => o.length < 2) || new Set(options).size !== options.length) return null;
  const pg = (lines.find(l => l.startsWith('📖')) || '').replace('📖 ', '');
  return { row: it.row, title: it.title, kitab: it.kitab, page: pg, options, correct: ASK_ORD[m[1]] };
}

/* ---------- البحث من أي محادثة (inline) ---------- */
function askHandleInline_(iq) {
  const q = String(iq.query || '').trim();
  const res = q.length < 2 ? [] : askSearch_(askData_(), q).slice(0, 5);
  const results = res.map(x => {
    const lines = x.item.text.split('\n');
    const rl = lines.find(l => l.startsWith('⚖️')) || lines[4] || '';
    return { type: 'article', id: String(x.item.row), title: x.item.title.slice(0, 100),
             description: (x.item.kitab + ' — ' + rl.replace('⚖️ ', '')).slice(0, 200),
             input_message_content: { message_text: askFaidaText_(x.item).slice(0, 4096), disable_web_page_preview: true } };
  });
  askApi_('answerInlineQuery', { inline_query_id: iq.id, results: results, cache_time: 300 });
}

/* ---------- عرض الفائدة ---------- */
function askFaidaText_(r) {
  let t = '📗 ' + r.kitab + '\n' + r.text;
  if (/^\d+$/.test(r.msg)) t += '\n\n🔗 في القناة: ' + CHANNEL_URL + r.msg;
  const bn = askBotName_();
  return t + (bn ? '\n\n🤖 ' + BOT_TITLE + ': @' + bn : '');
}
function askSendFaida_(chat, r) {
  askApi_('sendMessage', { chat_id: chat, text: askFaidaText_(r).slice(0, 4096), disable_web_page_preview: true,
    reply_markup: { inline_keyboard: [[{ text: '🖼️ صورة للحالات', callback_data: 'c:' + r.row }, { text: '📄 PDF', callback_data: 'pm:' + r.row }],
                                      [{ text: '🔊 استمع للمسألة', callback_data: 'v:' + r.row }]] } });
}

function askBotName_() {
  const c = CacheService.getScriptCache();
  let n = c.get('botname');
  if (!n) { const r = askApi_('getMe', {}); n = r.ok ? r.result.username : ''; if (n) c.put('botname', n, 21600); }
  return n;
}

/* ---------- البيانات ---------- */
function askData_() {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
  const last = sh.getLastRow();
  const v = sh.getRange(1, 1, last, 5).getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const text = String(v[i][1] || '').trim();
    const c = String(v[i][2] || '').trim();
    if (!text || c === 'مستبعد') continue;
    const lines = text.split('\n');
    const bab = lines[0].replace(/^📚\s*/, '').trim();
    const tl = lines.find(x => x.trim().startsWith('✦'));
    const title = tl ? tl.trim().replace(/^✦\s*/, '') : bab;
    out.push({ row: i + 1, text, msg: c, kitab: String(v[i][4] || '').trim() || DEFAULT_KITAB, bab, title });
  }
  return out;
}

/* ---------- البحث ---------- */
function askSearch_(data, q) {
  const words = askNorm_(q).split(' ').filter(w => w.length > 1 && !ASK_STOP.has(w));
  if (words.length === 0) return [];
  const stems = words.map(askStem_);
  const phrase = askNorm_(q).replace(/^(ما|هل|ماذا|كيف) /, '');
  const scored = [];
  for (const it of data) {
    const nTitle = askNorm_(it.title), nBab = askNorm_(it.bab), nBody = askNorm_(it.text);
    let aTitle = null, aBody = null;
    let s = 0, hit = 0;
    for (const w of stems) {
      let h = 0;
      if (nTitle.includes(w)) { s += 10; h = 1; }
      if (nBab.includes(w)) { s += 3; h = 1; }
      const n = askCount_(nBody, w);
      if (n) { s += Math.min(n, 6); h = 1; }
      if (!h && w.length >= 4) {               // جمع التكسير: الجوارب ← جورب
        const a = w.replace(/ا/g, '');
        if (a.length >= 3) {
          if (aTitle === null) { aTitle = nTitle.replace(/ا/g, ''); aBody = nBody.replace(/ا/g, ''); }
          if (aTitle.includes(a)) { s += 7; h = 1; }
          const m = askCount_(aBody, a);
          if (m) { s += Math.min(m, 4); h = 1; }
        }
      }
      hit += h;
    }
    if (!hit) continue;
    s += hit * hit * 4;
    if (phrase.length > 3 && nTitle.includes(phrase)) s += 30;
    scored.push({ item: it, s, hit });
  }
  const need = Math.max(1, Math.ceil(stems.length * 0.6));
  return scored.filter(x => x.hit >= need).sort((a, b) => b.s - a.s).slice(0, ASK_MAX_RESULTS);
}

function askCount_(hay, w) {
  let n = 0, i = 0;
  while ((i = hay.indexOf(w, i)) !== -1) { n++; i += w.length; }
  return n;
}

function askNorm_(s) {
  return String(s)
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[إأآٱ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه').replace(/ؤ/g, 'و').replace(/ئ/g, 'ي')
    .replace(/[^\u0621-\u064A0-9\s]/g, ' ')
    .replace(/\s+/g, ' ').trim();
}

function askStem_(w) {
  let x = w;
  if (x.length > 4 && x.startsWith('وال')) x = x.slice(3);
  else if (x.length > 3 && (x.startsWith('ال') || x.startsWith('بال') || x.startsWith('لل'))) x = x.replace(/^(بال|لل|ال)/, '');
  if (x.length > 4) x = x.replace(/(ات|ين|ون|ها|هم)$/, '');
  if (x.length > 3) x = x.replace(/ه$/, '');
  return x;
}

function askAr_(n) { return String(n).replace(/\d/g, d => '٠١٢٣٤٥٦٧٨٩'[d]); }

/* ---------- سجل الأسئلة والإحصاء ---------- */
function askLogSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(ASK_LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ASK_LOG_SHEET);
    sh.appendRow(['التاريخ', 'المستخدم', 'الاسم', 'السؤال', 'أول نتيجة']);
    sh.setRightToLeft(true);
  }
  return sh;
}

function askLog_(m, q, top) {
  try {
    const name = [m.from.first_name, m.from.last_name].filter(Boolean).join(' ');
    askLogSheet_().appendRow([new Date(), String(m.from.id), name, q, top || '— لم يُعثر على نتيجة']);
  } catch (e) { console.error(e); }
}

function askStats_(chat) {
  const v = askLogSheet_().getDataRange().getValues().slice(1);
  const today = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd');
  const isToday = r => { try { return Utilities.formatDate(new Date(r[0]), 'Asia/Riyadh', 'yyyy-MM-dd') === today; } catch (e) { return false; } };
  const users = new Set(v.map(r => r[1]));
  const cnt = {};
  v.forEach(r => { const k = String(r[3]).trim(); cnt[k] = (cnt[k] || 0) + 1; });
  const top = Object.entries(cnt).sort((a, b) => b[1] - a[1]).slice(0, 10);
  const miss = v.filter(r => String(r[4]).startsWith('—')).slice(-10).map(r => '• ' + r[3]);
  askSend_(chat, '📊 إحصاء «' + BOT_TITLE + '»\n\n' +
    'الأسئلة كلها: ' + askAr_(v.length) + '\nأسئلة اليوم: ' + askAr_(v.filter(isToday).length) +
    '\nعدد السائلين: ' + askAr_(users.size) + '\n\n🔝 أكثر ما يُسأل عنه:\n' +
    (top.map(([k, n]) => '• ' + k + ' (' + askAr_(n) + ')').join('\n') || 'لا يوجد') +
    '\n\n❔ آخر أسئلة لم تُعرف إجابتها:\n' + (miss.join('\n') || 'لا يوجد'));
}

/* ---------- تلجرام ---------- */
function askSend_(chat, text) {
  return askApi_('sendMessage', { chat_id: chat, text: text, disable_web_page_preview: true });
}
function askApi_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('ASK_TOKEN');
  if (!token) throw new Error('لم يُضبط ASK_TOKEN');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}

/* ---------- يُشغَّل مرة واحدة بعد النشر ---------- */
function askSetWebhook() {
  bookRequire_();
  const url = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL');
  if (!url) throw new Error('ضع رابط تطبيق الويب في خاصية WEBAPP_URL');
  const r = askApi_('setWebhook', { url: url, drop_pending_updates: true,
                                    allowed_updates: ['message', 'callback_query', 'inline_query'] });
  askApi_('setMyCommands', { commands: [
    { command: 'start', description: 'طريقة الاستعمال' },
    { command: 'ask', description: 'اسأل بسؤالك كاملًا' },
    { command: 'hadith', description: 'فهرس الأحاديث' },
    { command: 'listen', description: 'استمع لفوائد من رقم إلى رقم' },
    { command: 'index', description: 'فهرس الكتب والأبواب' },
    { command: 'quiz', description: 'اختبرني' }
  ].filter(c => shown_(c.command)) });
  askApi_('setMyDescription', { description: 'ابحث في مسائل «' + BOOK_NAME + '»: ' + (FIQH ? 'الأقوال وأدلتها والترجيح، وتصفح الفهرس، واختبر نفسك.' : 'ابحث، واسأل، وتصفح الفهرس.') });
  askLogSheet_();
  sendTelegram_(ADMIN_CHAT, r.ok ? '✅ بوت «' + BOT_TITLE + '» يعمل الآن. أرسل له /stats لترى الإحصاء.' : '❌ تعذّر ربط البوت: ' + r.description, 'plain');
}

/* تجربة من المحرر دون تلجرام */
function askTest() {
  // يُستعمل أيضًا مشغّلًا مؤقتًا لإكمال إضافة أزرار القناة تلقائيًّا
  if (PropertiesService.getScriptProperties().getProperty('ls_job')) lsRun_();
  if (PropertiesService.getScriptProperties().getProperty('bm_job')) return bmBackfill_(ADMIN_CHAT, false, true);
  const d = askData_();
  console.log(askSearch_(d, 'المسح على الجوارب').map(x => x.s + ' | ' + x.item.title).join('\n'));
  console.log(JSON.stringify(askQuizOf_(d.find(x => askQuizOf_(x)))));
}

/* ================== الإجابة الذكية من الكتاب (Gemini) ================== */
const AI_LIMIT = 15;            // عدد الأسئلة الذكية لكل مستخدم في كل ٦ ساعات
const AI_MAX_SOURCES = 6;

function askIsQuestion_(q) {
  const words = q.split(/\s+/).filter(Boolean).length;
  return /[؟?]/.test(q) || words >= 7;
}

function askAI_(m, q, opts) {
  opts = opts || {};
  const chat = m.chat.id;
  const uid = String(m.from.id);
  if (uid !== ADMIN_CHAT) {
    const c = CacheService.getScriptCache(), k = 'ai' + uid;
    const n = Number(c.get(k) || 0);
    if (n >= AI_LIMIT) return askSend_(chat, 'وصلتَ إلى حد الأسئلة المسموح الآن، حاول بعد ساعات. وتستطيع البحث بكلمات قصيرة متى شئت.');
    c.put(k, String(n + 1), 21600);
  }
  askApi_('sendChatAction', { chat_id: chat, action: 'typing' });
  askSend_(chat, '⏳ أبحث في «' + BOOK_NAME + '» عن سؤالك…');
  try {
    const data = askData_();
    const byRow = {};
    data.forEach(it => { byRow[it.row] = it; });

    // ١) اختيار المسائل المتعلقة بالسؤال من فهرس الكتاب
    const index = data.map(it => it.row + ' | ' + it.kitab + ' | ' + it.bab + ' | ' + it.title).join('\n');
    const pick = aiGemini_(
      'هذا فهرس مسائل كتاب «' + BOOK_NAME + '» (رقم | الكتاب | الباب | المسألة):\n' + index +
      '\n\nسؤال السائل:\n' + q +
      '\n\nاختر أرقام المسائل التي يُحتاج إليها للإجابة عن السؤال، الأهم فالأهم، بحد أقصى ' + AI_MAX_SOURCES +
      '. أجب بصيغة JSON فقط هكذا: {"rows":[12,15]}، وإن لم يكن في الفهرس ما يتعلق بالسؤال فأرجع {"rows":[]}.',
      'أنت مساعد يبحث في فهرس كتاب ' + (FIQH ? 'فقهي' + (BK.madhhab ? ' ' + BK.madhhab.replace(/^ال/, '') : '') : 'شرعي') + ' ويختار المسائل المتعلقة بسؤال السائل بدقة.', true);
    let rows = [];
    try { rows = JSON.parse(pick.match(/\{[\s\S]*\}/)[0]).rows || []; } catch (e) { rows = []; }
    const src = rows.map(Number).filter(r => byRow[r]).slice(0, AI_MAX_SOURCES).map(r => byRow[r]);
    if (!src.length) {
      askLog_(m, q, '— لم يُعثر على نتيجة (ذكي)');
      return askSend_(chat, 'لم أجد في «' + BOOK_NAME + '» ما يجيب عن هذا السؤال.\nاسأل أهل العلم، أو جرّب البحث بكلمات قصيرة، أو تصفّح ' + ASK_BTN.idx + '.');
    }

    // ٢) الإجابة من نصوص المسائل المختارة فقط
    const texts = src.map((it, i) => '【' + (i + 1) + '】 ' + it.kitab + '\n' + it.text).join('\n\n==========\n\n');
    const ans = aiGemini_(
      'نصوص من كتاب «' + BOOK_NAME + '»:\n\n' + texts + '\n\n==========\nسؤال السائل:\n' + q,
      [
        'أنت تجيب عن أسئلة الناس ' + (FIQH ? 'الفقهية ' : '') + 'من كتاب «' + BOOK_NAME + '» وحده، ' + (BK.about ? BK.about + '، ' : '') + 'على منهج أهل السنة والجماعة.',
        'القواعد:',
        '١- اعتمد على النصوص المعطاة فقط، ولا تضف قولًا ولا دليلًا ولا حديثًا ولا عزوًا ليس فيها.',
        '٢- ابدأ بالجواب المباشر في سطر أو سطرين' + (FIQH ? ' على ترجيح المؤلف.' : ' من كلام المؤلف.'),
        !FIQH ? '٣- ثم اذكر ما في الكتاب مما يتعلق بالسؤال مع أدلته باختصار، وانقل عبارات المؤلف المهمة بين «».' : '٣- ثم اذكر ما في الكتاب: الأقوال وأصحابها وأدلتها باختصار، ثم «⚖️ ترجيح المؤلف» وسببه، وانقل عبارات المؤلف المهمة بين «».',
        !FIQH ? '٤- إن لم ينص الكتاب على ما سُئل عنه بعينه فقل ذلك صراحة.' : '٤- ثم «🧭 التطبيق على سؤالك»: نزّل الحكم على حال السائل. وإن لم ينص الكتاب على الصورة بعينها فقل صراحة: «هذه الصورة لم ينص عليها المؤلف، والحكم مبني على ترجيحه في…».',
        !FIQH ? '٥- لا تُصدر فتوى ولا حكمًا في حال السائل؛ أحله إلى أهل العلم.' : '٥- إن ذكر الكتاب قول المذهب مخالفًا لترجيح المؤلف فاذكره في سطر.',
        '٦- اذكر موضع كل ما نقلته من الكتاب بصيغة (📖 ' + BOOK_SHORT + ' ج/ص) كما في النصوص.',
        '٧- إن كانت النصوص لا تكفي للجواب فقل ذلك بوضوح ولا تجتهد من عندك، وانصح بسؤال أهل العلم.',
        '٨- اكتب بالعربية الفصحى الميسرة، نصًّا عاديًّا بلا علامات تنسيق مثل ** أو #، وبلا إطالة (لا تزد على ٢٥٠ كلمة إلا لحاجة).'
      ].join('\n'), false);

    const out = '🤖 الجواب من «' + BOOK_NAME + '»\n\n' + ans.trim() +
      '\n\n—\nهذا جواب آلي مستخرج من الكتاب؛ في المسائل الخاصة والدقيقة يُرجع إلى أهل العلم.';
    aiSendLong_(chat, out);
    try { CacheService.getScriptCache().put('ans_' + chat, ans.trim().slice(0, 9000), 21600); } catch (e) {}
    const kb = src.map(it => [{ text: '📖 ' + it.title.slice(0, 55), callback_data: 'r:' + it.row }]);
    kb.push([{ text: '🔊 استمع للجواب', callback_data: 'va' }]);
    askApi_('sendMessage', { chat_id: chat, text: 'نصوص المسائل التي اعتمد عليها الجواب:', reply_markup: { inline_keyboard: kb } });
    askLog_(m, q, (opts.voice ? '🎙️ ' : '🤖 ') + src.map(it => it.title).join(' ؛ '));
    if (opts.voice) askSpeak_(chat, ans.trim(), '🔊 الجواب صوتًا');
  } catch (e) {
    console.error(e);
    askLog_(m, q, '— خطأ في الإجابة الذكية: ' + e.message);
    askSend_(chat, 'تعذّرت الإجابة الذكية الآن. جرّب بعد قليل، أو ابحث بكلمات قصيرة.');
    if (String(chat) !== ADMIN_CHAT) try { sendTelegram_(ADMIN_CHAT, 'تنبيه: خطأ في الإجابة الذكية لبوت ' + BOOK_SHORT + ': ' + e.message, 'plain'); } catch (_) {}
  }
}

function aiSendLong_(chat, text) {
  const parts = [];
  let cur = '';
  text.split('\n').forEach(l => {
    if ((cur + l + '\n').length > 3900) { parts.push(cur); cur = ''; }
    cur += l + '\n';
  });
  if (cur.trim()) parts.push(cur);
  parts.forEach(p => askSend_(chat, p));
}

function aiGemini_(prompt, system, json) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) throw new Error('لم يُضبط GEMINI_KEY');
  const body = { contents: [{ role: 'user', parts: Array.isArray(prompt) ? prompt : [{ text: prompt }] }],
                 systemInstruction: { parts: [{ text: system }] } };
  if (json) body.generationConfig = { responseMimeType: 'application/json' };
  let lastErr = '';
  // يجرّب النماذج المتاحة واحدًا بعد واحد، ويعيد المحاولة إذا كان النموذج مزدحمًا
  for (const model of aiModels_()) {
    for (let attempt = 0; attempt < 2; attempt++) {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
        payload: JSON.stringify(body), muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      let j = {};
      try { j = JSON.parse(res.getContentText()); } catch (e) {}
      if (code === 200) {
        const parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
        const text = parts.filter(p => !p.thought).map(p => p.text || '').join('');
        if (text) return text;
        lastErr = model + ': جواب فارغ';
        break;
      }
      lastErr = model + ' ' + code + ': ' + ((j.error && j.error.message) || '').slice(0, 150);
      if (code === 429 || code >= 500) { Utilities.sleep(2500 * (attempt + 1)); continue; }  // مزدحم: أعد المحاولة
      break;                                                                                  // خطأ آخر: النموذج التالي
    }
  }
  throw new Error('Gemini: ' + lastErr);
}

/* قائمة النماذج: المكتوب في خاصية GEMINI_MODEL أولًا، ثم أحدث نماذج Flash، ثم Flash-Lite احتياطًا */
function aiModels_() {
  const props = PropertiesService.getScriptProperties();
  const fixed = props.getProperty('GEMINI_MODEL');
  const c = CacheService.getScriptCache();
  let list = null;
  try { list = JSON.parse(c.get('gmodels') || 'null'); } catch (e) {}
  if (!list) {
    list = [];
    try {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', {
        headers: { 'x-goog-api-key': props.getProperty('GEMINI_KEY') }, muteHttpExceptions: true });
      const names = (JSON.parse(res.getContentText()).models || [])
        .filter(x => (x.supportedGenerationMethods || []).indexOf('generateContent') !== -1)
        .map(x => x.name.replace('models/', ''));
      const ver = n => n.match(/[\d.]+/)[0].split('.').map(Number);
      const byVer = (a, b) => { const x = ver(a), y = ver(b); return (y[0] - x[0]) || ((y[1] || 0) - (x[1] || 0)); };
      const flash = names.filter(n => /^gemini-[\d.]+-flash$/.test(n)).sort(byVer);
      const lite = names.filter(n => /^gemini-[\d.]+-flash-lite$/.test(n)).sort(byVer);
      list = flash.slice(0, 3).concat(lite.slice(0, 2));
    } catch (e) { console.error(e); }
    if (!list.length) list = ['gemini-flash-latest', 'gemini-flash-lite-latest'];
    c.put('gmodels', JSON.stringify(list), 21600);
  }
  return fixed ? [fixed].concat(list.filter(m => m !== fixed)) : list;
}

/* شغّلها مرة من المحرر للتأكد أن مفتاح Gemini يعمل */
function aiTest() {
  console.log('النماذج: ' + aiModels_().join('، '));
  const fake = { chat: { id: ADMIN_CHAT }, from: { id: ADMIN_CHAT, first_name: 'تجربة' } };
  askAI_(fake, ASK_EXAMPLE);
}

/* ================== بطاقة المسألة المصوّرة (لحالات الواتساب) ================== */
const CARD_VER = 'c6';
const CARD_AUTHOR = BK.author || '';
const CARD_C = { bg: '#0f3d2e', gold: '#d4af37', cream: '#fbf7ec', ink: '#1f2a24', green: '#14573f', gray: '#5b6b62', soft: '#cfe3d8' };

function askCard_(chat, row) {
  const it = askData_().find(x => x.row === row);
  if (!it) return;
  askApi_('sendChatAction', { chat_id: chat, action: 'upload_photo' });
  const props = PropertiesService.getScriptProperties();
  const caption = '«' + it.title + '»\nمن «' + BOOK_NAME + '»\n🤖 ' + BOT_TITLE + ': @' + (askBotName_() || BM_BOT);
  const token = props.getProperty('ASK_TOKEN');
  const saved = props.getProperty('img_' + CARD_VER + '_' + row);
  try {
    if (saved) {
      const r0 = tgPhoto_(token, chat, saved, caption);
      if (r0.ok) return;
    }
    const r = tgPhoto_(token, chat, cardMake_(it), caption);
    if (!r.ok) throw new Error(r.description);
    const ph = r.result.photo;
    props.setProperty('img_' + CARD_VER + '_' + row, ph[ph.length - 1].file_id);
  } catch (e) {
    console.error(e);
    askSend_(chat, 'تعذّر إنشاء الصورة الآن، حاول بعد قليل.');
    if (String(chat) !== ADMIN_CHAT) try { sendTelegram_(ADMIN_CHAT, 'تنبيه: خطأ في صورة المسألة: ' + e.message, 'plain'); } catch (_) {}
  }
}

function tgPhoto_(token, chat, photo, caption, markup) {
  const payload = { chat_id: String(chat), photo: photo, caption: String(caption || '').slice(0, 1024) };
  if (markup) payload.reply_markup = JSON.stringify(markup);
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendPhoto',
    { method: 'post', payload: payload, muteHttpExceptions: true });
  return JSON.parse(res.getContentText());
}

function cardClean_(s, keepRefs) {
  s = String(s);
  if (!keepRefs) s = s.replace(/\(\s*[٠-٩0-9]+\s*\)/g, '');
  return s
    .replace(/[\u{1F000}-\u{1FFFF}☀-➿⬀-⯿️‍]/gu, '')
    .replace(/[ \t]+/g, ' ').replace(/\s+([.،؛:])/g, '$1').trim();
}
function cardCut_(s, n) {
  s = cardClean_(s, true);                       // تبقى أرقام الحواشي (١) (٢) في النص
  if (s.length <= n) return s;
  let cut = s.slice(0, n);
  const i = Math.max(cut.lastIndexOf('.'), cut.lastIndexOf('؛'));
  cut = i > n * 0.6 ? cut.slice(0, i + 1) : cut.slice(0, cut.lastIndexOf(' ')) + '…';
  const after = s.slice(cut.replace(/…$/, '').length).match(/^\s*\(\s*[٠-٩]+\s*\)/);   // لا تُفصل الحاشية عن جملتها
  if (after && !/…$/.test(cut)) cut += after[0].trim();
  return cut.replace(/\(\s*[٠-٩]*$/, '');
}

/* يستخرج من نص المسألة كل شيء: الأقوال وكل أدلتها، والترجيح وسببه، والحواشي */
function cardParts_(it) {
  const all = it.text.split('\n');
  const sep = all.findIndex(l => /^ـ{3,}/.test(l.trim()));
  const lines = (sep === -1 ? all : all.slice(0, sep)).map(l => l.replace(/\s+$/, ''));
  const page = cardClean_((all.find(l => l.startsWith('📖')) || '').replace('📖', ''));
  const qIdx = lines.map((l, i) => l.startsWith('🔹 القول') ? i : -1).filter(i => i >= 0);
  const ti = lines.findIndex(l => l.startsWith('⚖️'));
  const qs = qIdx.map((qi, k) => {
    const m = lines[qi].match(/^🔹\s*(القول [^:]+):\s*(.*)$/) || [null, 'قول', lines[qi]];
    let end = k + 1 < qIdx.length ? qIdx[k + 1] : lines.length;
    if (ti > qi && ti < end) end = ti;
    const evs = lines.slice(qi + 1, end).filter(l => /^\s*-\s+/.test(l)).map(l => l.replace(/^\s*-\s+/, ''));
    return { label: cardClean_(m[1]) + ': ', text: m[2], evs };
  });
  let tarjih = '';
  if (ti >= 0) {
    tarjih = lines[ti].replace(/^⚖️\s*الترجيح:\s*/, '');
    const why = lines.slice(ti + 1).filter(l => /^سببه/.test(l.trim()));
    if (why.length) tarjih += '\n' + why.join(' ');
  }
  // مقدمة المسألة قبل الأقوال، والتنبيهات (📌) بعدها؛ تظهر في البطاقة أيضًا
  let intro = '';
  const t1 = lines.findIndex(l => l.trim().startsWith('✦'));
  if (qs.length && qIdx[0] > t1 + 1) intro = lines.slice(t1 + 1, qIdx[0]).filter(l => l.trim()).join(' ');
  const nIdx = lines.findIndex(l => l.startsWith('📌'));
  let note = '';
  if (nIdx >= 0) {
    const nl = [lines[nIdx].replace(/^📌\s*/, '')];
    for (let i = nIdx + 1; i < lines.length && !/^(🔹|⚖️|📖|🤖)/.test(lines[i]); i++) if (lines[i].trim()) nl.push(lines[i].trim());
    note = nl.join(' ');
  }
  let prose = '';
  if (!qs.length) {
    const t0 = lines.findIndex(l => l.trim().startsWith('✦'));
    prose = lines.slice(t0 + 1).filter(l => l.trim() && !l.startsWith('📖') && !l.startsWith('📌')).join(' ');
  }
  const notes = {};
  if (sep !== -1) all.slice(sep + 1).forEach(l => {
    const m = l.trim().match(/^\(([٠-٩]+)\)\s*(.+)$/);
    if (m) notes[m[1]] = cardClean_(m[2], true);
  });
  return { title: cardClean_(it.title), sub: it.kitab + ' — ' + cardClean_(it.bab), qs, tarjih, prose, notes, page, intro, note };
}

/* يبني نص البطاقة بدرجة تفصيل معينة: ٠ = كل شيء، وكلما زادت الدرجة اختُصر */
function cardBuild_(p, lvl) {
  const cut = (t, n) => n ? cardCut_(t, n) : cardClean_(t, true);
  const qCut = [0, 0, 0, 260, 160][lvl], evMode = ['all', 'first', 'none', 'none', 'none'][lvl];
  const segs = [];
  if (p.qs.length && p.intro) segs.push({ t: cut(p.intro, [0, 0, 400, 260, 160][lvl]) + '\n' });
  if (p.qs.length) {
    p.qs.forEach((x, i) => {
      segs.push({ t: x.label, b: true, c: CARD_C.green });
      segs.push({ t: cut(x.text, qCut) });
      const evs = evMode === 'all' ? x.evs : evMode === 'first' ? x.evs.slice(0, 1) : [];
      evs.forEach((e, j) => {
        segs.push({ t: j === 0 ? '\nالدليل: ' : '\n• ', b: true, c: CARD_C.gray });
        segs.push({ t: cut(e, evMode === 'first' ? 220 : 0), c: CARD_C.gray });
      });
      if (i < p.qs.length - 1) segs.push({ t: '\n' });
    });
  } else {
    segs.push({ t: cut(p.prose, [0, 0, 900, 700, 520][lvl]) });
  }
  if (p.note) {
    segs.push({ t: '\nتنبيه: ', b: true, c: CARD_C.green });
    segs.push({ t: cut(p.note, [0, 0, 420, 260, 160][lvl]) });
  }
  const tarjih = p.tarjih ? cut(p.tarjih, [0, 0, 0, 220, 160][lvl]) : '';
  const shown = p_refs_(segs.map(x => x.t).join(' ') + ' ' + tarjih);
  const foot = shown.filter(n => p.notes[n]).map(n => '(' + n + ') ' + p.notes[n]).join('  ');
  return { segs, tarjih, foot };
}

/* عدد الأسطر التقديري لنص بخط أميري في عرض معين */
function cardLines_(txt, size, w) {
  const per = Math.max(8, Math.floor((w - 16) / (size * 0.43)));
  return String(txt).split('\n').reduce((s, para) => s + Math.max(1, Math.ceil(para.length / per)), 0);
}

/* تخطيط البطاقة كاملًا (بمقاس ٤٠٥×٧٢٠): يختار أقل اختصار يتسع كله، ويصغّر الخط عند الحاجة */
function cardLayout_(p) {
  const W = 405, H = 720, m = 22, w = W - 2 * m, top = 178, bottom = H - 52 - 8;
  let best = null;
  for (let lvl = 0; lvl <= 4; lvl++) {
    const c = cardBuild_(p, lvl);
    // التوثيق
    let fSize = 9, foot = c.foot, fL = foot ? cardLines_('التوثيق: ' + foot, fSize, w) : 0;
    if (fL > 8) { fSize = 8; fL = cardLines_('التوثيق: ' + foot, fSize, w); }
    if (fL > 12) { const per = Math.floor((w - 16) / (fSize * 0.43)); foot = foot.slice(0, per * 12 - 20).replace(/\s\S*$/, '') + '…'; fL = 12; }
    const fH = fL ? fL * fSize * 1.55 + 22 : 0;
    // الترجيح
    let tSize = 0, tarH = 0;
    if (c.tarjih) {
      for (tSize = 15; tSize >= 9.5; tSize -= 0.5) { tarH = cardLines_('الراجح: ' + c.tarjih, tSize, w) * tSize * 1.55 + 24; if (tarH <= 150) break; }
      tarH = Math.max(tarH, 60);
    }
    // المتن
    const bodyH = bottom - top - (tarH ? tarH + 10 : 0) - (fH ? fH + 6 : 0) - 6;
    const txt = c.segs.map(x => x.t).join('');
    let bSize = 0;
    for (let sz = 21; sz >= 9; sz -= 0.5) if (cardLines_(txt, sz, w) * sz * 1.62 <= (bodyH - 16) * 0.92) { bSize = sz; break; }
    best = { lvl, segs: c.segs, tarjih: c.tarjih, foot, fSize, fH, tSize, tarH, bodyH, bSize: bSize || 9 };
    if (bSize) break;
  }
  return best;
}

function p_refs_(txt) {
  const out = [];
  (txt.match(/\(\s*[٠-٩]+\s*\)/g) || []).forEach(r => { const n = r.replace(/[^٠-٩]/g, ''); if (out.indexOf(n) === -1) out.push(n); });
  return out;
}

function cardRgb_(hex) {
  const n = parseInt(hex.slice(1), 16);
  return { red: (n >> 16 & 255) / 255, green: (n >> 8 & 255) / 255, blue: (n & 255) / 255 };
}

function cardPres_() {
  const props = PropertiesService.getScriptProperties();
  let pres = null;
  const saved = props.getProperty('CARD_PRES');
  if (saved) { try { pres = SlidesApp.openById(JSON.parse(saved).id); } catch (e) { pres = null; } }
  if (!pres) {
    pres = SlidesApp.create('بطاقات ' + BOOK_SHORT + ' (يستعمله البوت — لا تحذفه)');
    props.setProperty('CARD_PRES', JSON.stringify({ id: pres.getId() }));
  }
  const W = pres.getPageWidth(), H = pres.getPageHeight();
  if (H <= W) {
    const url = 'https://docs.google.com/presentation/d/' + pres.getId() + '/edit';
    if (!CacheService.getScriptCache().get('cardsize')) {
      CacheService.getScriptCache().put('cardsize', '1', 3600);
      try { sendTelegram_(ADMIN_CHAT, 'خطوة واحدة لتفعيل صور المسائل: افتح هذا الملف، ثم من القائمة: ملف ← إعداد الصفحة ← مخصّص ← اكتب 1080 × 1920 واختر «بكسل» ← تطبيق.\n' + url, 'plain'); } catch (e) {}
    }
    throw new Error('مقاس ملف البطاقات عرضي؛ اجعله طوليًّا 1080×1920 بكسل من: ملف ← إعداد الصفحة. الرابط: ' + url);
  }
  return { id: pres.getId(), W: W, H: H };
}

function cardApi_(path, method, body) {
  const opt = { method: method || 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch('https://slides.googleapis.com/v1/presentations/' + path, opt);
  const j = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() !== 200) throw new Error('Slides ' + res.getResponseCode() + ': ' + ((j.error && j.error.message) || '').slice(0, 200));
  return j;
}

/* أكبر خط يتسع له النص في الصندوق (تقدير بمقاييس خط أميري) */
function cardFit_(txt, w, h, lh, min, max) {
  const iw = w - 16, ih = h - 16;
  for (let size = max; size > min; size -= 0.5) {
    const per = Math.floor(iw / (size * 0.43));
    const lines = txt.split('\n').reduce((s, para) => s + Math.max(1, Math.ceil(para.length / per)), 0);
    if (lines * size * lh <= ih * 0.9) return size;
  }
  return min;
}

/* يصنع صورة PNG للمسألة (مقاس حالة الواتساب ٩:١٦) */
function cardMake_(it) {
  const P = cardPres_();
  const W = P.W, H = P.H, k = W / 405;          // كل المقاسات نسبية لعرض البطاقة
  const p = cardParts_(it);
  const sid = 'cs' + Date.now() + Math.floor(Math.random() * 1000);
  const req = [];
  const PT = v => ({ magnitude: v, unit: 'PT' });
  const shape = (id, type, x, y, w, h) => req.push({ createShape: { objectId: id, shapeType: type,
    elementProperties: { pageObjectId: sid, size: { width: PT(w), height: PT(h) },
      transform: { scaleX: 1, scaleY: 1, translateX: x, translateY: y, unit: 'PT' } } } });
  const fill = (id, hex, line, align) => {
    const sp = {}, f = [];
    if (hex) { sp.shapeBackgroundFill = { solidFill: { color: { rgbColor: cardRgb_(hex) } } }; f.push('shapeBackgroundFill.solidFill.color'); }
    else { sp.shapeBackgroundFill = { propertyState: 'NOT_RENDERED' }; f.push('shapeBackgroundFill.propertyState'); }
    if (line) { sp.outline = { outlineFill: { solidFill: { color: { rgbColor: cardRgb_(line) } } }, weight: PT(1.5 * k) }; f.push('outline.outlineFill.solidFill.color', 'outline.weight'); }
    else { sp.outline = { propertyState: 'NOT_RENDERED' }; f.push('outline.propertyState'); }
    sp.contentAlignment = align || 'TOP'; f.push('contentAlignment');
    req.push({ updateShapeProperties: { objectId: id, shapeProperties: sp, fields: f.join(',') } });
  };
  const text = (id, segs, size, color, bold, center, spacing) => {
    let full = '', ranges = [];
    segs.forEach(s => { const a = full.length; full += s.t; if (s.b || s.c) ranges.push({ a, z: full.length, s }); });
    full = full.replace(/\n+$/, '');
    req.push({ insertText: { objectId: id, text: full, insertionIndex: 0 } });
    req.push({ updateTextStyle: { objectId: id, textRange: { type: 'ALL' },
      style: { fontFamily: 'Amiri', fontSize: PT(size), bold: !!bold, foregroundColor: { opaqueColor: { rgbColor: cardRgb_(color) } } },
      fields: 'fontFamily,fontSize,bold,foregroundColor' } });
    ranges.forEach(r => {
      const z = Math.min(r.z, full.length); if (z <= r.a) return;
      const st = {}, f = [];
      if (r.s.b) { st.bold = true; f.push('bold'); }
      if (r.s.c) { st.foregroundColor = { opaqueColor: { rgbColor: cardRgb_(r.s.c) } }; f.push('foregroundColor'); }
      req.push({ updateTextStyle: { objectId: id, textRange: { type: 'FIXED_RANGE', startIndex: r.a, endIndex: z }, style: st, fields: f.join(',') } });
    });
    req.push({ updateParagraphStyle: { objectId: id, textRange: { type: 'ALL' },
      style: { direction: 'RIGHT_TO_LEFT', alignment: center ? 'CENTER' : 'START', lineSpacing: spacing || 115, spaceBelow: PT(5 * k) },
      fields: 'direction,alignment,lineSpacing,spaceBelow' } });
  };

  req.push({ createSlide: { objectId: sid, slideLayoutReference: { predefinedLayout: 'BLANK' } } });
  req.push({ updatePageProperties: { objectId: sid, pageProperties: { pageBackgroundFill: { solidFill: { color: { rgbColor: cardRgb_(CARD_C.bg) } } } }, fields: 'pageBackgroundFill.solidFill.color' } });

  const m = 22 * k;
  shape(sid + 'f', 'RECTANGLE', 10 * k, 10 * k, W - 20 * k, H - 20 * k); fill(sid + 'f', null, CARD_C.gold);
  shape(sid + 'h', 'TEXT_BOX', m, 16 * k, W - 2 * m, 32 * k); fill(sid + 'h', null, null, 'MIDDLE');
  text(sid + 'h', [{ t: BOOK_NAME }], 16 * k, CARD_C.gold, true, true, 75);
  shape(sid + 'a', 'TEXT_BOX', m, 44 * k, W - 2 * m, 22 * k); fill(sid + 'a', null, null, 'MIDDLE');
  text(sid + 'a', [{ t: CARD_AUTHOR }], 11.5 * k, '#e8c766', false, true, 75);
  shape(sid + 's', 'TEXT_BOX', m, 66 * k, W - 2 * m, 22 * k); fill(sid + 's', null, null, 'MIDDLE');
  text(sid + 's', [{ t: p.sub }], 10.5 * k, CARD_C.soft, false, true, 75);
  const tl = p.title.length, tSize = (tl < 28 ? 24 : tl < 50 ? 20 : tl < 80 ? 17 : 15) * k;
  shape(sid + 't', 'TEXT_BOX', m, 90 * k, W - 2 * m, 82 * k); fill(sid + 't', null, null, 'MIDDLE');
  text(sid + 't', [{ t: p.title }], tSize, '#ffffff', true, true, 68);

  const top = 178 * k, foot = 52 * k;
  const L = cardLayout_(p);                    // مقاسات أساسها ٤٠٥، تُضرب في k
  const bodyH = L.bodyH * k, tarH = L.tarH * k, fH = L.fH * k;
  shape(sid + 'b', 'ROUND_RECTANGLE', m, top, W - 2 * m, bodyH); fill(sid + 'b', CARD_C.cream, null, 'MIDDLE');
  text(sid + 'b', L.segs, L.bSize * k, CARD_C.ink, false, false, 102);
  if (L.tarjih) {
    shape(sid + 'r', 'ROUND_RECTANGLE', m, top + bodyH + 10 * k, W - 2 * m, tarH); fill(sid + 'r', CARD_C.gold, null, 'MIDDLE');
    text(sid + 'r', [{ t: 'الراجح: ', b: true, c: CARD_C.bg }, { t: L.tarjih }], L.tSize * k, CARD_C.ink, false, false, 98);
  }
  if (fH) {
    shape(sid + 'n', 'TEXT_BOX', m, H - foot - 8 * k - fH, W - 2 * m, fH); fill(sid + 'n', null, null, 'TOP');
    text(sid + 'n', [{ t: 'التوثيق: ', b: true, c: CARD_C.gold }, { t: L.foot }], L.fSize * k, CARD_C.soft, false, false, 95);
  }
  shape(sid + 'o', 'TEXT_BOX', m, H - foot - 6 * k, W - 2 * m, foot - 4 * k); fill(sid + 'o', null, null, 'MIDDLE');
  text(sid + 'o', [{ t: (p.page ? p.page + '   •   ' : '') + 'للسؤال: @' + (askBotName_() || BM_BOT) }], 11 * k, CARD_C.soft, false, true, 75);

  cardApi_(P.id + ':batchUpdate', 'post', { requests: req });
  try {
    const th = cardApi_(P.id + '/pages/' + sid + '/thumbnail?thumbnailProperties.mimeType=PNG&thumbnailProperties.thumbnailSize=LARGE');
    return UrlFetchApp.fetch(th.contentUrl).getBlob().setName(FILE_SLUG + '-' + it.row + '.png');
  } finally {
    try { cardApi_(P.id + ':batchUpdate', 'post', { requests: [{ deleteObject: { objectId: sid } }] }); } catch (e) { console.error(e); }
  }
}

/* شغّلها مرة من المحرر: تصنع بطاقة مسألة «أكثر مدة النفاس» وترسلها لك في بوت اسأل السلسبيل */
function cardTest() {
  const it = askData_().find(x => x.title.indexOf('أكثر مدة النفاس') !== -1) || askData_()[0];
  PropertiesService.getScriptProperties().deleteProperty('img_' + CARD_VER + '_' + it.row);
  askCard_(ADMIN_CHAT, it.row);
}

/* ================== الباقات الموسمية ================== */
function hijriToday_() {
  const d = new Date();
  try {
    const parts = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura', { timeZone: 'Asia/Riyadh', day: 'numeric', month: 'numeric', year: 'numeric' }).formatToParts(d);
    const g = t => Number((parts.find(x => x.type === t) || {}).value);
    const h = { y: g('year'), m: g('month'), d: g('day') };
    if (h.y > 1400 && h.y < 1600 && h.m >= 1 && h.m <= 12) return h;
  } catch (e) {}
  // حساب تقريبي (± يوم)
  const y = d.getFullYear(), mo = d.getMonth() + 1, da = d.getDate(), F = Math.floor;
  const jd = F((1461 * (y + 4800 + F((mo - 14) / 12))) / 4) + F((367 * (mo - 2 - 12 * F((mo - 14) / 12))) / 12) - F((3 * F((y + 4900 + F((mo - 14) / 12)) / 100)) / 4) + da - 32075;
  let l = jd - 1948440 + 10632; const n = F((l - 1) / 10631); l = l - 10631 * n + 354;
  const j = F((10985 - l) / 5316) * F((50 * l) / 17719) + F(l / 5670) * F((43 * l) / 15238);
  l = l - F((30 - j) / 15) * F((17719 * j) / 50) - F(j / 16) * F((15238 * j) / 43) + 29;
  const hm = F((24 * l) / 709);
  return { y: 30 * n + j - 30, m: hm, d: l - F((709 * hm) / 24) };
}

function seasons_() {
  if (!FIQH) return [];                             // المواسم مبنية على أبواب الفقه
  const h = hijriToday_(), now = new Date(), gm = now.getMonth() + 1, gy = now.getFullYear();
  return [
    { id: 'ramadan', name: 'رمضان', icon: '🌙', perDay: 2, key: h.y, on: (h.m === 8 && h.d >= 15) || h.m === 9 || (h.m === 10 && h.d <= 1),
      match: it => /كتاب الصيام|كتاب الاعتكاف/.test(it.kitab) || /زكاة الفطر|صلاة العيدين/.test(it.bab) },
    { id: 'hajj', name: 'الحج والأضاحي', icon: '🕋', perDay: 2, key: h.y, on: h.m === 11 || (h.m === 12 && h.d <= 13),
      match: it => it.kitab === 'كتاب الحج' || /صلاة العيدين/.test(it.bab) },
    { id: 'ashura', name: 'عاشوراء', icon: '📅', perDay: 1, key: h.y, on: h.m === 1 && h.d <= 10,
      match: it => /عاشوراء/.test(it.title) },
    { id: 'winter', name: 'الشتاء', icon: '❄️', perDay: 1, key: gm === 12 ? gy : gy - 1, on: gm === 12 || gm === 1 || gm === 2,
      match: it => /مسح الخفين|المسح على الجبيرة|التيمم|فصل في الجمع|الاستسقاء/.test(it.bab) || /المطر|البرد|الوحل/.test(it.title) }
  ];
}

function seasonItems_(s, data) { return (data || askData_()).filter(s.match); }

/* يُستدعى مع الدفعة المسائية: ينشر مسألة الموسم صورةً في القناة */
function seasonDaily_(conf) {
  try {
    if (conf && conf.seasonOff) return;
    if (new Date().getHours() < 12) return;            // مع الدفعة المسائية فقط
    const props = PropertiesService.getScriptProperties();
    const data = askData_();
    for (const s of seasons_().filter(x => x.on)) {
      const items = seasonItems_(s, data);
      const key = 'season_' + s.id + '_' + s.key;
      let i = Number(props.getProperty(key) || 0);
      if (i >= items.length) continue;                 // انتهت مسائل هذا الموسم
      for (let n = 0; n < s.perDay && i < items.length; n++, i++) seasonPost_(s, items[i], CHANNEL);
      props.setProperty(key, String(i));
      if (i >= items.length) sendTelegram_(ADMIN_CHAT, 'انتهت مسائل موسم ' + s.name + ' في القناة (' + items.length + ' مسألة).', 'plain');
      return;                                          // موسم واحد في اليوم
    }
  } catch (e) {
    try { sendTelegram_(ADMIN_CHAT, 'تنبيه: تعذّر نشر مسألة الموسم: ' + e.message, 'plain'); } catch (_) {}
  }
}

function seasonPost_(s, it, chat) {
  const tag = '#مسائل_' + s.name.replace(/\s+/g, '_');
  const link = /^\d+$/.test(it.msg) ? '\n📖 المسألة كاملة بأدلتها: ' + CHANNEL_URL + it.msg : '';
  const cap = s.icon + ' مسألة الموسم — ' + s.name + '\n\n«' + it.title + '»' + link +
              '\n\n🤖 ' + BOT_TITLE + ': @' + (askBotName_() || BM_BOT) + '\n' + tag;
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  try {
    const r = tgPhoto_(token, chat, cardMake_(it), cap);
    if (r.ok) return;
    throw new Error(r.description);
  } catch (e) {
    console.error(e);
    sendTelegram_(chat, s.icon + ' مسألة الموسم — ' + s.name + '\n📗 ' + it.kitab + '\n' + it.text + '\n\n' + tag, 'plain');
  }
}

/* في البوت: قائمة مسائل الموسم الحالي */
function askSeason_(chat, mid, pg) {
  const act = seasons_().filter(x => x.on);
  if (!act.length) {
    return askSend_(chat, '🗓️ لا يوجد موسم الآن.\nالمواسم: رمضان (من منتصف شعبان)، الحج والأضاحي (ذو القعدة وأول ذي الحجة)، عاشوراء، الشتاء (ديسمبر إلى فبراير).');
  }
  const s = act[0];
  const items = seasonItems_(s);
  const pages = Math.max(1, Math.ceil(items.length / ASK_PAGE));
  pg = Math.min(Math.max(pg || 0, 0), pages - 1);
  const kb = items.slice(pg * ASK_PAGE, pg * ASK_PAGE + ASK_PAGE).map(it => [{ text: '✦ ' + it.title.slice(0, 60), callback_data: 'r:' + it.row }]);
  const nav = [];
  if (pg > 0) nav.push({ text: '→ السابق', callback_data: 's:' + (pg - 1) });
  if (pg < pages - 1) nav.push({ text: 'التالي ←', callback_data: 's:' + (pg + 1) });
  if (nav.length) kb.push(nav);
  askMenu_(chat, mid, s.icon + ' مسائل موسم ' + s.name + ' من «' + BOOK_NAME + '» (' + askAr_(items.length) + ')' +
    (pages > 1 ? '\nصفحة ' + askAr_(pg + 1) + ' من ' + askAr_(pages) : '') + '\nاختر المسألة:', kb);
}

/* شغّلها من المحرر لترى مسألة الموسم القادمة عندك أولًا (لا تُنشر في القناة) */
function seasonPreview() {
  const props = PropertiesService.getScriptProperties();
  const s = seasons_().find(x => x.on);
  if (!s) return sendTelegram_(ADMIN_CHAT, 'لا يوجد موسم الآن.', 'plain');
  const items = seasonItems_(s);
  const i = Number(props.getProperty('season_' + s.id + '_' + s.key) || 0);
  sendTelegram_(ADMIN_CHAT, 'الموسم الحالي: ' + s.name + ' — ' + items.length + ' مسألة، نُشر منها ' + i + '. هذه المسألة التالية:', 'plain');
  if (items[i]) seasonPost_(s, items[i], ADMIN_CHAT);
}

/* ================== ملف PDF منسّق (مسألة / باب / كتاب) ================== */
const PDF_VER = 'p2';
const PDF_C = { green: '#14573f', gold: '#9a7b1c', gray: '#5b6b62', ink: '#1f2a24', head: '#0f3d2e' };

function askPdf_(chat, p) {
  const tree = askTree_();
  let items = [], name = '', key = '';
  if (p[0] === 'pm') {
    const it = askData_().find(x => x.row === +p[1]); if (!it) return;
    items = [it]; name = it.title; key = 'm' + it.row;
  } else if (p[0] === 'pb') {
    const k = tree[+p[1]], b = k && k.babs[+p[2]]; if (!b) return;
    items = b.items; name = k.name + ' — ' + b.name; key = 'b' + b.items[0].row + '_' + b.items.length;
  } else {
    const k = tree[+p[1]]; if (!k) return;
    items = [].concat.apply([], k.babs.map(b => b.items)); name = k.name; key = 'k' + items[0].row + '_' + items.length;
  }
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('ASK_TOKEN');
  const pkey = 'pdf_' + PDF_VER + '_' + key;
  const caption = '📄 ' + name + '\nمن «' + BOOK_NAME + '» — ' + askAr_(items.length) + ' مسألة\n🤖 @' + (askBotName_() || BM_BOT);
  const saved = props.getProperty(pkey);
  if (saved && tgDoc_(token, chat, saved, caption).ok) return;
  askSend_(chat, '⏳ أجهّز ملف PDF «' + name + '» (' + askAr_(items.length) + ' مسألة)…' + (items.length > 60 ? '\nالملف كبير، قد يستغرق دقيقة أو أكثر.' : ''));
  askApi_('sendChatAction', { chat_id: chat, action: 'upload_document' });
  try {
    const blob = pdfMake_(items, name);
    const r = tgDoc_(token, chat, blob, caption);
    if (!r.ok) throw new Error(r.description);
    props.setProperty(pkey, r.result.document.file_id);
  } catch (e) {
    console.error(e);
    askSend_(chat, 'تعذّر إنشاء الملف الآن، حاول بعد قليل.');
    if (String(chat) !== ADMIN_CHAT) try { sendTelegram_(ADMIN_CHAT, 'تنبيه: خطأ في ملف PDF: ' + e.message, 'plain'); } catch (_) {}
  }
}

function tgDoc_(token, chat, doc, caption) {
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendDocument',
    { method: 'post', payload: { chat_id: String(chat), document: doc, caption: String(caption).slice(0, 1024) }, muteHttpExceptions: true });
  return JSON.parse(res.getContentText());
}

/* يبني مستند Google بخط أميري من اليمين لليسار، ثم يصدّره PDF ويحذف المستند */
function pdfMake_(items, name) {
  const doc = DocumentApp.create(BOOK_SHORT + ' — ' + name);
  const id = doc.getId();
  try {
    const body = doc.getBody();
    body.setPageWidth(595.3).setPageHeight(841.9).setMarginTop(50).setMarginBottom(50).setMarginLeft(54).setMarginRight(54);
    const H = DocumentApp.HorizontalAlignment;
    // في الفقرة العربية (من اليمين لليسار): LEFT = بداية السطر = جهة اليمين
    const A = { right: H.LEFT, left: H.RIGHT, center: H.CENTER, justify: H.JUSTIFY };
    const bodyBox = { c: body, fresh: false };

    const add = (box, segs, o) => {
      o = o || {};
      const txt = segs.map(x => x.t).join('') || ' ';
      let p;
      if (box.fresh) { p = box.c.getChild(0).asParagraph(); p.setText(txt); box.fresh = false; }
      else p = box.c.appendParagraph(txt);
      p.setLeftToRight(false).setAlignment(o.align || A.justify).setLineSpacing(o.ls || 1.2)
       .setSpacingBefore(o.before || 0).setSpacingAfter(o.after === undefined ? 4 : o.after);
      if (o.indent) p.setIndentStart(o.indent);
      const t = p.editAsText();
      t.setFontSize(o.size || 13).setForegroundColor(o.color || PDF_C.ink).setBold(!!o.bold);
      let i = 0;
      segs.forEach(x => {
        const z = i + x.t.length - 1;
        if (x.t.length) {
          if (x.b) t.setBold(i, z, true);
          if (x.c) t.setForegroundColor(i, z, x.c);
          if (x.s) t.setFontSize(i, z, x.s);
        }
        i += x.t.length;
      });
      return p;
    };
    // صندوق ملوّن (جدول بخلية واحدة)
    const box = (bg, border, pad) => {
      const tb = body.appendTable([['']]);
      tb.setBorderColor(border || bg).setBorderWidth(border ? 1 : 0);
      const c = tb.getCell(0, 0);
      c.setBackgroundColor(bg).setPaddingTop(pad || 6).setPaddingBottom(pad || 6).setPaddingLeft(12).setPaddingRight(12);
      return { c: c, fresh: true };
    };

    // رأس كل صفحة
    const hd = doc.addHeader();
    const hp = hd.getParagraphs()[0];
    hp.setText('«' + BOOK_NAME + '» — ' + name);
    hp.setLeftToRight(false).setAlignment(A.center).editAsText().setFontSize(9).setForegroundColor(PDF_C.gray);

    const first = body.getParagraphs()[0];
    first.setText(' ');
    const multi = items.length > 1;

    // الغلاف (للباب والكتاب)
    if (multi) {
      add(bodyBox, [{ t: ' ' }], { after: 120 });
      const cv = box(PDF_C.head, PDF_C.gold, 26);
      add(cv, [{ t: '«' + BOOK_NAME + '»' }], { align: A.center, size: 30, bold: true, color: '#ffffff', after: 10 });
      add(cv, [{ t: name }], { align: A.center, size: 22, bold: true, color: '#e8c766', after: 10 });
      add(cv, [{ t: FIQH ? 'الأقوال وأدلتها، وترجيح المؤلف وسببه، مع التوثيق' : (CARD_AUTHOR || ' ') }], { align: A.center, size: 14, color: '#cfe3d8', after: 4 });
      add(cv, [{ t: 'عدد المسائل: ' + askAr_(items.length) }], { align: A.center, size: 13, color: '#cfe3d8', after: 0 });
      add(bodyBox, [{ t: 'بوت «' + BOT_TITLE + '»: @' + (askBotName_() || BM_BOT) + '   •   قناة الفوائد: ' + CHANNEL }],
          { align: A.center, size: 11, color: PDF_C.gray, before: 30 });
    }

    // الفهرس
    const groups = [];
    items.forEach(it => { const g = groups[groups.length - 1]; if (!g || g.bab !== it.bab) groups.push({ bab: it.bab, items: [it] }); else g.items.push(it); });
    if (multi) {
      body.appendPageBreak();
      const ix = box(PDF_C.head, null, 8);
      add(ix, [{ t: 'الفهرس' }], { align: A.center, size: 20, bold: true, color: '#ffffff', after: 0 });
      let n = 0;
      groups.forEach(g => {
        add(bodyBox, [{ t: '◆ ' + cardClean_(g.bab) }], { align: A.right, size: 14, bold: true, color: PDF_C.green, before: 10, after: 3 });
        g.items.forEach(it => add(bodyBox, [{ t: askAr_(++n) + '. ', b: true, c: PDF_C.gold }, { t: cardClean_(it.title) }], { align: A.right, size: 12, indent: 16, after: 1 }));
      });
    }

    // المسائل
    let num = 0;
    groups.forEach(g => {
      if (multi) body.appendPageBreak();
      const bb = box(PDF_C.head, PDF_C.gold, 10);
      add(bb, [{ t: cardClean_(g.bab) }], { align: A.center, size: 20, bold: true, color: '#ffffff', after: 0 });
      add(bodyBox, [{ t: ' ' }], { size: 6, after: 0 });
      g.items.forEach(it => {
        num++;
        const tb = box('#f4efe0', PDF_C.gold, 6);
        add(tb, [{ t: 'المسألة (' + askAr_(num) + '): ', c: PDF_C.gold }, { t: cardClean_(it.title) }], { align: A.right, size: 16, bold: true, color: PDF_C.green, after: 0 });
        pdfMasala_(it, add, A, bodyBox, box);
        add(bodyBox, [{ t: ' ' }], { size: 8, after: 6 });
      });
    });

    body.editAsText().setFontFamily('Amiri');       // خط أميري للمستند كله دفعة واحدة
    hd.editAsText().setFontFamily('Amiri');
    doc.saveAndClose();
    return DriveApp.getFileById(id).getAs('application/pdf').setName(BOOK_SHORT + ' - ' + name.replace(/[\\/:*?"<>|]/g, ' ') + '.pdf');
  } finally {
    try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {}
  }
}

/* سطور المسألة كما في الجدول (الطريقة الأولى)، بتنسيق الكتاب */
function pdfMasala_(it, add, A, B, box) {
  const lines = it.text.split('\n');
  const start = lines.findIndex(l => l.trim().startsWith('✦')) + 1;
  let inNotes = false, tbox = null;
  add(B, [{ t: ' ' }], { size: 4, after: 0 });
  for (let i = Math.max(start, 1); i < lines.length; i++) {
    const l = lines[i].trim();
    if (!l) continue;
    if (/^ـ{3,}/.test(l)) { inNotes = true; tbox = null; add(B, [{ t: 'ــــــــــــــــ' }], { align: A.right, size: 10, color: PDF_C.gray, before: 6, after: 0 }); continue; }
    if (l.startsWith('📖')) { add(B, [{ t: cardClean_(l.replace('📖', ''), true) }], { align: A.left, size: 10.5, color: PDF_C.gray, before: 2, after: 2 }); continue; }
    if (inNotes) {
      if (/^التوثيق/.test(l)) { add(B, [{ t: 'التوثيق:' }], { align: A.right, size: 10, bold: true, color: PDF_C.gold, after: 1 }); continue; }
      add(B, [{ t: cardClean_(l, true) }], { align: A.right, size: 10, color: PDF_C.gray, after: 1, ls: 1.1 });
      continue;
    }
    let m;
    if ((m = l.match(/^⚖️\s*(الترجيح:)\s*(.*)$/))) {
      tbox = box('#fbf3d5', PDF_C.gold, 6);
      add(tbox, [{ t: m[1] + ' ', c: PDF_C.gold }, { t: cardClean_(m[2], true) }], { bold: true, after: 2 });
      continue;
    }
    if (tbox && (m = l.match(/^(سببه:)\s*(.*)$/))) { add(tbox, [{ t: m[1] + ' ', b: true, c: PDF_C.gold }, { t: cardClean_(m[2], true) }], { after: 2 }); continue; }
    tbox = null;
    if ((m = l.match(/^🔹\s*(القول [^:]+:)\s*(.*)$/))) { add(B, [{ t: m[1] + ' ', b: true, c: PDF_C.green }, { t: cardClean_(m[2], true) }], { before: 6 }); continue; }
    if (/^(الدليل|الأدلة|دليلهم|أدلته)\s*:?$/.test(l)) { add(B, [{ t: l.replace(/:?$/, ':') }], { align: A.right, bold: true, color: PDF_C.gray, after: 1 }); continue; }
    if (/^-\s+/.test(l)) { add(B, [{ t: '• ' + cardClean_(l.replace(/^-\s+/, ''), true) }], { indent: 16, after: 2 }); continue; }
    if ((m = l.match(/^(سببه:)\s*(.*)$/))) { add(B, [{ t: m[1] + ' ', b: true, c: PDF_C.gold }, { t: cardClean_(m[2], true) }]); continue; }
    if (l.startsWith('📌')) { add(B, [{ t: 'فائدة: ', b: true, c: PDF_C.green }, { t: cardClean_(l.replace('📌', ''), true) }], { before: 4 }); continue; }
    add(B, [{ t: cardClean_(l, true) }]);
  }
}

/* شغّلها من المحرر لتجربة ملف PDF لباب الحيض */
function pdfTest() {
  const tree = askTree_();
  let ki = 0, bi = tree[0].babs.findIndex(b => b.name.indexOf('الحيض') !== -1);
  if (bi < 0) bi = 0;
  PropertiesService.getScriptProperties().getKeys().filter(k => k.indexOf('pdf_') === 0).forEach(k => PropertiesService.getScriptProperties().deleteProperty(k));
  askPdf_(ADMIN_CHAT, ['pb', String(ki), String(bi)]);
}

/* ================== الصوت: كلّمه ويكلّمك، والاستماع للمسائل ================== */
const TTS_VER = 't4';

/* سؤال صوتي: يُفرَّغ نصًّا ثم يُجاب عنه نصًّا وصوتًا */
function askVoice_(m) {
  const chat = m.chat.id;
  const f = m.voice || m.audio;
  if (!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) return askSend_(chat, 'الأسئلة الصوتية غير مفعّلة الآن.');
  if ((f.duration || 0) > 120) return askSend_(chat, 'أرسل سؤالك في رسالة صوتية أقصر من دقيقتين.');
  askApi_('sendChatAction', { chat_id: chat, action: 'typing' });
  try {
    const fr = askApi_('getFile', { file_id: f.file_id });
    if (!fr.ok) throw new Error(fr.description);
    const token = PropertiesService.getScriptProperties().getProperty('ASK_TOKEN');
    const bytes = UrlFetchApp.fetch('https://api.telegram.org/file/bot' + token + '/' + fr.result.file_path).getBlob().getBytes();
    const mime = (f.mime_type || 'audio/ogg').replace('audio/opus', 'audio/ogg');
    const txt = aiGemini_([
      { inlineData: { mimeType: mime, data: Utilities.base64Encode(bytes) } },
      { text: 'فرّغ هذا التسجيل الصوتي العربي نصًّا كما قيل تمامًا، بالعربية الفصحى في الكتابة، دون أي تعليق أو زيادة. إن لم يكن فيه كلام مفهوم فاكتب: لا يوجد' }
    ], 'أنت تفرّغ التسجيلات الصوتية العربية إلى نص بدقة.', false).trim();
    if (!txt || txt === 'لا يوجد' || txt.length < 4) return askSend_(chat, 'لم أفهم التسجيل، أعده بصوت أوضح أو اكتب سؤالك.');
    askSend_(chat, '🎙️ فهمت سؤالك:\n«' + txt + '»');
    askAI_(m, txt, { voice: true });
  } catch (e) {
    console.error(e);
    askSend_(chat, 'تعذّر فهم التسجيل الآن، جرّب بعد قليل أو اكتب سؤالك.');
  }
}

function askListenMasala_(chat, row) {
  const it = askData_().find(x => x.row === row);
  if (!it) return;
  const props = PropertiesService.getScriptProperties();
  const key = 'aud_' + TTS_VER + '_' + row;
  const saved = props.getProperty(key);
  const token = props.getProperty('ASK_TOKEN');
  if (saved && tgAudio_(token, chat, saved, '🔊 ' + it.title, it.title).ok) return;
  const id = askSpeak_(chat, ttsMasalaText_(it), '🔊 ' + it.title, it.title);
  if (id) props.setProperty(key, id);
}

function askListenAnswer_(chat) {
  const a = CacheService.getScriptCache().get('ans_' + chat);
  if (!a) return askSend_(chat, 'انتهت مدة الجواب المحفوظ، اسأل مرة أخرى.');
  askSpeak_(chat, a, '🔊 الجواب صوتًا');
}

/* نص المسألة مهيأً للقراءة: بلا رموز ولا توثيق، والآيات يُشار إليها ولا تُقرأ آليًّا */
function ttsMasalaText_(it) {
  const lines = it.text.split('\n');
  const sep = lines.findIndex(l => /^ـ{3,}/.test(l.trim()));
  const body = (sep === -1 ? lines : lines.slice(0, sep)).filter(l => !l.startsWith('📖')).join('\n');
  return 'مسألة: ' + it.title + '.\n' + ttsClean_(body.replace(/^📚.*\n/, '').replace(/✦.*\n/, ''));
}
function ttsClean_(s) {
  return cardClean_(String(s), false)
    .replace(/﴿[^﴾]*﴾/g, 'الآيةَ الكريمة')
    .replace(/ﷺ/g, 'صلى الله عليه وسلم')
    .replace(/[«»"]/g, '').replace(/\n{2,}/g, '\n').trim();
}

/* يحوّل النص إلى صوت ويرسله؛ يعيد معرّف الملف في تيليجرام */
function askSpeak_(chat, text, caption, title) {
  askApi_('sendChatAction', { chat_id: chat, action: 'record_voice' });
  try {
    const wav = ttsMake_(ttsClean_(text).slice(0, 2500), 'اقرأ النص التالي بالعربية الفصحى بصوت هادئ رصين واضح، بلا موسيقى:');
    const token = PropertiesService.getScriptProperties().getProperty('ASK_TOKEN');
    const r = tgAudio_(token, chat, wav, caption, title || BOT_TITLE);
    if (!r.ok) throw new Error(r.description);
    const a = r.result.audio || r.result.document || r.result.voice || {};
    return a.file_id || '';
  } catch (e) {
    console.error(e);
    askSend_(chat, 'تعذّر تحويل النص إلى صوت الآن، حاول بعد قليل.');
    if (String(chat) !== ADMIN_CHAT) try { sendTelegram_(ADMIN_CHAT, 'تنبيه: خطأ في الصوت: ' + e.message, 'plain'); } catch (_) {}
    return '';
  }
}

function tgAudio_(token, chat, audio, caption, title) {
  const base = { chat_id: String(chat), caption: String(caption || '').slice(0, 1024) };
  let res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendAudio',
    { method: 'post', payload: Object.assign({ audio: audio, title: String(title || '').slice(0, 60), performer: BOOK_NAME }, base), muteHttpExceptions: true });
  let j = JSON.parse(res.getContentText());
  if (!j.ok && typeof audio !== 'string') {
    res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendDocument',
      { method: 'post', payload: Object.assign({ document: audio }, base), muteHttpExceptions: true });
    j = JSON.parse(res.getContentText());
  }
  return j;
}

/* Gemini TTS: نص ← ملف WAV */
function ttsMake_(text, style, speakers) {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) throw new Error('لم يُضبط GEMINI_KEY');
  const voice = PropertiesService.getScriptProperties().getProperty('TTS_VOICE') || 'Charon';
  // يُرسل النص وحده؛ لأن نموذج الصوت قد يقرأ التعليمات نفسها بصوت مسموع
  // speakers: {اسم: صوت} للحوار بأكثر من صوت
  const speech = speakers
    ? { multiSpeakerVoiceConfig: { speakerVoiceConfigs: Object.keys(speakers).map(n => ({ speaker: n, voiceConfig: { prebuiltVoiceConfig: { voiceName: speakers[n] } } })) } }
    : { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice } } };
  const body = { contents: [{ parts: [{ text: text }] }],
                 generationConfig: { responseModalities: ['AUDIO'], speechConfig: speech } };
  let lastErr = '';
  for (const model of ttsModels_()) {
    for (let attempt = 0; attempt < 2; attempt++) {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
        method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
      const code = res.getResponseCode();
      let j = {}; try { j = JSON.parse(res.getContentText()); } catch (e) {}
      if (code === 200) {
        const part = ((((j.candidates || [])[0] || {}).content || {}).parts || []).find(p => p.inlineData);
        if (part) {
          const rate = Number((part.inlineData.mimeType.match(/rate=(\d+)/) || [])[1] || 24000);
          return pcmToWav_(part.inlineData.data, rate);
        }
        lastErr = model + ': لا صوت في الجواب'; break;
      }
      lastErr = model + ' ' + code + ': ' + ((j.error && j.error.message) || '').slice(0, 150);
      if (code === 429 || code >= 500) { Utilities.sleep(3000 * (attempt + 1)); continue; }
      break;
    }
  }
  throw new Error('TTS: ' + lastErr);
}

function ttsModels_() {
  const props = PropertiesService.getScriptProperties();
  const fixed = props.getProperty('TTS_MODEL');
  const c = CacheService.getScriptCache();
  let list = null;
  try { list = JSON.parse(c.get('tmodels') || 'null'); } catch (e) {}
  if (!list) {
    list = [];
    try {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', {
        headers: { 'x-goog-api-key': props.getProperty('GEMINI_KEY') }, muteHttpExceptions: true });
      const names = (JSON.parse(res.getContentText()).models || [])
        .filter(x => (x.supportedGenerationMethods || []).indexOf('generateContent') !== -1)
        .map(x => x.name.replace('models/', '')).filter(n => /tts/.test(n));
      const ver = n => (n.match(/[\d.]+/) || ['0'])[0].split('.').map(Number);
      names.sort((a, b) => { const x = ver(a), y = ver(b); return (y[0] - x[0]) || ((y[1] || 0) - (x[1] || 0)) || (/flash/.test(b) - /flash/.test(a)); });
      list = names.slice(0, 4);
    } catch (e) { console.error(e); }
    if (!list.length) list = ['gemini-3.1-flash-tts-preview'];
    c.put('tmodels', JSON.stringify(list), 21600);
  }
  return fixed ? [fixed].concat(list.filter(m => m !== fixed)) : list;
}

/* يبطّئ الإلقاء قليلًا دون تغيير الصوت: يطيل الوقفات بين الجمل والكلمات (TTS_PAUSE، الافتراضي ١٫٧)
   ويكتم أصوات الشهيق (التنفّس) التي يضعها نموذج الصوت في الوقفات (TTS_BREATH: أعلى ارتفاع للشهقة، الافتراضي ٤٠٠٠، و٠ يوقفه) */
function ttsStretch_(pcm, rate) {
  const props = PropertiesService.getScriptProperties();
  const f = Number(props.getProperty('TTS_PAUSE') || 1.7);
  const bMax = Number(props.getProperty('TTS_BREATH') || 4000);
  const fb = Math.round(rate / 100) * 2;                 // إطار ١٠ ملّي ثانية بالبايت
  const nf = Math.ceil(pcm.length / fb), peak = new Array(nf);
  for (let k = 0; k < nf; k++) {
    let mx = 0; const end = Math.min((k + 1) * fb, pcm.length);
    for (let j = k * fb; j + 1 < end; j += 2) { const v = Math.abs((pcm[j + 1] << 8) | (pcm[j] & 255)); if (v > mx) mx = v; }
    peak[k] = mx;
  }
  const SIL = 600;
  // الشهقة: صوت خافت بين وقفتين (قبله وقفة ١٠٠ م.ث على الأقل، وبعده ٣٠ م.ث)، طوله ٦٠ إلى ٧٠٠ م.ث، ولا يبلغ ارتفاع الكلام
  const mute = new Array(nf).fill(false);
  if (bMax > SIL) {
    let k = 0;
    while (k < nf) {
      if (peak[k] >= SIL) { k++; continue; }
      let s0 = k; while (k < nf && peak[k] < SIL) k++;
      const silBefore = k - s0;
      let e = k, top = 0; while (e < nf && peak[e] >= SIL && peak[e] < bMax * 1.5) { top = Math.max(top, peak[e]); e++; }
      let s2 = e; while (s2 < nf && peak[s2] < SIL) s2++;
      const len = e - k, silAfter = s2 - e;
      if (silBefore >= 10 && len >= 6 && len <= 70 && top < bMax && (silAfter >= 3 || e >= nf)) for (let x = k; x < e; x++) mute[x] = true;
    }
  }
  const out = []; let run = 0;
  const flush = () => { if (f > 1 && run >= 8) { const extra = Math.round(run * (f - 1)) * fb; for (let q = 0; q < extra; q++) out.push(0); } run = 0; };
  for (let k = 0; k < nf; k++) {
    const st = k * fb, end = Math.min(st + fb, pcm.length);
    if (mute[k]) continue;                              // تُحذف الشهقة ولا تُحسب في الوقفة
    if (peak[k] < SIL) run++; else flush();
    for (let j = st; j < end; j++) out.push(pcm[j]);
  }
  flush();
  return out;
}

function pcmToWav_(b64, rate) {
  const pcm = ttsStretch_(Utilities.base64Decode(b64), rate);
  const n = pcm.length, h = [];
  const str = s => { for (let i = 0; i < s.length; i++) h.push(s.charCodeAt(i)); };
  const u32 = v => h.push(v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255);
  const u16 = v => h.push(v & 255, (v >> 8) & 255);
  str('RIFF'); u32(36 + n); str('WAVE'); str('fmt '); u32(16); u16(1); u16(1); u32(rate); u32(rate * 2); u16(2); u16(16); str('data'); u32(n);
  const out = h.map(x => (x > 127 ? x - 256 : x));
  for (let i = 0; i < n; i++) out.push(pcm[i]);
  return Utilities.newBlob(out, 'audio/wav', FILE_SLUG + '.wav');
}

/* شغّلها من المحرر: يصلك صوت مسألة «أكثر مدة النفاس» */
function voiceTest() {
  const it = askData_().find(x => x.title.indexOf('أكثر مدة النفاس') !== -1) || askData_()[0];
  PropertiesService.getScriptProperties().deleteProperty('aud_' + TTS_VER + '_' + it.row);
  askListenMasala_(ADMIN_CHAT, it.row);
}

/* ================== بودكاست السلسبيل اليومي ================== */
function morningExtras_(conf, rows, data) {
  if (new Date().getHours() >= 12) return;              // مع الدفعة الصباحية فقط
  if (!conf.podcastOff) { try { podcastDaily_(rows, data); } catch (e) { try { sendTelegram_(ADMIN_CHAT, 'تنبيه: تعذّر نشر بودكاست اليوم: ' + e.message, 'plain'); } catch (_) {} } }
  if (!conf.weatherOff) { try { weatherDaily_(); } catch (e) { try { sendTelegram_(ADMIN_CHAT, 'تنبيه: تعذّر إرسال أحكام الطقس: ' + e.message, 'plain'); } catch (_) {} } }
}

/* يختار مسألة خلافية من دفعة الصباح، ويكتب لها حلقة قصيرة ويحوّلها إلى صوت في القناة */
function podcastDaily_(rows, data, chat, dialogue) {
  if (dialogue === undefined) dialogue = PropertiesService.getScriptProperties().getProperty('PODCAST_MODE') === 'حوار';
  if (!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY')) return;
  const all = askData_();
  let pool = (rows || []).map(r => all.find(x => x.row === r)).filter(Boolean);
  if (!pool.length) pool = all.filter(x => /^\d+$/.test(x.msg)).slice(-10);
  const it = pool.find(x => /🔹 القول/.test(x.text)) || pool[0];
  if (!it) return;
  const script = dialogue ? podcastDialogue_(it) : aiGemini_(
    'نص المسألة من كتاب «' + BOOK_NAME + '»:\n\n' + it.kitab + '\n' + it.text,
    [
      'اكتب نص حلقة صوتية قصيرة اسمها «' + PODCAST + '»، تُقرأ في نحو دقيقتين (٢٢٠ إلى ٢٨٠ كلمة)، بالعربية الفصحى الميسرة.',
      'البنية: افتتاح قصير «السلام عليكم ورحمة الله وبركاته، وأهلًا بكم في ' + PODCAST + '»، ثم عرض المسألة سؤالًا، ' + (FIQH ? 'ثم الأقوال بإيجاز مع أبرز دليل لكل قول، ثم ترجيح المؤلف وسببه' : 'ثم شرح ما ذكره المؤلف فيها مع أبرز أدلته') + '، ثم فائدة عملية في جملة، ثم ختام قصير يدعو لمتابعة قناة فوائد ' + BOOK_SHORT + '.',
      'القواعد: اعتمد على النص المعطى وحده، ولا تضف قولًا ولا دليلًا ولا حكمًا من عندك، على منهج أهل السنة والجماعة.',
      'لا تكتب نص أي آية قرآنية، بل أشر إليها فقط، مثل: «واستدلوا بآية من سورة الطلاق».',
      'لا تذكر أرقام الحواشي ولا التخريج ولا أرقام الصفحات. اكتب نصًّا متصلًا للقراءة فقط، بلا عناوين ولا رموز ولا تنسيق. واجعل الجمل قصيرة، وأكثر من الفواصل والنقاط ليكون الإلقاء متمهّلًا.'
    ].join('\n'), false).trim();
  const wav = dialogue
    ? ttsMake_(script, '', { 'المقدم': PropertiesService.getScriptProperties().getProperty('TTS_VOICE_HOST') || 'Iapetus', 'الشارح': PropertiesService.getScriptProperties().getProperty('TTS_VOICE') || 'Charon' })
    : ttsMake_(script, 'اقرأ هذه الحلقة بالعربية الفصحى بصوت هادئ رصين دافئ، بإيقاع متوسط، بلا موسيقى:');
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  const link = /^\d+$/.test(it.msg) ? '\n📖 المسألة مكتوبة بأدلتها: ' + CHANNEL_URL + it.msg : '';
  const cap = '🎧 ' + PODCAST + '\n«' + it.title + '»' + link + '\n\n🤖 ' + BOT_TITLE + ': @' + (askBotName_() || BM_BOT) + '\n' + hashtag_(PODCAST);
  const r = tgAudio_(token, chat || CHANNEL, wav, cap, PODCAST + ' — ' + it.title);
  if (!r.ok) throw new Error(r.description);
}

/* نص حلقة حوارية بين «المقدم» و«الشارح» */
function podcastDialogue_(it) {
  let t = aiGemini_(
    'نص المسألة من كتاب «' + BOOK_NAME + '»:\n\n' + it.kitab + '\n' + it.text,
    [
      'اكتب حوارًا إذاعيًّا قصيرًا لحلقة «' + PODCAST + '» بين متحدثَين اثنين فقط: «المقدم» و«الشارح»، يُقرأ في نحو دقيقتين ونصف (٢٨٠ إلى ٣٤٠ كلمة)، بالعربية الفصحى الميسرة.',
      'كل سطر يبدأ باسم المتحدث ثم نقطتين، هكذا تمامًا: «المقدم: …» أو «الشارح: …»، بلا أي سطر آخر.',
      'المقدم يفتتح بـ«السلام عليكم ورحمة الله وبركاته، وأهلًا بكم في ' + PODCAST + '»، ويطرح المسألة سؤالًا بلسان الناس في حياتهم، ' + (FIQH ? 'ثم يسأل عن كل قول، ثم عن ترجيح الشيخ' : 'ثم يسأل عما ذكره المؤلف فيها ودليله') + '، ثم عن الفائدة العملية، ثم يختم بالدعاء والدعوة لمتابعة قناة مسائل ' + BOOK_SHORT + '.',
      'الشارح يجيب: ' + (FIQH ? 'الأقوال بإيجاز مع أبرز دليل لكل قول، ثم ترجيح المؤلف وسببه' : 'ما ذكره المؤلف مع أبرز أدلته') + '، ثم الفائدة العملية في جملة.',
      'القواعد: اعتمد على النص المعطى وحده، ولا تضف قولًا ولا دليلًا ولا حكمًا من عندك، على منهج أهل السنة والجماعة.',
      'لا تكتب نص أي آية قرآنية، بل أشر إليها فقط، مثل: «واستدلوا بآية من سورة الطلاق».',
      'لا تذكر أرقام الحواشي ولا التخريج ولا أرقام الصفحات، ولا رموزًا ولا تنسيقًا. اجعل الجمل قصيرة، وأكثر من الفواصل والنقاط ليكون الإلقاء متمهّلًا.'
    ].join('\n'), false).trim();
  t = t.split('\n').map(l => l.replace(/^[\s*#\-]*\**\s*(المقدّم|المقدم)\s*\**\s*[:：]/, 'المقدم:').replace(/^[\s*#\-]*\**\s*الشارح\s*\**\s*[:：]/, 'الشارح:'))
       .filter(l => /^(المقدم|الشارح):/.test(l)).join('\n');
  if (t.length < 200) throw new Error('تعذّر إعداد نص الحوار');
  return t;
}

/* شغّلها من المحرر: تصلك حلقة تجريبية (لا تُنشر في القناة) */
function podcastTest() { podcastDaily_([], null, ADMIN_CHAT); }

/* ================== أحكام الطقس ================== */
const WX_SHEET = 'الطقس';

function wxSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(WX_SHEET);
  if (!sh) { sh = ss.insertSheet(WX_SHEET); sh.appendRow(['المستخدم', 'المدينة', 'خط العرض', 'خط الطول', 'مفعّل']); sh.setRightToLeft(true); }
  return sh;
}
function wxUser_(chat) {
  const v = wxSheet_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(chat)) return { i: i + 1, city: v[i][1], lat: +v[i][2], lon: +v[i][3], on: v[i][4] !== 'لا' };
  return null;
}

function askWeather_(m) {
  const chat = m.chat.id;
  const u = wxUser_(chat);
  if (!u) {
    CacheService.getScriptCache().put('st_city_' + chat, '1', 600);
    return askSend_(chat, '🌦️ أحكام الطقس\nكل صباح أنظر في طقس مدينتك؛ فإن كان مطرًا أو بردًا شديدًا أو حرًّا شديدًا أرسلت لك مسائله من «' + BOOK_SHORT + '»: الجمع للمطر، والتيمم للبرد، والمسح على الخفين، والإبراد بالظهر.\n\nاكتب اسم مدينتك، مثل: تبوك');
  }
  const w = wxToday_(u.lat, u.lon);
  const items = wxMasail_(w, askData_());
  const kb = items.map(x => [{ text: '✦ ' + x.it.title.slice(0, 55), callback_data: 'r:' + x.it.row }]);
  kb.push([{ text: '🏙️ تغيير المدينة', callback_data: 'wc' }, { text: u.on ? '🔕 إيقاف التنبيه' : '🔔 تشغيل التنبيه', callback_data: 'wo' }]);
  askApi_('sendMessage', { chat_id: chat, text: '🌦️ طقس ' + u.city + ' اليوم: ' + wxDesc_(w) + '\n' +
    (items.length ? 'مسائل تناسب طقس اليوم:' : 'لا توجد مسائل خاصة بطقس اليوم.') +
    '\n\n' + (u.on ? '🔔 التنبيه الصباحي مفعّل.' : '🔕 التنبيه الصباحي موقوف.'), reply_markup: { inline_keyboard: kb } });
}

function weatherSetCity_(m, q) {
  const chat = m.chat.id;
  CacheService.getScriptCache().remove('st_city_' + chat);
  const res = UrlFetchApp.fetch('https://geocoding-api.open-meteo.com/v1/search?count=1&language=ar&name=' + encodeURIComponent(q.trim()), { muteHttpExceptions: true });
  const g = ((JSON.parse(res.getContentText() || '{}').results) || [])[0];
  if (!g) return askSend_(chat, 'لم أجد مدينة باسم «' + q + '». اضغط ' + ASK_BTN.weather + ' وجرّب اسمًا آخر.');
  const sh = wxSheet_(), u = wxUser_(chat);
  const row = [String(chat), g.name + (g.country ? '، ' + g.country : ''), g.latitude, g.longitude, 'نعم'];
  if (u) sh.getRange(u.i, 1, 1, 5).setValues([row]); else sh.appendRow(row);
  askSend_(chat, '✅ حُفظت مدينتك: ' + row[1] + '\nسيصلك كل صباح ما يناسب طقسها من المسائل، إن كان فيه مطر أو برد أو حر شديد.');
  askWeather_(m);
}

function weatherOff_(chat) {
  const u = wxUser_(chat); if (!u) return;
  wxSheet_().getRange(u.i, 5).setValue(u.on ? 'لا' : 'نعم');
  askSend_(chat, u.on ? '🔕 أوقفت تنبيه الطقس الصباحي.' : '🔔 شغّلت تنبيه الطقس الصباحي.');
}

function wxToday_(lat, lon) {
  const c = CacheService.getScriptCache(), k = 'wx_' + lat.toFixed(1) + '_' + lon.toFixed(1);
  const hit = c.get(k); if (hit) return JSON.parse(hit);
  const res = UrlFetchApp.fetch('https://api.open-meteo.com/v1/forecast?latitude=' + lat + '&longitude=' + lon +
    '&daily=weathercode,precipitation_sum,temperature_2m_min,temperature_2m_max,windspeed_10m_max&timezone=auto&forecast_days=1', { muteHttpExceptions: true });
  const d = (JSON.parse(res.getContentText() || '{}').daily) || {};
  const w = { code: (d.weathercode || [0])[0], rain: (d.precipitation_sum || [0])[0], tmin: (d.temperature_2m_min || [20])[0], tmax: (d.temperature_2m_max || [25])[0], wind: (d.windspeed_10m_max || [0])[0] };
  c.put(k, JSON.stringify(w), 3 * 3600);
  return w;
}

function wxDesc_(w) {
  const rain = w.rain >= 1 || [51,53,55,56,57,61,63,65,66,67,80,81,82,95,96,99].indexOf(w.code) !== -1;
  const p = [];
  if (rain) p.push('🌧️ مطر (' + w.rain + ' ملم)');
  if (w.tmin <= 5) p.push('❄️ برد شديد (الصغرى ' + Math.round(w.tmin) + '°)');
  if (w.tmax >= 42) p.push('🔥 حر شديد (العظمى ' + Math.round(w.tmax) + '°)');
  if (w.wind >= 45) p.push('💨 رياح شديدة (' + Math.round(w.wind) + ' كم/س)');
  return p.length ? p.join('، ') : 'معتدل (' + Math.round(w.tmin) + '° – ' + Math.round(w.tmax) + '°)';
}

function wxMasail_(w, data) {
  const out = [];
  const add = (re, field, n) => data.filter(x => re.test(x[field])).slice(0, n).forEach(it => { if (!out.some(o => o.it.row === it.row)) out.push({ it }); });
  const rain = w.rain >= 1 || [51,53,55,56,57,61,63,65,66,67,80,81,82,95,96,99].indexOf(w.code) !== -1;
  if (rain || w.wind >= 45) { add(/المطر|الوحل|الريح/, 'title', 4); add(/فصل في الجمع/, 'bab', 2); }
  if (w.tmin <= 5) { add(/البرد/, 'title', 2); add(/مسح الخفين/, 'bab', 3); }
  if (w.tmax >= 42) add(/الإبراد|شدة الحر|الحر/, 'title', 2);
  return out.slice(0, 6);
}

/* كل صباح: يرسل لكل مشترك مسائل طقس مدينته إن كان فيه ما يستدعي */
function weatherDaily_() {
  const v = wxSheet_().getDataRange().getValues().slice(1);
  if (!v.length) return;
  const data = askData_();
  v.forEach(r => {
    if (r[4] === 'لا') return;
    try {
      const w = wxToday_(+r[2], +r[3]);
      const items = wxMasail_(w, data);
      if (!items.length) return;
      askApi_('sendMessage', { chat_id: r[0], text: '🌦️ صباح الخير، طقس ' + r[1] + ' اليوم: ' + wxDesc_(w) + '\nمسائل تهمّك اليوم من «' + BOOK_SHORT + '»:',
        reply_markup: { inline_keyboard: items.map(x => [{ text: '✦ ' + x.it.title.slice(0, 55), callback_data: 'r:' + x.it.row }]) } });
    } catch (e) { console.error(e); }
  });
}

/* ================== ما خالف فيه المؤلف المذهب ================== */
const ASK_ORD2 = { 'الأول': 0, 'الثاني': 1, 'الثالث': 2, 'الرابع': 3, 'الخامس': 4, 'السادس': 5 };

function khilafItems_(data) {
  const marks = BK.madhhabMarks || [];
  if (!marks.length) return [];
  return (data || askData_()).filter(it => {
    const L = it.text.split('\n');
    const qs = L.filter(l => l.startsWith('🔹 القول'));
    const tr = L.find(l => l.startsWith('⚖️'));
    if (qs.length && tr) {
      const mi = qs.findIndex(q => marks.some(x => q.indexOf(x) !== -1));
      const m = tr.match(/القول (الأول|الثاني|الثالث|الرابع|الخامس|السادس)/);
      return mi >= 0 && m && ASK_ORD2[m[1]] !== mi;
    }
    return !!BK.matnAuthor && it.text.indexOf(BK.matnAuthor) !== -1 && /(محل نظر|والصحيح|والصواب)/.test(it.text);
  });
}

function askKhilafKitabs_(chat, mid) {
  const items = khilafItems_();
  if (!(BK.madhhabMarks || []).length) return askSend_(chat, 'هذه الميزة غير مفعّلة في هذا البوت.');
  const ks = [];
  items.forEach(it => { let k = ks.find(x => x.name === it.kitab); if (!k) { k = { name: it.kitab, n: 0 }; ks.push(k); } k.n++; });
  const tree = askTree_().map(k => k.name);
  const kb = ks.map(k => [{ text: '📗 ' + k.name + ' (' + askAr_(k.n) + ')', callback_data: 'x:' + tree.indexOf(k.name) + ':0' }]);
  askMenu_(chat, mid, '📌 ما رجّح فيه المؤلف خلاف المذهب' + (BK.madhhab ? ' ' + BK.madhhab : '') + '\n' + askAr_(items.length) + ' مسألة في «' + BOOK_NAME + '».\nاختر الكتاب:', kb);
}

function askKhilafList_(chat, mid, ki, pg) {
  const kname = askTree_()[ki] && askTree_()[ki].name;
  const items = khilafItems_().filter(it => it.kitab === kname);
  if (!items.length) return;
  const pages = Math.ceil(items.length / ASK_PAGE);
  const kb = items.slice(pg * ASK_PAGE, pg * ASK_PAGE + ASK_PAGE).map(it => [{ text: '✦ ' + it.title.slice(0, 60), callback_data: 'r:' + it.row }]);
  const nav = [];
  if (pg > 0) nav.push({ text: '→ السابق', callback_data: 'x:' + ki + ':' + (pg - 1) });
  if (pg < pages - 1) nav.push({ text: 'التالي ←', callback_data: 'x:' + ki + ':' + (pg + 1) });
  if (nav.length) kb.push(nav);
  kb.push([{ text: '↩️ الكتب', callback_data: 'xk' }]);
  askMenu_(chat, mid, '📌 ' + kname + ': ما خالف فيه المؤلف المذهب (' + askAr_(items.length) + ')' + (pages > 1 ? '\nصفحة ' + askAr_(pg + 1) + ' من ' + askAr_(pages) : ''), kb);
}

/* ================== فهرس الأحاديث والآثار ================== */
const HD_SRC = [['bm', 'متفق عليه (البخاري ومسلم)'], ['b', 'البخاري'], ['m', 'مسلم'], ['d', 'أبو داود'], ['t', 'الترمذي'], ['n', 'النسائي'], ['j', 'ابن ماجه'], ['a', 'أحمد'], ['w', 'الموطأ'], ['o', 'غيرها']];

function hadithIndex_() {
  const out = [], seen = {};
  askData_().forEach(it => {
    const L = it.text.split('\n');
    const sep = L.findIndex(l => /^ـ{3,}/.test(l.trim()));
    if (sep === -1) return;
    const notes = {};
    L.slice(sep + 1).forEach(l => { const m = l.trim().match(/^\(([٠-٩]+)\)\s*(.+)$/); if (m) notes[m[1]] = m[2]; });
    const body = L.slice(0, sep).join('\n');
    const re = /«([^»]{8,400})»\s*\(([٠-٩]+)\)/g;
    let m;
    while ((m = re.exec(body))) {
      const n = notes[m[2]] || '';
      if (!/البخاري|مسلم|أبو داود|الترمذي|النسائي|ابن ماجه|أحمد|الموطأ|ابن حبان|الدارقطني|البيهقي|الحاكم|ابن خزيمة|عبد الرزاق|ابن أبي شيبة|الدارمي/.test(n)) continue;
      const k = askNorm_(m[1]).slice(0, 60);
      if (seen[k]) continue;
      seen[k] = 1;
      out.push({ h: m[1].trim(), n: n.trim(), row: it.row, title: it.title });
    }
  });
  return out;
}

function hdIn_(x, code) {
  const has = s => x.n.indexOf(s) !== -1;
  switch (code) {
    case 'bm': return has('البخاري') && has('مسلم');
    case 'b': return has('البخاري'); case 'm': return has('مسلم');
    case 'd': return has('أبو داود'); case 't': return has('الترمذي'); case 'n': return has('النسائي');
    case 'j': return has('ابن ماجه'); case 'a': return has('أحمد'); case 'w': return has('الموطأ');
    default: return !/البخاري|مسلم|أبو داود|الترمذي|النسائي|ابن ماجه|أحمد|الموطأ/.test(x.n);
  }
}

function askHadithMenu_(chat, mid) {
  const idx = hadithIndex_();
  const kb = HD_SRC.map(([c, name]) => [{ text: '📜 ' + name + ' (' + askAr_(idx.filter(x => hdIn_(x, c)).length) + ')', callback_data: 'hs:' + c + ':0' }]);
  askMenu_(chat, mid, '📜 فهرس الأحاديث والآثار في «' + BOOK_NAME + '»\n' + askAr_(idx.length) + ' حديثًا وأثرًا مخرّجًا.\n\nاختر المصدر، أو اكتب للبوت: حديث + كلمات منه\nمثل: حديث إنما الأعمال بالنيات', kb);
}

function askHadithList_(chat, mid, code, pg) {
  const idx = hadithIndex_();
  const list = idx.map((x, i) => ({ x, i })).filter(o => hdIn_(o.x, code));
  const name = (HD_SRC.find(s => s[0] === code) || [0, ''])[1];
  const pages = Math.max(1, Math.ceil(list.length / ASK_PAGE));
  const kb = list.slice(pg * ASK_PAGE, pg * ASK_PAGE + ASK_PAGE).map(o => [{ text: '«' + o.x.h.slice(0, 55) + (o.x.h.length > 55 ? '…' : '') + '»', callback_data: 'hi:' + o.i }]);
  const nav = [];
  if (pg > 0) nav.push({ text: '→ السابق', callback_data: 'hs:' + code + ':' + (pg - 1) });
  if (pg < pages - 1) nav.push({ text: 'التالي ←', callback_data: 'hs:' + code + ':' + (pg + 1) });
  if (nav.length) kb.push(nav);
  kb.push([{ text: '↩️ المصادر', callback_data: 'hm' }]);
  askMenu_(chat, mid, '📜 ' + name + ' (' + askAr_(list.length) + ')\nصفحة ' + askAr_(pg + 1) + ' من ' + askAr_(pages), kb);
}

function askHadithShow_(chat, i) {
  const x = hadithIndex_()[i];
  if (!x) return;
  askApi_('sendMessage', { chat_id: chat, text: '📜 «' + x.h + '»\n\n📚 التخريج: ' + x.n + '\n\n✦ استدل به المؤلف في مسألة: ' + x.title,
    reply_markup: { inline_keyboard: [[{ text: '📖 المسألة كاملة', callback_data: 'r:' + x.row }]] } });
}

function askHadithSearch_(chat, q) {
  const words = askNorm_(q).split(' ').filter(w => w.length > 1);
  const idx = hadithIndex_();
  const hits = idx.map((x, i) => {
    const t = askNorm_(x.h);
    return { i, x, s: words.filter(w => t.indexOf(w) !== -1).length };
  }).filter(o => o.s >= Math.max(1, Math.ceil(words.length * 0.6))).sort((a, b) => b.s - a.s).slice(0, 8);
  if (!hits.length) return askSend_(chat, 'لم أجد حديثًا فيه «' + q + '» في أحاديث الكتاب.');
  askApi_('sendMessage', { chat_id: chat, text: '📜 أحاديث فيها «' + q + '»:',
    reply_markup: { inline_keyboard: hits.map(o => [{ text: '«' + o.x.h.slice(0, 55) + (o.x.h.length > 55 ? '…' : '') + '»', callback_data: 'hi:' + o.i }]) } });
}

/* ================== أين وقفت في قناة الفوائد ==================
 * تحت كل فائدة في القناة زرّان: «احفظ مكاني هنا» و«أين وقفت؟».
 * القناة لا تحفظ مكان كل قارئ، فيحفظه البوت بصمت ثم يرجعك إلى الفائدة في القناة.
 */
const BM_SHEET = 'مكان القراءة';

function bmMarkup_(row) {
  return { inline_keyboard: [[
    { text: '📍 احفظ مكاني هنا', url: 'https://t.me/' + BM_BOT + '?start=m' + row },
    { text: '📖 أين وقفت؟', url: 'https://t.me/' + BM_BOT + '?start=w' }]] };
}

function bmSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(BM_SHEET);
  if (!sh) { sh = ss.insertSheet(BM_SHEET); sh.appendRow(['المستخدم', 'الصف', 'التاريخ']); sh.hideSheet(); }
  return sh;
}
function bmGet_(chat) {
  const v = bmSheet_().getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(chat)) return { i: i + 1, row: Number(v[i][1]) || 0 };
  return { i: 0, row: 0 };
}

function bmStart_(m, arg) {
  const chat = m.chat.id;
  const data = askData_();
  const link = it => /^\d+$/.test(it.msg) ? CHANNEL_URL + it.msg : '';
  if (arg[0] === 'm') {
    const row = Number(arg.slice(1)), it = data.find(x => x.row === row);
    if (!it) return askSend_(chat, 'لم أجد هذه الفائدة.');
    const st = bmGet_(chat), sh = bmSheet_(), rec = [String(chat), row, new Date()];
    if (st.i) sh.getRange(st.i, 1, 1, 3).setValues([rec]); else sh.appendRow(rec);
    const kb = link(it) ? [[{ text: '↩️ ارجع إلى القناة', url: link(it) }]] : [];
    return askApi_('sendMessage', { chat_id: chat, text: '📍 حفظتُ مكانك عند الفائدة (' + askAr_(row - NUM_OFFSET) + '):\n«' + it.title + '»\n\nمتى رجعت إلى القناة اضغط «📖 أين وقفت؟» تحت أي فائدة، فأوصلك إلى هنا.', reply_markup: { inline_keyboard: kb } });
  }
  const st = bmGet_(chat);
  const i = data.findIndex(x => x.row === st.row);
  if (i === -1) return askSend_(chat, '📖 لم تحفظ مكانًا بعد.\nفي قناة الفوائد اضغط «📍 احفظ مكاني هنا» تحت آخر فائدة قرأتها، فأحفظها لك.');
  const it = data[i], nx = data.slice(i + 1).find(x => /^\d+$/.test(x.msg));
  const kb = [];
  if (link(it)) kb.push([{ text: '📍 الفائدة التي وقفت عندها', url: link(it) }]);
  if (nx) kb.push([{ text: '▶️ أكمل من التي بعدها', url: link(nx) }]);
  const posted = data.filter(x => /^\d+$/.test(x.msg)).length;
  const done = data.slice(0, i + 1).filter(x => /^\d+$/.test(x.msg)).length;
  askApi_('sendMessage', { chat_id: chat, text: '📖 وقفتَ عند الفائدة (' + askAr_(it.row - NUM_OFFSET) + '):\n«' + it.title + '»\n' + it.kitab + ' — ' + it.bab +
    '\n\nقرأتَ ' + askAr_(done) + ' من ' + askAr_(posted) + ' فائدة نُشرت في القناة' + (posted > done ? '، وبقي لك ' + askAr_(posted - done) + '.' : '، وأنت على آخرها 🌿'),
    reply_markup: { inline_keyboard: kb } });
}

/* للمشرف: يضيف الزرين إلى الفوائد التي نُشرت قبل هذه الميزة (على دفعات) */
function bmBackfill_(chat, reset, auto) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('BOT_TOKEN');
  if (reset) props.deleteProperty('bm_fill');
  const from = Number(props.getProperty('bm_fill') || 0);
  const list = askData_().filter(x => /^\d+$/.test(x.msg) && x.row > from);
  const t0 = Date.now();
  let ok = 0, bad = 0, err = '', last = from;
  for (const it of list) {
    if (Date.now() - t0 > 270000) break;
    const j = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/editMessageReplyMarkup', { method: 'post', contentType: 'application/json',
      payload: JSON.stringify({ chat_id: CHANNEL, message_id: Number(it.msg), reply_markup: bmMarkup_(it.row) }), muteHttpExceptions: true }).getContentText());
    if (j.ok || /not modified|not found/i.test(j.description || '')) ok++;
    else if (j.error_code === 429) { Utilities.sleep(Math.min(60, (j.parameters && j.parameters.retry_after) || 10) * 1000 + 500); continue; }
    else { bad++; if (!err) err = j.description; if (bad >= 5 && ok === 0) break; }
    last = it.row;
    Utilities.sleep(3200);                         // تيليجرام يسمح بنحو ٢٠ تعديلًا في الدقيقة للقناة
  }
  if (ok) props.setProperty('bm_fill', String(last));
  const left = list.filter(x => x.row > last).length;
  // إكمال تلقائي: مشغّل بعد دقيقة حتى تنتهي كل الفوائد
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'askTest').forEach(t => ScriptApp.deleteTrigger(t));
  if (left > 0 && ok) {
    props.setProperty('bm_job', '1');
    ScriptApp.newTrigger('askTest').timeBased().after(60 * 1000).create();
  } else props.deleteProperty('bm_job');
  if (auto && left > 0 && ok) return;              // لا رسائل في الدفعات الوسطى
  askSend_(chat, (ok ? '✅ أُضيف الزران إلى ' + askAr_(ok) + ' فائدة' + (auto ? ' في الدفعة الأخيرة.' : '.') : '❌ لم يُضف الزران إلى أي فائدة.') +
    (bad ? '\nتعذّر في ' + askAr_(bad) + ': ' + err : '') +
    (left > 0 && ok ? '\nبقي ' + askAr_(left) + '، وسأكملها تلقائيًّا كل دقيقة حتى تنتهي، وأخبرك.' : (ok && !left ? '\nاكتملت كل الفوائد المنشورة 🌿' : '')));
}

/* للمشرف: رسالة ثابتة في القناة «أين وقفت؟» */
function bmPin_(chat) {
  const id = sendTelegram_(CHANNEL, '📖 أين وقفت في قراءة الفوائد؟\n\nتحت كل فائدة زر «📍 احفظ مكاني هنا»؛ اضغطه عند آخر فائدة تقرؤها.\nومتى رجعت فاضغط الزر بالأسفل، فأوصلك إلى حيث وقفت.', 'plain',
    { inline_keyboard: [[{ text: '📖 أين وقفت؟', url: 'https://t.me/' + BM_BOT + '?start=w' }]] });
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  const r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/pinChatMessage', { method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ chat_id: CHANNEL, message_id: id, disable_notification: true }), muteHttpExceptions: true }).getContentText());
  askSend_(chat, r.ok ? '✅ نُشرت رسالة «أين وقفت؟» وثُبّتت في القناة.' : '✅ نُشرت الرسالة في القناة، لكن تعذّر تثبيتها (' + r.description + '). ثبّتها يدويًّا: ' + CHANNEL_URL + id);
}

/* ================== صفحة «اسأل السلسبيل» العامة ================== */
function doGet(e) {
  const html = SpreadsheetApp.openById(SHEET_ID).getSheetByName('site').getRange('A1').getValue() || bookPage_();
  return HtmlService.createHtmlOutput(html)
    .setTitle(BOT_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function siteData() {
  return askData_().map(it => [it.kitab, it.bab, it.title, it.text.split('\n').slice(1).join('\n')]);
}


/* ================== 🎧 استمع لفوائد: من رقم إلى رقم بأسلوب البودكاست ================== */
const LS_MAX = 15;          // أقصى عدد في الطلب الواحد (حماية لحصة Gemini المجانية)
const LS_VER = 'l1';

function lsDigits_(s) { return String(s).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)); }
function lsPosted_() { return askData_().filter(x => /^\d+$/.test(x.msg)); }

function lsAsk_(chat) {
  const posted = lsPosted_();
  const last = posted.length ? posted[posted.length - 1].row - NUM_OFFSET : 0;
  CacheService.getScriptCache().put('st_ls_' + chat, '1', 900);
  askSend_(chat, '🎧 اكتب رقم الفائدة التي تبدأ منها، وإلى أين تنتهي:\n\n' +
    '• «' + askAr_(Math.max(1, last - 4)) + '-' + askAr_(last) + '» ← من الفائدة ' + askAr_(Math.max(1, last - 4)) + ' إلى ' + askAr_(last) + '\n' +
    '• «' + askAr_(Math.max(1, last - 4)) + '» وحده ← منه إلى آخر فائدة نُشرت في القناة\n\n' +
    'آخر فائدة منشورة الآن: (' + askAr_(last) + ').\nتصلك كل فائدة مقطعًا صوتيًّا مستقلًّا، وأقصى الطلب الواحد ' + askAr_(LS_MAX) + ' فائدة.');
}

function lsStart_(chat, q) {
  CacheService.getScriptCache().remove('st_ls_' + chat);
  const nums = (lsDigits_(q).match(/\d+/g) || []).map(Number);
  if (!nums.length) return askSend_(chat, 'اكتب الأرقام هكذا: 420-430');
  const posted = lsPosted_();
  if (!posted.length) return askSend_(chat, 'لا توجد فوائد منشورة بعد.');
  const lastN = posted[posted.length - 1].row - NUM_OFFSET;
  let a = nums[0], b = nums.length > 1 ? nums[1] : lastN;
  if (a > b) { const t = a; a = b; b = t; }
  let rows = posted.filter(x => x.row - NUM_OFFSET >= a && x.row - NUM_OFFSET <= b).map(x => x.row);
  if (!rows.length) return askSend_(chat, 'لم أجد فوائد منشورة بين (' + askAr_(a) + ') و(' + askAr_(b) + '). آخر فائدة منشورة: (' + askAr_(lastN) + ').');
  let note = '';
  if (rows.length > LS_MAX) { note = '\n(الطلب الواحد ' + askAr_(LS_MAX) + ' فائدة، فأبدأ بأولها، ثم اطلب الباقي بعدها.)'; rows = rows.slice(0, LS_MAX); }
  const props = PropertiesService.getScriptProperties();
  const job = JSON.parse(props.getProperty('ls_job') || 'null');
  if (job && job.rows.length > job.i && String(job.chat) !== String(chat) && Date.now() - job.t < 20 * 60000)
    return askSend_(chat, '⏳ يُجهَّز الآن استماع لمستمع آخر، حاول بعد دقائق.');
  props.setProperty('ls_job', JSON.stringify({ chat: String(chat), rows: rows, i: 0, t: Date.now(), t0: Date.now() }));
  askApi_('sendMessage', { chat_id: chat, text: '🎧 أجهّز لك ' + askAr_(rows.length) + ' فائدة، من (' + askAr_(rows[0] - NUM_OFFSET) + ') إلى (' + askAr_(rows[rows.length - 1] - NUM_OFFSET) + ').\nتصلك تباعًا، كل فائدة في نحو دقيقة.\nولإيقافها في أي وقت اكتب «قف» أو اضغط الزر.' + note,
    reply_markup: { inline_keyboard: [[{ text: '⏹️ قف', callback_data: 'lsx' }]] } });
  lsRun_(90 * 1000);   // أول فائدة الآن، والباقي يكمله البوت تلقائيًّا
}

function lsRun_(budget) {
  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getUserLock();
  if (!lock.tryLock(1000)) return lsSchedule_();
  try {
    const t0 = Date.now(); budget = budget || 4.5 * 60000;
    let job = JSON.parse(props.getProperty('ls_job') || 'null');
    if (!job) return;
    const data = askData_();
    while (job.i < job.rows.length && Date.now() - t0 < budget) {
      const cur = JSON.parse(props.getProperty('ls_job') || 'null');      // أُوقف؟
      if (!cur || cur.chat !== job.chat || cur.t0 !== job.t0) return;
      const it = data.find(x => x.row === job.rows[job.i]);
      if (it) {
        try { lsSendOne_(job.chat, it); }
        catch (e) {
          const quota = /429|quota|RESOURCE_EXHAUSTED/i.test(e.message);
          askSend_(job.chat, quota
            ? '⏸️ توقفت عند الفائدة (' + askAr_(it.row - NUM_OFFSET) + ') لأن الحد المجاني اليومي للصوت عند Google انتهى. اطلبها غدًا بإذن الله: «استمع من ' + askAr_(it.row - NUM_OFFSET) + '»'
            : '⚠️ تعذّر تجهيز الفائدة (' + askAr_(it.row - NUM_OFFSET) + ') الآن، فتجاوزتها.');
          if (quota) { props.deleteProperty('ls_job'); return; }
        }
      }
      job.i++; job.t = Date.now();
      const now = JSON.parse(props.getProperty('ls_job') || 'null');
      if (!now || now.t0 !== job.t0) return;                             // أُوقف أثناء التجهيز
      props.setProperty('ls_job', JSON.stringify(job));
    }
    if (job.i >= job.rows.length) {
      props.deleteProperty('ls_job');
      askSend_(job.chat, '✅ انتهت الفوائد المطلوبة. لسماع غيرها اضغط «' + ASK_BTN.listen + '» 🌿');
    } else lsSchedule_();
  } finally { lock.releaseLock(); }
}

function lsSchedule_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'askTest' && t.getTriggerSource() === ScriptApp.TriggerSource.CLOCK)
    .forEach(t => { try { ScriptApp.deleteTrigger(t); } catch (e) {} });
  ScriptApp.newTrigger('askTest').timeBased().after(30 * 1000).create();
}

function lsSendOne_(chat, it) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('ASK_TOKEN');
  const n = it.row - NUM_OFFSET;
  const cap = '🎧 الفائدة (' + askAr_(n) + '): «' + it.title + '»' + (/^\d+$/.test(it.msg) ? '\n📖 مكتوبة: ' + CHANNEL_URL + it.msg : '');
  const title = '(' + n + ') ' + it.title;
  const key = 'lsa_' + LS_VER + '_' + TTS_VER + '_' + it.row;
  const saved = props.getProperty(key);
  if (saved && tgAudio_(token, chat, saved, cap, title).ok) return;
  askApi_('sendChatAction', { chat_id: chat, action: 'record_voice' });
  const script = aiGemini_(
    'نص المسألة من كتاب «' + BOOK_NAME + '»:\n\n' + it.kitab + ' — ' + it.bab + '\n' + it.text,
    [
      'اكتب نصًّا صوتيًّا قصيرًا بأسلوب «' + PODCAST + '»، يُقرأ في نحو دقيقة ونصف (١٦٠ إلى ٢٣٠ كلمة)، بالعربية الفصحى الميسرة.',
      'ابدأ مباشرة بـ«الفائدة رقم ' + n + ': ' + it.title + '.» بلا سلام ولا ترحيب ولا ختام، لأن الفوائد تُسمع متتابعة.',
      'ثم اعرض المسألة سؤالًا، ثم الأقوال بإيجاز مع أبرز دليل لكل قول، ثم ترجيح المؤلف وسببه إن وُجد، ثم فائدة عملية في جملة. وإن لم يكن فيها خلاف فاشرحها شرحًا مبسطًا.',
      'القواعد: اعتمد على النص المعطى وحده، ولا تضف قولًا ولا دليلًا ولا حكمًا من عندك، على منهج أهل السنة والجماعة.',
      'لا تكتب نص أي آية قرآنية، بل أشر إليها فقط، مثل: «واستدلوا بآية من سورة البقرة».',
      'لا تذكر أرقام الحواشي ولا التخريج ولا أرقام الصفحات. اكتب نصًّا متصلًا للقراءة فقط، بلا عناوين ولا رموز ولا تنسيق، بجمل قصيرة وفواصل كثيرة ليكون الإلقاء متمهّلًا.'
    ].join('\n'), false).trim();
  const wav = ttsMake_(ttsClean_(script), '');
  const r = tgAudio_(token, chat, wav, cap, title);
  if (!r.ok) throw new Error(r.description);
  const a = r.result.audio || r.result.document || {};
  if (a.file_id) props.setProperty(key, a.file_id);
}

function lsStop_(chat) {
  const props = PropertiesService.getScriptProperties();
  const job = JSON.parse(props.getProperty('ls_job') || 'null');
  CacheService.getScriptCache().remove('st_ls_' + chat);
  if (!job || (String(job.chat) !== String(chat) && String(chat) !== ADMIN_CHAT)) return askSend_(chat, 'لا يوجد استماع يعمل الآن.');
  props.deleteProperty('ls_job');
  const next = job.rows[Math.min(job.i + 1, job.rows.length - 1)] - NUM_OFFSET;
  askSend_(chat, '⏹️ أوقفتُ الاستماع' + (job.i + 1 < job.rows.length ? '، ولن يُرسَل بعده شيء.\nلتكمل لاحقًا اكتب: «استمع من ' + askAr_(next) + '»' : '.'));
}


/* ================== إعداد كتاب جديد (للقالب) ================== */
function bookProblems_() {
  const p = [], miss = v => !v || /ضع|اكتب/.test(String(v));
  if (miss(BK.name)) p.push('اسم الكتاب (name) ناقص.');
  if (miss(BK.shortName)) p.push('الاسم المختصر (shortName) ناقص.');
  if (miss(BK.author)) p.push('اسم المؤلف (author) ناقص.');
  if (!/^@[A-Za-z]\w{3,}$/.test(CHANNEL)) p.push('معرّف القناة (channel) يجب أن يكون بصيغة ‎@name، والقناة عامة.');
  if (!/^[A-Za-z]\w{3,}$/.test(BM_BOT)) p.push('معرّف البوت (botUser) ناقص أو غير صحيح.');
  if (!/^\d+$/.test(ADMIN_CHAT)) p.push('رقم المشرف (adminChat) ناقص. راسل البوت ثم شغّل myId لتعرفه.');
  if (!SHEET_ID) p.push('لا يوجد جدول. شغّل newBookSheet.');
  return p;
}
function bookRequire_() {
  const p = bookProblems_();
  if (p.length) throw new Error('بطاقة الكتاب غير مكتملة:\n- ' + p.join('\n- '));
}

/* يعرض رقم حساب كل من راسل البوت (قبل تشغيل askSetWebhook) */
function myId() {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('ASK_TOKEN');
  if (!token) throw new Error('ضع رمز البوت في خاصية ASK_TOKEN أولًا.');
  const j = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/getUpdates', { muteHttpExceptions: true }).getContentText());
  if (!j.ok) throw new Error('Telegram: ' + j.description);
  const seen = {};
  j.result.forEach(u => { const f = u.message && u.message.from; if (f) seen[f.id] = f.first_name || ''; });
  const ids = Object.keys(seen);
  console.log(ids.length ? ids.map(i => seen[i] + ': ' + i).join('\n') : 'لا رسائل بعد. أرسل أي كلمة للبوت في تيليجرام ثم أعد التشغيل.');
}

/* ينشئ جدول الكتاب بأوراقه الثلاث، ويحفظ رقمه في خصائص المشروع */
function newBookSheet() {
  if (!IS_TEMPLATE) throw new Error('هذه الدالة لقالب الكتب الجديدة فقط.');
  if (SHEET_ID) throw new Error('للكتاب جدول من قبل: https://docs.google.com/spreadsheets/d/' + SHEET_ID);
  const ss = SpreadsheetApp.create('فوائد ' + BOOK_SHORT);
  const head = ['الرقم', 'نص الفائدة', 'رقم الرسالة (يكتبه البوت)', 'فهرس الباب (يكتبه البوت)', 'الكتاب'];
  const main = ss.getSheets()[0];
  main.setName('الفوائد');
  main.appendRow(head);
  main.setFrozenRows(1);
  main.setRightToLeft(true);
  // المثال في ورقة مستقلة حتى لا يُنشر في القناة خطأً
  const ex = ss.insertSheet('مثال');
  ex.appendRow(head);
  ex.appendRow([1, FIQH
    ? ['📚 اسم الباب', '✦ عنوان المسألة', '', '🔹 القول الأول: نص القول ومن قال به.', 'الدليل:', '- نص الدليل (١)', '',
       '🔹 القول الثاني: نص القول ومن قال به.', 'الدليل:', '- نص الدليل', '', '⚖️ الترجيح: القول الأول', 'سببه: سبب الترجيح.', '',
       '📖 ' + BOOK_SHORT + ' ١/٢٥', 'ــــــــــ', '(١) تخريج الدليل.'].join('\n')
    : ['📚 اسم الباب', '✦ عنوان الفائدة', '', 'نص الفائدة كما في الكتاب (١)', '', '📖 ' + BOOK_SHORT + ' ١/٢٥', 'ــــــــــ', '(١) التخريج.'].join('\n'),
    '', '', DEFAULT_KITAB]);
  ex.setRightToLeft(true);
  const site = ss.insertSheet('site');
  site.getRange('B1:C5').setValues([['', ''], ['تشغيل', 'النشر اليومي'], ['تشغيل', 'مسائل المواسم'], ['إيقاف', 'البودكاست اليومي'], ['إيقاف', 'أحكام الطقس']]);
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  console.log('✅ أُنشئ الجدول: ' + ss.getUrl());
}

/* يفحص البطاقة والرموز والجدول قبل التشغيل، ولا ينشر شيئًا */
function checkBook() {
  const bad = bookProblems_(), ok = [];
  const props = PropertiesService.getScriptProperties();
  const api = (key, method) => JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + props.getProperty(key) + '/' + method, { muteHttpExceptions: true }).getContentText());
  ['BOT_TOKEN', 'ASK_TOKEN'].forEach(key => {
    if (!props.getProperty(key)) return bad.push('خاصية ' + key + ' ناقصة.');
    const me = api(key, 'getMe');
    if (!me.ok) return bad.push('رمز ' + key + ' غير صحيح: ' + me.description);
    ok.push(key + ': @' + me.result.username);
    if (key === 'ASK_TOKEN' && BM_BOT && me.result.username.toLowerCase() !== BM_BOT.toLowerCase()) bad.push('معرّف البوت في البطاقة @' + BM_BOT + ' والرمز للبوت @' + me.result.username + '.');
    if (key === 'BOT_TOKEN' && CHANNEL) {
      const cm = api(key, 'getChatMember?chat_id=' + encodeURIComponent(CHANNEL) + '&user_id=' + me.result.id);
      if (cm.ok && cm.result.status === 'administrator' && cm.result.can_post_messages) ok.push('البوت مشرف في ' + CHANNEL);
      else bad.push('اجعل البوت @' + me.result.username + ' مشرفًا في ' + CHANNEL + ' مع صلاحية النشر.');
    }
  });
  if (!props.getProperty('WEBAPP_URL')) bad.push('خاصية WEBAPP_URL ناقصة (رابط تطبيق الويب بعد النشر).');
  if (!props.getProperty('GEMINI_KEY')) ok.push('تنبيه: لا يوجد GEMINI_KEY، فالإجابة الذكية والصوت لا يعملان.');
  if (SHEET_ID) {
    const sh = sheet_(), last = sh.getLastRow();
    const rows = last ? sh.getRange(1, 1, last, 5).getValues() : [];
    let n = 0;
    const wrong = [];
    for (let r = FIRST_ROW; r <= last; r++) {
      const v = rows[r - 1], text = String(v[1] || '').trim();
      if (String(v[2]).trim() === 'مستبعد' || (!text && !String(v[0]).trim())) continue;
      n++;
      const L = text.split('\n'), e = [];
      if (!text) e.push('النص فارغ');
      else {
        if (!String(v[0]).trim()) e.push('عمود الرقم فارغ فلن تُنشر');
        if (!/^📚\s*\S/.test(L[0])) e.push('السطر الأول ليس «📚 اسم الباب»');
        if (!L.some(l => /^\s*✦\s*\S/.test(l))) e.push('لا يوجد عنوان يبدأ بـ ✦');
        if (text.length > 3800) e.push('النص أطول من حد تيليجرام (' + text.length + ' من ٣٨٠٠ حرف)');
      }
      if (e.length) wrong.push('صف ' + r + ': ' + e.join('، '));
    }
    if (!n) bad.push('لا توجد فوائد في الورقة الأولى من الجدول.');
    else ok.push('فوائد الجدول: ' + n);
    wrong.slice(0, 20).forEach(w => bad.push(w));
    if (wrong.length > 20) bad.push('و' + (wrong.length - 20) + ' صفوف أخرى فيها أخطاء.');
  }
  const out = ok.map(x => '✅ ' + x).concat(bad.map(x => '❌ ' + x)).join('\n') + (bad.length ? '\n\nأصلح ما سبق ثم أعد الفحص.' : '\n\nكل شيء جاهز 🌿');
  console.log(out);
  return out;
}

/* صفحة عامة بسيطة للكتاب، تُعرض إن كانت خانة A1 في ورقة site فارغة */
function bookPage_() {
  return '<!DOCTYPE html><html dir="rtl" lang="ar"><head><meta charset="utf-8"><style>' +
    'body{font-family:Amiri,"Noto Naskh Arabic",serif;background:#fbf7ec;color:#1f2a24;margin:0;line-height:1.9}' +
    'header{background:#0f3d2e;color:#fff;text-align:center;padding:24px 16px}h1{margin:0;font-size:26px}header p{margin:4px 0;color:#e8c766}' +
    'main{max-width:760px;margin:auto;padding:16px}input{width:100%;box-sizing:border-box;padding:12px;font:inherit;border:1px solid #14573f;border-radius:8px}' +
    'details{background:#fff;border-radius:8px;margin:10px 0;padding:10px 14px}summary{cursor:pointer;font-weight:bold;color:#14573f}small{color:#5b6b62}pre{white-space:pre-wrap;font:inherit;margin:8px 0}a{color:#cfe3d8}' +
    '</style></head><body><header><h1>' + esc_(BOOK_NAME) + '</h1><p>' + esc_(CARD_AUTHOR) + '</p><a target="_blank" href="https://t.me/' + esc_(BM_BOT) + '">' + esc_(BOT_TITLE) + '</a></header>' +
    '<main><input id="q" aria-label="ابحث" placeholder="ابحث في الكتاب"><p id="n" role="status">جارٍ التحميل…</p><div id="l"></div></main><script>' +
    'var D=[],q=document.getElementById("q"),n=document.getElementById("n"),l=document.getElementById("l");' +
    'function norm(s){return s.replace(/[\\u064B-\\u065F\\u0670\\u0640]/g,"").replace(/[إأآ]/g,"ا").replace(/ى/g,"ي").replace(/ة/g,"ه")}' +
    'function el(t,x,p){var e=document.createElement(t);e.textContent=x;p.appendChild(e);return e}' +
    'function show(){var k=norm(q.value.trim()),r=D.filter(function(d){return d.k.indexOf(k)!==-1});l.textContent="";' +
    'n.textContent="عدد النتائج: "+r.length+(r.length>50?" (يُعرض أول 50، فاكتب كلمة أدق)":"");' +
    'r.slice(0,50).forEach(function(d){var b=document.createElement("details");el("summary",d.v[2],b);el("small",d.v[0]+" — "+d.v[1],b);el("pre",d.v[3],b);l.appendChild(b)})}' +
    'q.oninput=show;google.script.run.withSuccessHandler(function(v){D=v.map(function(x){return{v:x,k:norm(x.join(" "))}});show()})' +
    '.withFailureHandler(function(){n.textContent="تعذّر تحميل الكتاب، حدّث الصفحة."}).siteData();' +
    '</script></body></html>';
}
