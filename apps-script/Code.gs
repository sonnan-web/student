/**
 * خادم صفحة انضمام الطلاب — مربوط بجدول «انضمام الطلاب للبرامج».
 *
 * مصادر البيانات:
 *  - الطلاب: يُقرؤون من ملف ردود نموذج التسجيل (رابطه في تبويب «الإعدادات»)،
 *    ومن تبويب «طلاب إضافيون» لمن ليس في النموذج.
 *  - البرامج والبطاقات والفترات: من تبويباتها في هذا الجدول.
 *  - ما يفعله الطالب يُكتب في «الاختيارات»، ومنه يُبنى «متابعة الطلاب» و«الملخص».
 *
 * بعد لصق الكود: Deploy ← Manage deployments ← ✏️ ← New version ← Deploy.
 * ثم أعد تحميل الجدول ليظهر قائمة «المتابعة» أعلى الجدول.
 */

const SH = {
  settings: 'الإعدادات', extra: 'طلاب إضافيون', programs: 'البرامج', cards: 'البطاقات',
  slots: 'الفترات', choices: 'الاختيارات', tracking: 'متابعة الطلاب', summary: 'الملخص', bySlot: 'المسجلون في الفترات', examManual: 'اعتماد يدوي للاختبار'
};
const COL = {
  email: 'البريد الإلكتروني', name: 'الاسم', phone: 'الجوال', program: 'البرنامج',
  groupLink: 'رابط جروب البرنامج', intro: 'رسالة الترحيب', finalNote: 'رسالة الختام', guide: 'رابط الدليل', active: 'مفعّل',
  order: 'الترتيب', title: 'العنوان', body: 'الشرح', question: 'السؤال', correct: 'رقم الإجابة الصحيحة',
  slot: 'الفترة', capacity: 'السعة', slotLink: 'رابط جروب التسميع', slotActive: 'مفعّلة',
  needExam: 'يشترط اختبار القرآن', firstSeen: 'أول دخول', completedAt: 'تاريخ الإكمال', lastSeen: 'آخر نشاط', groupPhone: 'رقم القروب', lastCard: 'آخر بطاقة', totalCards: 'عدد البطاقات'
};
/** ذاكرة قراءة لكل طلب: كل تبويب يُقرأ مرة واحدة فقط ضمن الطلب الواحد. */
let MEMO = {};
/** مدة بقاء البيانات في الذاكرة المؤقتة (ثوانٍ). يُجدَّد كل 5 دقائق بـ warmCache. */
const TTL = 600;
const STATIC_TABLES = ['البرامج', 'البطاقات', 'الفترات', 'اعتماد يدوي للاختبار'];
const CHOICE_HEADERS = [COL.email, COL.program, COL.slot, COL.firstSeen, COL.completedAt, COL.lastSeen, COL.lastCard, COL.totalCards, COL.groupPhone];

// ===== نقطة الدخول للصفحة =====
function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  MEMO = {};
  try {
    if (p.action === 'lookup') out = { data: lookup(p.email) };
    else if (p.action === 'program') out = { data: program(p.email, p.program) };
    else if (p.action === 'seen') out = { data: seen(p.email, p.program) };
    else if (p.action === 'progress') out = { data: progress(p.email, p.program, p.step, p.total) };
    else if (p.action === 'complete') out = { data: complete(p.email, p.program, p.slot, p.phone) };
    else out = { error: 'bad_action' };
  } catch (err) {
    out = { error: String(err && err.message || err) };
    logError(p, out.error);
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** يسجّل الخطأ في تبويب «سجل الأخطاء» ليسهل تشخيصه. */
function logError(p, message) {
  try {
    const ss = book();
    const sh = ss.getSheetByName('سجل الأخطاء') || ss.insertSheet('سجل الأخطاء');
    if (sh.getLastRow() === 0) sh.appendRow(['الوقت', 'العملية', 'الإيميل', 'الخطأ']);
    if (/^(not_enrolled|slot_full|slot_required|exam_)/.test(message)) return; // أخطاء متوقعة
    sh.appendRow([new Date(), p.action || '', p.email || '', message]);
  } catch (e) { /* لا نكسر الرد بسبب السجل */ }
}

// ===== قائمة في الجدول =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu('المتابعة')
    .addItem('تحديث متابعة الطلاب والملخص الآن', 'refreshTracking')
    .addItem('تفعيل التحديث التلقائي', 'installAutoRefresh')
    .addItem('تفريغ الذاكرة المؤقتة وتحديثها الآن', 'clearCaches')
    .addToUi();
}
function installAutoRefresh() {
  ScriptApp.getProjectTriggers().filter(t => ['refreshTracking', 'warmCache'].indexOf(t.getHandlerFunction()) >= 0).forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshTracking').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('warmCache').timeBased().everyMinutes(5).create();
  refreshTracking();
  SpreadsheetApp.getActive().toast('تم: تُحدَّث المتابعة كل 10 دقائق، وتُجهَّز بيانات الصفحة كل 5 دقائق لتبقى سريعة.');
}
/** يجهّز بيانات الصفحة (الطلاب، الاختبار، الإعدادات، البرامج والبطاقات والفترات) في الذاكرة المؤقتة، فلا يقرؤها الطالب من الجدول. */
function warmCache() {
  const cache = CacheService.getScriptCache();
  cache.removeAll(['students', 'exam', 'settings'].concat(STATIC_TABLES.map(n => 't:' + n)));
  MEMO = {};
  allSettings();
  STATIC_TABLES.forEach(n => { try { table(n); } catch (e) { /* تبويب غير موجود */ } });
  allStudents();
  if (setting('رابط ملف اختبار القرآن')) readExam();
}
function clearCaches() {
  warmCache();
  SpreadsheetApp.getActive().toast('تم تفريغ الذاكرة المؤقتة وتحديثها. تظهر تعديلاتك للطلاب الآن.');
}

// ===== أدوات =====
const norm = s => String(s == null ? '' : s).trim();
/** يوحّد الإيميل: يحذف علامات الاتجاه الخفية (تأتي من النسخ على الجوال)، والمسافات، ونقطة أو فاصلة في آخره، ويحوّل الأرقام العربية. */
const INVISIBLE = /[\u200B-\u200F\u202A-\u202E\u2060-\u2069\uFEFF\u00A0]/g;
const normEmail = s => norm(String(s == null ? '' : s).replace(INVISIBLE, '')).toLowerCase()
  .replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/\s+/g, '').replace(/[.,،;؛:]+$/, '');
const validEmail = e => /^[a-z0-9._%+\-]+@[a-z0-9\-]+(\.[a-z0-9\-]+)*\.[a-z]{2,}$/.test(e);
const isOn = v => { const t = norm(v); return t === '' || t === 'نعم' || t === 'TRUE' || v === true; };
const splitPrograms = s => norm(s).split(/[،,]/).map(norm).filter(String);

function book() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet(name) {
  const s = book().getSheetByName(name);
  if (!s) throw new Error('missing_sheet:' + name);
  return s;
}
function table(name) {
  if (MEMO['t:' + name]) return MEMO['t:' + name];
  const isStatic = STATIC_TABLES.indexOf(name) >= 0;
  const cache = CacheService.getScriptCache();
  let out = null;
  const make = (sh, head, rows) => ({ sheet: sh, head, col: h => head.indexOf(h) + 1, rows });
  if (isStatic) {
    const hit = cache.get('t:' + name);
    if (hit) { const d = JSON.parse(hit); out = make(null, d.head, d.rows); }
  }
  if (!out) {
    const sh = sheet(name);
    const values = sh.getDataRange().getValues();
    const head = (values.shift() || []).map(norm);
    const rows = values.map((r, i) => { const o = { _row: i + 2 }; head.forEach((h, k) => { if (h) o[h] = r[k]; }); return o; });
    out = make(sh, head, rows);
    if (isStatic) { try { cache.put('t:' + name, JSON.stringify({ head, rows }), TTL); } catch (e) { /* أكبر من حد التخزين */ } }
  }
  MEMO['t:' + name] = out;
  return out;
}
/** تبويب الاختيارات مع التأكد من وجود كل أعمدته. */
function choicesTable() {
  const s = sheet(SH.choices);
  const head = s.getRange(1, 1, 1, Math.max(1, s.getLastColumn())).getValues()[0].map(norm);
  const missing = CHOICE_HEADERS.filter(h => head.indexOf(h) < 0);
  if (missing.length) s.getRange(1, head.filter(String).length + 1, 1, missing.length).setValues([missing]);
  return table(SH.choices);
}
function allSettings() {
  if (MEMO.settings) return MEMO.settings;
  const cache = CacheService.getScriptCache();
  const hit = cache.get('settings');
  if (hit) return (MEMO.settings = JSON.parse(hit));
  const m = {};
  const sh = book().getSheetByName(SH.settings);
  if (sh) sh.getDataRange().getValues().forEach(r => { const k = norm(r[0]); if (k && !(k in m)) m[k] = norm(r[1]); });
  try { cache.put('settings', JSON.stringify(m), TTL); } catch (e) { /* ignore */ }
  return (MEMO.settings = m);
}
function setting(key) { return allSettings()[key] || ''; }

/** يوحّد كتابة اسم البرنامج للمطابقة: يزيل التشكيل والترقيم و«عن بعد» ويوحّد الهمزات. */
function canon(s) {
  return norm(s)
    .replace(/[ً-ْـ]/g, '')
    .replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
    .replace(/عن\s*بعد/g, ' ')
    .replace(/[^ء-ي0-9a-zA-Z\s]/g, ' ')
    .replace(/\s+/g, ' ').trim();
}
function activePrograms() {
  return table(SH.programs).rows
    .filter(r => norm(r[COL.program]) && isOn(r[COL.active]))
    .map(r => { r._canon = canon(r[COL.program]); return r; });
}
/** تطابق تام بعد التوحيد، وإلا أطول اسم برنامج يرد داخل النص. */
function matchProgram(text, programs) {
  const c = canon(text);
  if (!c) return null;
  let best = null;
  programs.forEach(r => {
    const pc = r._canon;
    if (!pc) return;
    if (pc === c) best = { r, len: 1e9 };
    else if (c.indexOf(pc) >= 0 && (!best || pc.length > best.len)) best = { r, len: pc.length };
  });
  return best ? best.r : null;
}

// ===== قراءة الطلاب =====
/** يقرأ ملف ردود النموذج: البرنامج من العمود الذي عنوانه فيه «البرنامج»،
 *  والإيميل والاسم والجوال من أول خانة غير فارغة في الأعمدة التي عناوينها فيها «البريد» و«الاسم» و«الواتس/الجوال». */
function readSource(full) {
  const url = setting('رابط ملف التسجيل');
  if (!url) return [];
  const id = (url.match(/\/d\/([a-zA-Z0-9_-]+)/) || [null, url])[1];
  const ss = SpreadsheetApp.openById(id);
  const tab = setting('اسم ورقة الردود');
  const sh = tab ? ss.getSheetByName(tab) : ss.getSheets()[0];
  const values = sh.getDataRange().getValues();
  const head = values.shift().map(norm);
  const idx = test => head.map((h, i) => (test(h) ? i : -1)).filter(i => i >= 0);
  const progCol = idx(h => h.indexOf('البرنامج') >= 0)[0];
  const emailCols = idx(h => h.indexOf('البريد') >= 0 || /e-?mail/i.test(h));
  const nameCols = idx(h => h.indexOf('الاسم') >= 0);
  const phoneCols = idx(h => h.indexOf('الواتس') >= 0 || h.indexOf('الجوال') >= 0);
  const first = (r, cols) => { for (const c of cols) { const v = r[c]; if (norm(v)) return v instanceof Date ? v : norm(v); } return ''; };
  // باقي أسئلة النموذج: كل عنوان مرة واحدة، بأول قيمة غير فارغة
  const used = [progCol].concat(emailCols, nameCols, phoneCols);
  const extraHeads = [];
  head.forEach((h, i) => { if (h && i > 0 && used.indexOf(i) < 0 && extraHeads.indexOf(h) < 0) extraHeads.push(h); });
  return values.map(r => {
    const o = { email: normEmail(first(r, emailCols)), name: norm(first(r, nameCols)), phone: norm(first(r, phoneCols)),
                program: progCol == null ? '' : norm(r[progCol]) };
    if (full) { o.registered = r[0]; o.extra = {}; extraHeads.forEach(h => { o.extra[h] = first(r, idx(x => x === h)); }); }
    return o;
  }).filter(s => s.email);
}
function readExtra(full) {
  const s = book().getSheetByName(SH.extra);
  if (!s) return [];
  return table(SH.extra).rows.map(r => ({
    email: normEmail(r[COL.email]), name: norm(r[COL.name]), phone: norm(r[COL.phone]), program: norm(r[COL.program]),
    registered: '', extra: full ? {} : undefined
  })).filter(s => s.email);
}
/** كل الطلاب (من النموذج + الإضافيين)، من الذاكرة المؤقتة (تُجدَّد كل 5 دقائق). */
function allStudents() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('students');
  if (hit) return JSON.parse(hit);
  const list = readSource().concat(readExtra());
  try { cache.put('students', JSON.stringify(list), TTL); } catch (e) { /* أكبر من حد التخزين */ }
  return list;
}

function enrollmentFrom(list, email) {
  const e = normEmail(email);
  if (!e) return { name: '', programs: [] };
  const programs = activePrograms();
  let name = '', phone = '';
  const found = [];
  list.forEach(s => {
    if (s.email !== e) return;
    if (!name && s.name) name = s.name;
    if (!phone && s.phone) phone = s.phone;
    splitPrograms(s.program).forEach(t => {
      const m = matchProgram(t, programs);
      if (m && found.indexOf(m) < 0) found.push(m);
    });
  });
  return { email: e, name, phone, programs: found };
}

/** بحث عن الطالب. إن لم يُوجد، فربما سجّل للتو ولم تصل بياناته الذاكرة المؤقتة: نعيد قراءة ملف التسجيل مرة واحدة (بحدّ أقصى مرة كل 20 ثانية للجميع). */
function enrollment(email) {
  let en = enrollmentFrom(allStudents(), email);
  if (!en.programs.length && normEmail(email)) {
    const cache = CacheService.getScriptCache();
    if (!cache.get('recheck')) {
      cache.put('recheck', '1', 20);
      cache.remove('students');
      en = enrollmentFrom(allStudents(), email);
    }
  }
  return en;
}

// ===== اختبار القرآن (شرط القبول) =====
const EXAM_MSG = {
  fail: 'لم تجتز اختبار حفظ القرآن الكريم المطلوب للالتحاق بهذا البرنامج. نشكر لك سعيك، ويمكنك التواصل مع الإدارة للاستفسار.',
  pending: 'لم يُجرَ لك اختبار حفظ القرآن الكريم بعد، واجتيازه شرط للدخول في البرنامج. تواصل مع الإدارة الآن لتحديد موعد الاختبار في أسرع وقت.',
  incomplete: 'لم يكتمل اختبارك، واجتياز الاختبار شرط للدخول في البرنامج. تواصل مع الإدارة لتحديد موعد جديد في أسرع وقت.',
  review: 'تعذّر ربط نتيجة اختبارك باسمك تلقائيًا. تواصل مع الإدارة لتأكيدها.'
};
const WA_DEFAULT = {
  pending: 'السلام عليكم ورحمة الله وبركاته، أهلًا بكم.\nأنا الطالب {الاسم}، مشترك في برنامج {البرنامج}، وأرغب بتحديد موعد لاختبار حفظ القرآن الكريم، فآمل إفادتي بالموعد المناسب في أسرع وقت.\nجزاكم الله خيرًا.',
  review: 'السلام عليكم ورحمة الله وبركاته.\nأنا الطالب {الاسم}، مشترك في برنامج {البرنامج}، وقد أجريت اختبار القرآن الكريم ولم تظهر لي نتيجتي، فآمل التأكد منها.\nجزاكم الله خيرًا.',
  fail: 'السلام عليكم ورحمة الله وبركاته.\nأنا الطالب {الاسم}، مشترك في برنامج {البرنامج}، وأرغب بالاستفسار عن نتيجة اختبار القرآن الكريم.\nجزاكم الله خيرًا.'
};
/** مفتاح مقارنة الأسماء: يوحّد الهمزات والتاء المربوطة والياء ويحذف المسافات (فيتطابق «عبد الله» و«عبدالله»). */
function nkey(s) {
  return norm(s).replace(/[\u064B-\u0652\u0640]/g, '').replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
    .replace(/[^\u0621-\u064A0-9a-zA-Z]/g, '').toLowerCase();
}
/** يحوّل الدرجة المكتوبة إلى رقم: «50» و«.45» و«6.5» و«٤٥» و«45/50»؛ وما سوى ذلك (نص) يرجع null. */
function toScore(v) {
  if (typeof v === 'number') return v;
  const t = norm(v).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d));
  const m = t.match(/^\.?\s*(\d+(?:\.\d+)?)\s*(?:\/\s*\d+)?$/);
  return m ? Number(m[1]) : null;
}
/** نتائج الاختبار من ملف الرصد: لكل اسم آخر درجة رقمية صحيحة. تُقرأ آخر خانة عنوانها «اسم الطالب المسجل فيه». */
function readExam() {
  const url = setting('رابط ملف اختبار القرآن');
  if (!url) return { results: {}, pass: 30, max: 50, on: false };
  const pass = Number(setting('درجة الاجتياز')) || 30, max = Number(setting('الدرجة الكاملة')) || 50;
  const cache = CacheService.getScriptCache();
  const hit = cache.get('exam');
  if (hit) return JSON.parse(hit);
  const id = (url.match(/\/d\/([a-zA-Z0-9_-]+)/) || [null, url])[1];
  const ss = SpreadsheetApp.openById(id);
  const tab = setting('اسم ورقة الاختبار');
  const sh = tab ? ss.getSheetByName(tab) : ss.getSheets()[0];
  const values = sh.getDataRange().getValues();
  const head = values.shift().map(norm);
  const last = re => { let k = -1; head.forEach((h, i) => { if (re.test(h)) k = i; }); return k; };
  const nameCol = last(/اسم الطالب المسجل فيه/), scoreCol = last(/الدر[جح]/), noteCol = last(/ملاحظات/), testerCol = last(/المختبر/);
  const results = {};
  if (nameCol >= 0 && scoreCol >= 0) {
    values.forEach(r => {
      const name = norm(r[nameCol]); if (!name) return;
      const k = nkey(name), sc = toScore(r[scoreCol]);
      const cur = results[k] || { name, score: null, status: 'incomplete', tester: '', note: '', at: '' };
      if (sc !== null) { cur.score = sc; cur.status = sc >= pass ? 'pass' : 'fail'; }
      else if (cur.score === null) cur.note = norm(r[scoreCol]);
      cur.tester = norm(r[testerCol]) || cur.tester;
      if (noteCol >= 0 && norm(r[noteCol])) cur.note = norm(r[noteCol]);
      cur.at = r[0] instanceof Date ? r[0].getTime() : String(r[0] || '');
      cur.name = name;
      results[k] = cur;
    });
  }
  const out = { results, pass, max, on: true };
  try { cache.put('exam', JSON.stringify(out), TTL); } catch (e) { /* أكبر من حد التخزين */ }
  return out;
}
function readManual() {
  const s = book().getSheetByName(SH.examManual);
  if (!s) return {};
  const m = {};
  table(SH.examManual).rows.forEach(r => { const e = normEmail(r[COL.email]); const d = norm(r['القرار']); if (e && d) m[e] = d; });
  return m;
}
/** سياق الاختبار يُبنى مرة واحدة: النتائج، الاعتماد اليدوي، والأسماء المكررة بإيميلات مختلفة. */
function examContext() {
  const dup = {};
  allStudents().forEach(s => { const k = nkey(s.name); if (!k) return; (dup[k] = dup[k] || {})[s.email] = 1; });
  let exam;
  try { exam = readExam(); } catch (e) { logError({ action: 'readExam' }, String(e && e.message || e)); exam = { results: {}, pass: 30, max: 50, on: false, failed: true }; }
  return { exam, manual: readManual(), dup, msg: {
    fail: setting('رسالة الراسب') || EXAM_MSG.fail, pending: setting('رسالة لم يُختبر') || EXAM_MSG.pending,
    incomplete: setting('رسالة اختبار غير مكتمل') || EXAM_MSG.incomplete, review: setting('رسالة تعذر المطابقة') || EXAM_MSG.review } };
}
/** رابط التواصل مع الإدارة (واتساب) ونص الرسالة الجاهزة. */
function contactFor(code, name, prog) {
  const phone = (setting('رقم واتساب الاختبارات') || '966559984174').replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/\D/g, '');
  const tpl = (code === 'pending' || code === 'incomplete') ? (setting('نص رسالة واتساب (موعد الاختبار)') || WA_DEFAULT.pending) : (WA_DEFAULT[code] || WA_DEFAULT.fail);
  return { whatsapp: phone, wa_text: tpl.replace(/\{الاسم\}/g, name || '').replace(/\{البرنامج\}/g, prog) };
}
const needsExam = p => norm(p[COL.needExam]) === 'نعم';
/** حالة اختبار القرآن لطالب: {ok, code: pass|fail|pending|incomplete|review, score, tester, note, message}. */
function gateFor(ctx, email, name) {
  const man = ctx.manual[email];
  const k = nkey(name), r = ctx.exam.results[k];
  const base = { score: r ? r.score : null, tester: r ? r.tester : '', note: r ? r.note : '' };
  const mx = ctx.exam.max || 50;
  const pct = x => Math.round(x / mx * 1000) / 10;
  base.percent = base.score !== null && base.score !== undefined ? pct(base.score) : null;
  base.required = pct(ctx.exam.pass);
  const done = (code, ok) => Object.assign({ ok, code, message: ok ? '' : ctx.msg[code] }, base);
  if (/^(ناجح|نجح|pass)/i.test(man || '')) return done('pass', true);
  if (/^(راسب|رسب|fail)/i.test(man || '')) return done('fail', false);
  if (ctx.exam.failed) return done('review', false);
  if (!k) return done('review', false);
  if (Object.keys(ctx.dup[k] || {}).length > 1) return done('review', false);
  if (!r) return done('pending', false);
  if (r.status === 'pass') return done('pass', true);
  if (r.status === 'fail') return done('fail', false);
  return done('incomplete', false);
}

// ===== سجل الاختيارات =====
function findChoice(t, email, prog) {
  return t.rows.find(r => normEmail(r[COL.email]) === email && norm(r[COL.program]) === prog);
}
function ensureChoice(t, email, prog) {
  let c = findChoice(t, email, prog);
  if (c) return c;
  const row = new Array(t.head.length).fill('');
  const now = new Date();
  row[t.col(COL.email) - 1] = email; row[t.col(COL.program) - 1] = prog;
  row[t.col(COL.firstSeen) - 1] = now; row[t.col(COL.lastSeen) - 1] = now;
  t.sheet.appendRow(row);
  c = { _row: t.sheet.getLastRow() };
  c[COL.email] = email; c[COL.program] = prog; c[COL.firstSeen] = now;
  t.rows.push(c);
  return c;
}
function withLock(fn) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ===== 1) البحث بالإيميل =====
function lookup(email) {
  const en = enrollment(email);
  if (!en.programs.length) return [];
  const ctx = en.programs.some(needsExam) ? examContext() : null;
  const t = choicesTable();   // قراءة فقط: لا كتابة هنا حتى يكون الدخول سريعًا (التسجيل يتم بنداء «seen» لاحقًا)
  return en.programs.map(p => {
    const prog = norm(p[COL.program]);
    const item = { program_id: prog, program_name: prog, student_name: en.name, completed: false, gate: null };
    let g = null;
    if (needsExam(p)) {
      g = gateFor(ctx, en.email, en.name);
      if (!g.ok) { item.gate = Object.assign({ code: g.code, message: g.message, percent: g.percent, required: g.required }, contactFor(g.code, en.name, prog)); return item; }
      if (g.percent !== null) item.exam_percent = g.percent;
    }
    const c = findChoice(t, en.email, prog);
    item.completed = !!(c && c[COL.completedAt]);
    if (en.programs.length === 1) item.program_data = buildProgram(en, p, g, t);   // نداء واحد بدل اثنين
    return item;
  });
}
/** يسجّل أن الطالب دخل برنامجه (كتابة في الجدول، تُنفَّذ في الخلفية من الصفحة). */
function seen(email, prog) {
  const en = enrollment(email);
  prog = norm(prog);
  const p = en.programs.find(x => norm(x[COL.program]) === prog);
  if (!p) throw new Error('not_enrolled');
  requireExam(en, p);
  return withLock(() => {
    const t = choicesTable();
    const c = ensureChoice(t, en.email, prog);
    t.sheet.getRange(c._row, t.col(COL.lastSeen)).setValue(new Date());
    return true;
  });
}
/** يرفض أي عملية على برنامج يشترط اختبارًا لم يجتزه الطالب (حماية من جهة الخادم). */
function requireExam(en, p) {
  if (!needsExam(p)) return null;
  const g = gateFor(examContext(), en.email, en.name);
  if (!g.ok) throw new Error('exam_' + g.code);
  return g;
}

// ===== 2) محتوى البرنامج =====
function slotsOf(prog, choices, email) {
  return table(SH.slots).rows
    .filter(s => norm(s[COL.program]) === prog && norm(s[COL.slot]) && isOn(s[COL.slotActive]))
    .sort((a, b) => (Number(a[COL.order]) || 0) - (Number(b[COL.order]) || 0))
    .map(s => {
      const label = norm(s[COL.slot]);
      const cap = norm(s[COL.capacity]) === '' ? null : Number(s[COL.capacity]);
      const taken = choices.rows.filter(r => norm(r[COL.program]) === prog && norm(r[COL.slot]) === label
        && r[COL.completedAt] && normEmail(r[COL.email]) !== email).length;
      return { id: label, label, full: cap !== null && taken >= cap, link: norm(s[COL.slotLink]) };
    });
}

function program(email, prog) {
  const en = enrollment(email);
  prog = norm(prog);
  const p = en.programs.find(x => norm(x[COL.program]) === prog);
  if (!p) throw new Error('not_enrolled');
  const gate = requireExam(en, p);
  return buildProgram(en, p, gate, choicesTable());
}
function buildProgram(en, p, gate, choices) {
  const prog = norm(p[COL.program]);
  const c = findChoice(choices, en.email, prog) || {};
  const cards = table(SH.cards).rows
    .filter(r => norm(r[COL.program]) === prog && norm(r[COL.title]))
    .sort((a, b) => (Number(a[COL.order]) || 0) - (Number(b[COL.order]) || 0))
    .map(r => {
      const options = [1, 2, 3, 4, 5, 6].map(k => norm(r['خيار ' + k])).filter(String);
      const q = norm(r[COL.question]);
      const ci = Number(r[COL.correct]);
      return { id: r._row, title: norm(r[COL.title]), body: norm(r[COL.body]), question: q || null, options,
               correct_index: q && ci >= 1 && ci <= options.length ? ci - 1 : null };
    });
  const slots = slotsOf(prog, choices, en.email).map(s => ({ id: s.id, label: s.label, full: s.full }));
  const chosen = norm(c[COL.slot]);
  return {
    program: { id: prog, name: prog, intro: norm(p[COL.intro]) },
    student_name: en.name,
    exam_percent: gate && gate.percent !== null ? gate.percent : null,
    slot_notice: setting('تنبيه الفترات'),
    phone: en.phone || '',
    completed: !!c[COL.completedAt],
    chosen_slot: chosen && slots.some(s => s.id === chosen) ? { id: chosen, label: chosen } : null,
    cards, slots
  };
}

// ===== 3) تسجيل التقدم في البطاقات =====
function progress(email, prog, step, total) {
  const en = enrollment(email);
  prog = norm(prog);
  const pp = en.programs.find(x => norm(x[COL.program]) === prog);
  if (!pp) throw new Error('not_enrolled');
  requireExam(en, pp);
  step = Number(step) || 0; total = Number(total) || 0;
  return withLock(() => {
    const t = choicesTable();
    const c = ensureChoice(t, en.email, prog);
    const prev = Number(c[COL.lastCard]) || 0;
    if (step > prev) t.sheet.getRange(c._row, t.col(COL.lastCard)).setValue(step);
    if (total) t.sheet.getRange(c._row, t.col(COL.totalCards)).setValue(total);
    t.sheet.getRange(c._row, t.col(COL.lastSeen)).setValue(new Date());
    return true;
  });
}

// ===== 4) الإكمال وإرجاع الروابط =====
function complete(email, prog, slotId, phone) {
  const en = enrollment(email);
  prog = norm(prog); slotId = norm(slotId);
  const p = en.programs.find(x => norm(x[COL.program]) === prog);
  if (!p) throw new Error('not_enrolled');
  requireExam(en, p);
  return withLock(() => {
    const t = choicesTable();
    const slots = slotsOf(prog, t, en.email);
    let slot = null;
    if (slots.length) {
      slot = slots.find(s => s.id === slotId);
      if (!slot) throw new Error('slot_required');
      const c0 = findChoice(t, en.email, prog);
      const already = c0 && c0[COL.completedAt] && norm(c0[COL.slot]) === slot.id;
      if (slot.full && !already) throw new Error('slot_full');
    }
    const c = ensureChoice(t, en.email, prog);
    const now = new Date();
    t.sheet.getRange(c._row, t.col(COL.slot)).setValue(slot ? slot.label : '');
    t.sheet.getRange(c._row, t.col(COL.lastSeen)).setValue(now);
    if (!c[COL.completedAt]) t.sheet.getRange(c._row, t.col(COL.completedAt)).setValue(now);
    const ph = norm(phone).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[^\d+]/g, '');
    if (ph.replace(/\D/g, '').length >= 8) {
      const cell = t.sheet.getRange(c._row, t.col(COL.groupPhone));
      cell.setNumberFormat('@');   // نص: حتى لا يُفسَّر «+966…» كمعادلة
      cell.setValue(ph);
    }
    SpreadsheetApp.flush();
    return {
      program_name: prog, group_link: norm(p[COL.groupLink]), final_note: norm(p[COL.finalNote]), guide_link: norm(p[COL.guide]),
      slot_label: slot ? slot.label : null, slot_group_link: slot ? slot.link || null : null,
      slot_notice: setting('تنبيه الفترات')
    };
  });
}

// ===== 5) متابعة الطلاب والملخص =====
const STATUS = {
  none: 'لم يدخل', opened: 'دخل ولم يبدأ', reading: 'يقرأ البطاقات', slot: 'أنهى البطاقات ولم يختر الفترة',
  done: 'أكمل', unknown: 'برنامجه غير موجود في تبويب البرامج',
  badEmail: 'بريد غير صالح: لا يستطيع الدخول',
  examFail: 'لم يجتز اختبار القرآن', examWait: 'بانتظار اختبار القرآن', examReview: 'نتيجة الاختبار تحتاج مراجعة'
};
const STATUS_COLOR = {
  'لم يدخل': '#f3f3f3', 'دخل ولم يبدأ': '#fff4d6', 'يقرأ البطاقات': '#fde9c8',
  'أنهى البطاقات ولم يختر الفترة': '#fbd9b0', 'أكمل': '#d9f0e1', 'برنامجه غير موجود في تبويب البرامج': '#f8d7d3',
  'بريد غير صالح: لا يستطيع الدخول': '#f8d7d3', 'لم يجتز اختبار القرآن': '#f8d7d3', 'بانتظار اختبار القرآن': '#eee8f8', 'نتيجة الاختبار تحتاج مراجعة': '#f8d7d3'
};

function refreshTracking() {
  warmCache();   // بيانات طازجة تمامًا للمتابعة (وتجهّز ذاكرة الصفحة)
  const programs = activePrograms();
  const choices = choicesTable().rows;
  const byKey = {};
  choices.forEach(r => { byKey[normEmail(r[COL.email]) + '|' + norm(r[COL.program])] = r; });

  const students = readSource(true).concat(readExtra(true));
  const ctx = examContext();
  const EXAM_LABEL = { pass: 'اجتاز', fail: 'راسب', pending: 'بانتظار الاختبار', incomplete: 'اختبار غير مكتمل', review: 'اسم مكرر أو غير مطابق: راجع' };
  const nameOf = {};
  students.forEach(x => { if (x.name && !nameOf[x.email]) nameOf[x.email] = x.name; });
  const extraHeads = [];
  students.forEach(s => Object.keys(s.extra || {}).forEach(h => { if (extraHeads.indexOf(h) < 0) extraHeads.push(h); }));
  const rows = [];
  const seen = {};
  const times = {};
  students.forEach(s => {
    const texts = splitPrograms(s.program);
    (texts.length ? texts : ['']).forEach(t => {
      const m = matchProgram(t, programs);
      const prog = m ? norm(m[COL.program]) : t;
      const key = s.email + '|' + prog;
      times[key] = (times[key] || 0) + 1;
      if (seen[key]) return; seen[key] = true;
      const c = m ? byKey[key] : null;
      let status, prog_ = '', gate = null;
      if (m && needsExam(m)) gate = gateFor(ctx, s.email, nameOf[s.email] || s.name);
      if (!validEmail(s.email)) status = STATUS.badEmail;
      else if (!m) status = STATUS.unknown;
      else if (gate && !gate.ok && !(c && c[COL.completedAt])) status = gate.code === 'fail' ? STATUS.examFail : (gate.code === 'review' ? STATUS.examReview : STATUS.examWait);
      else if (!c) status = STATUS.none;
      else if (c[COL.completedAt]) status = STATUS.done;
      else {
        const last = Number(c[COL.lastCard]) || 0, total = Number(c[COL.totalCards]) || 0;
        status = !last ? STATUS.opened : (total && last >= total ? STATUS.slot : STATUS.reading);
        if (last) prog_ = last + ' / ' + (total || '?');
      }
      if (c && c[COL.completedAt]) prog_ = 'مكتمل';
      rows.push([s.name, s.email, s.phone, prog, status, prog_, c ? norm(c[COL.slot]) : '',
                 c ? c[COL.firstSeen] || '' : '', c ? c[COL.lastSeen] || '' : '', c ? c[COL.completedAt] || '' : '',
                 s.registered || '',
                 gate ? EXAM_LABEL[gate.code] : '', gate && gate.score !== null ? gate.score : '', gate ? gate.tester : '', gate ? gate.note : '', c ? norm(c[COL.groupPhone]) : ''].concat(extraHeads.map(h => (s.extra && s.extra[h]) || ''), [key]));
    });
  });
  const order = Object.values(STATUS);
  rows.forEach(r => { const k = r.pop(); r.push(times[k]); });
  rows.sort((a, b) => String(a[3]).localeCompare(String(b[3]), 'ar') || order.indexOf(a[4]) - order.indexOf(b[4]));

  // متابعة الطلاب
  const head = ['الاسم', 'البريد الإلكتروني', 'الجوال', 'البرنامج', 'الحالة', 'التقدم في البطاقات', 'الفترة', 'أول دخول', 'آخر نشاط', 'تاريخ الإكمال', 'تاريخ التسجيل في النموذج', 'اختبار القرآن', 'درجة الاختبار', 'المختبر', 'ملاحظات المختبر', 'رقم القروب'].concat(extraHeads, ['عدد مرات التسجيل']);
  writeTable(SH.tracking, head, rows, true, [3, 16]);

  // المسجلون في الفترات: من أكمل، مرتبون حسب البرنامج ثم ترتيب الفترة
  const slotOrder = table(SH.slots).rows.map(x => norm(x[COL.program]) + '|' + norm(x[COL.slot]));
  const inSlots = rows.filter(r => r[4] === STATUS.done)
    .sort((a, b) => String(a[3]).localeCompare(String(b[3]), 'ar') || slotOrder.indexOf(a[3] + '|' + a[6]) - slotOrder.indexOf(b[3] + '|' + b[6]))
    .map(r => [r[3], r[6], r[0], r[1], r[2], r[15], r[9], r[10], r[11], r[12]].concat(r.slice(16, 16 + extraHeads.length)));
  writeTable(SH.bySlot, ['البرنامج', 'الفترة', 'الاسم', 'البريد الإلكتروني', 'الجوال المسجّل', 'رقم القروب', 'تاريخ الإكمال', 'تاريخ التسجيل في النموذج', 'اختبار القرآن', 'درجة الاختبار'].concat(extraHeads), inSlots, false, [5, 6]);
  buildSummary(programs, rows, choices, { submissions: students.length, unique: Object.keys(times).length, emails: Object.keys(students.reduce((m, x) => (m[x.email] = 1, m), {})).length });
}

/** يكتب جدولًا كاملًا في تبويب (يُنشئه إن لم يوجد) مع تنسيق وفلتر. */
function writeTable(name, head, rows, colorStatus, textCols) {
  const tr = book().getSheetByName(name) || book().insertSheet(name);
  const oldFilter = tr.getFilter(); if (oldFilter) oldFilter.remove();
  tr.clear();
  tr.setRightToLeft(true);
  tr.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#e3f0ea');
  if (rows.length) {
    (textCols || []).forEach(c => tr.getRange(2, c, rows.length, 1).setNumberFormat('@'));
    tr.getRange(2, 1, rows.length, head.length).setValues(rows);
    if (colorStatus) {
      tr.getRange(2, 5, rows.length, 1).setBackgrounds(rows.map(r => [STATUS_COLOR[r[4]] || '#ffffff']));
      tr.getRange(2, 8, rows.length, 4).setNumberFormat('yyyy-mm-dd hh:mm');
    } else {
      tr.getRange(2, 7, rows.length, 2).setNumberFormat('yyyy-mm-dd hh:mm');
    }
  }
  tr.setFrozenRows(1);
  tr.getRange(1, 1, Math.max(rows.length + 1, 2), head.length).createFilter();
  tr.setColumnWidths(1, head.length, 160);
}

function buildSummary(programs, rows, choices, counts) {
  // الملخص
  const sm = book().getSheetByName(SH.summary) || book().insertSheet(SH.summary);
  sm.clear();
  sm.setRightToLeft(true);
  const out = [['البرنامج', 'المسجلون', 'لم يدخلوا', 'دخلوا ولم يكملوا', 'أكملوا', 'نسبة الإكمال']];
  programs.forEach(p => {
    const name = norm(p[COL.program]);
    const rs = rows.filter(r => r[3] === name);
    const none = rs.filter(r => r[4] === STATUS.none).length, done = rs.filter(r => r[4] === STATUS.done).length;
    out.push([name, rs.length, none, rs.length - none - done, done, rs.length ? done / rs.length : 0]);
  });
  const unknown = rows.filter(r => r[4] === STATUS.unknown);
  if (unknown.length) out.push(['برامج غير موجودة في تبويب البرامج', unknown.length, '', '', '', '']);
  sm.getRange(1, 1, out.length, 6).setValues(out);
  sm.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#e3f0ea');
  sm.getRange(2, 6, out.length, 1).setNumberFormat('0%');

  const slotRows = [['البرنامج', 'الفترة', 'عدد الطلاب', 'السعة']];
  table(SH.slots).rows.filter(s => norm(s[COL.slot])).forEach(s => {
    const prog = norm(s[COL.program]), label = norm(s[COL.slot]);
    const n = choices.filter(r => norm(r[COL.program]) === prog && norm(r[COL.slot]) === label && r[COL.completedAt]).length;
    slotRows.push([prog, label, n, norm(s[COL.capacity]) || 'بلا حد']);
  });
  const top = out.length + 3;
  sm.getRange(top - 1, 1).setValue('توزيع الطلاب على فترات التسميع').setFontWeight('bold');
  sm.getRange(top, 1, slotRows.length, 4).setValues(slotRows);
  sm.getRange(top, 1, 1, 4).setFontWeight('bold').setBackground('#e3f0ea');
  const cr = top + slotRows.length + 3;
  sm.getRange(cr, 1).setValue('أرقام ملف التسجيل').setFontWeight('bold');
  sm.getRange(cr + 1, 1, 4, 2).setValues([
    ['عدد الردود في ملف التسجيل', counts.submissions],
    ['تسجيلات فريدة (إيميل + برنامج)', counts.unique],
    ['ردود مكررة (نفس الإيميل والبرنامج)', counts.submissions - counts.unique],
    ['عدد الإيميلات المختلفة', counts.emails]]);
  sm.getRange(top + slotRows.length + 1, 1).setValue('آخر تحديث: ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm'));
  sm.setColumnWidths(1, 6, 170);
}
