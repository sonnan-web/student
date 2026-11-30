/**
 * program-join — خادم الصفحة، مربوط بجدول Google Sheets.
 * يُلصق هذا الملف في: الجدول ← الإضافات (Extensions) ← Apps Script
 * ثم Deploy ← New deployment ← Web app (Execute as: Me، Who has access: Anyone).
 *
 * الجدول يحتوي التبويبات: الطلاب، البرامج، البطاقات، الفترات، الاختيارات، الملخص.
 * الأعمدة تُقرأ بأسماء عناوينها في الصف الأول، فترتيبها لا يهم.
 */

const SH = { students: 'الطلاب', programs: 'البرامج', cards: 'البطاقات', slots: 'الفترات', choices: 'الاختيارات' };
const COL = {
  email: 'البريد الإلكتروني', name: 'الاسم', program: 'البرنامج',
  groupLink: 'رابط جروب البرنامج', intro: 'رسالة الترحيب', finalNote: 'رسالة الختام', active: 'مفعّل',
  order: 'الترتيب', title: 'العنوان', body: 'الشرح', question: 'السؤال', correct: 'رقم الإجابة الصحيحة',
  slot: 'الفترة', capacity: 'السعة', slotLink: 'رابط جروب التسميع', slotActive: 'مفعّلة',
  firstSeen: 'أول دخول', completedAt: 'تاريخ الإكمال'
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.action === 'lookup') out = { data: lookup(p.email) };
    else if (p.action === 'program') out = { data: program(p.email, p.program) };
    else if (p.action === 'complete') out = { data: complete(p.email, p.program, p.slot) };
    else out = { error: 'bad_action' };
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ===== أدوات =====
const norm = s => String(s == null ? '' : s).trim();
const normEmail = s => norm(s).toLowerCase().replace(/\s+/g, '');
const isOn = v => { const t = norm(v); return t === '' || t === 'نعم' || t === 'TRUE' || v === true; };
const splitPrograms = s => norm(s).split(/[،,]/).map(norm).filter(String);

function sheet(name) {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!s) throw new Error('missing_sheet:' + name);
  return s;
}
/** يقرأ التبويب كقائمة كائنات حسب عناوين الأعمدة، مع رقم الصف. */
function table(name) {
  const s = sheet(name);
  const values = s.getDataRange().getValues();
  const head = values.shift().map(norm);
  return {
    sheet: s, head,
    col: h => head.indexOf(h) + 1,
    rows: values.map((r, i) => { const o = { _row: i + 2 }; head.forEach((h, k) => { if (h) o[h] = r[k]; }); return o; })
  };
}

/** يوحّد كتابة اسم البرنامج للمطابقة: يزيل التشكيل والترقيم و«عن بعد» ويوحّد الهمزات. */
function canon(s) {
  return norm(s)
    .replace(/[\u064B-\u0652\u0640]/g, '')
    .replace(/[أإآٱ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي')
    .replace(/عن\s*بعد/g, ' ')
    .replace(/[^\u0621-\u064A0-9a-zA-Z\s]/g, ' ')
    .replace(/\s+/g, ' ').trim();
}
/** يطابق ما كُتب في عمود البرنامج للطالب مع برنامج من تبويب البرامج:
 *  تطابق تام بعد التوحيد، وإلا أطول اسم برنامج يرد داخل النص (مثل «حفظ ... عن بعد.»). */
function matchProgram(text, active) {
  const c = canon(text);
  if (!c) return null;
  let best = null;
  active.forEach(r => {
    const pc = r._canon;
    if (!pc) return;
    if (pc === c) best = { r, len: 1e9 };
    else if (c.indexOf(pc) >= 0 && (!best || pc.length > best.len)) best = { r, len: pc.length };
  });
  return best ? best.r : null;
}

function enrollment(email) {
  const e = normEmail(email);
  if (!e) return { name: '', programs: [] };
  const active = table(SH.programs).rows
    .filter(r => norm(r[COL.program]) && isOn(r[COL.active]))
    .map(r => { r._canon = canon(r[COL.program]); return r; });
  let name = '';
  const found = [];
  table(SH.students).rows.forEach(r => {
    if (normEmail(r[COL.email]) !== e) return;
    if (!name && norm(r[COL.name])) name = norm(r[COL.name]);
    splitPrograms(r[COL.program]).forEach(t => {
      const m = matchProgram(t, active);
      if (m && found.indexOf(m) < 0) found.push(m);
    });
  });
  return { email: e, name, programs: found };
}
function findChoice(t, email, prog) {
  return t.rows.find(r => normEmail(r[COL.email]) === email && norm(r[COL.program]) === prog);
}

// ===== 1) البحث بالإيميل =====
function lookup(email) {
  const en = enrollment(email);
  if (!en.programs.length) return [];
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = table(SH.choices);
    const now = new Date();
    return en.programs.map(p => {
      const prog = norm(p[COL.program]);
      let c = findChoice(t, en.email, prog);
      if (!c) {
        const row = new Array(t.head.length).fill('');
        row[t.col(COL.email) - 1] = en.email; row[t.col(COL.program) - 1] = prog; row[t.col(COL.firstSeen) - 1] = now;
        t.sheet.appendRow(row);
        c = {};
      }
      return { program_id: prog, program_name: prog, student_name: en.name, completed: !!c[COL.completedAt] };
    });
  } finally { lock.releaseLock(); }
}

// ===== 2) محتوى البرنامج =====
function slotsOf(prog, choices, email) {
  return table(SH.slots).rows
    .filter(s => norm(s[COL.program]) === prog && norm(s[COL.slot]) && isOn(s[COL.slotActive]))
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
  const choices = table(SH.choices);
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
    completed: !!c[COL.completedAt],
    chosen_slot: chosen && slots.some(s => s.id === chosen) ? { id: chosen, label: chosen } : null,
    cards, slots
  };
}

// ===== 3) الإكمال وإرجاع الروابط =====
function complete(email, prog, slotId) {
  const en = enrollment(email);
  prog = norm(prog); slotId = norm(slotId);
  const p = en.programs.find(x => norm(x[COL.program]) === prog);
  if (!p) throw new Error('not_enrolled');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const t = table(SH.choices);
    const slots = slotsOf(prog, t, en.email);
    let slot = null;
    if (slots.length) {
      slot = slots.find(s => s.id === slotId);
      if (!slot) throw new Error('slot_required');
      const c0 = findChoice(t, en.email, prog);
      const already = c0 && c0[COL.completedAt] && norm(c0[COL.slot]) === slot.id;
      if (slot.full && !already) throw new Error('slot_full');
    }
    let c = findChoice(t, en.email, prog);
    if (!c) {
      const row = new Array(t.head.length).fill('');
      row[t.col(COL.email) - 1] = en.email; row[t.col(COL.program) - 1] = prog; row[t.col(COL.firstSeen) - 1] = new Date();
      t.sheet.appendRow(row);
      c = { _row: t.sheet.getLastRow() };
    }
    t.sheet.getRange(c._row, t.col(COL.slot)).setValue(slot ? slot.label : '');
    if (!c[COL.completedAt]) t.sheet.getRange(c._row, t.col(COL.completedAt)).setValue(new Date());
    SpreadsheetApp.flush();
    return {
      program_name: prog, group_link: norm(p[COL.groupLink]), final_note: norm(p[COL.finalNote]),
      slot_label: slot ? slot.label : null, slot_group_link: slot ? slot.link || null : null
    };
  } finally { lock.releaseLock(); }
}
