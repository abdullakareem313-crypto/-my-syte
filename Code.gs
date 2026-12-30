// ===== عدّل هذه الإعدادات =====
const HALL = { lat: 0, lon: 0, radius: 50 }; // إحداثيات القاعة والمسافة بالأمتار
const CONFIG = {
  stages: ['المرحلة الأولى', 'المرحلة الثانية', 'المرحلة الثالثة', 'المرحلة الرابعة'],
  subjects: ['Human Biology', 'الكيمياء الحياتية السريرية'],
  times: ['8:30 – 10:30', '10:30 – 12:30', '12:30 – 2:30']
};
const TZ = 'Asia/Baghdad';

// شغّل هذه الدالة مرة واحدة
function setup() {
  sheet_('Students', ['الاسم', 'البريد', 'المرحلة', 'مفتاح الجهاز', 'تاريخ التسجيل']);
  sheet_('Attendance', ['التاريخ', 'الوقت', 'المرحلة', 'المادة', 'البريد', 'الاسم', 'المسافة (م)']);
}
function sheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); }
  return s;
}
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return json_(CONFIG); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const d = JSON.parse(e.postData.contents);
    return json_(d.action === 'register' ? register_(d) : attend_(d));
  } catch (err) {
    return json_({ ok: false, msg: 'الخادم مشغول أو حدث خطأ. حاول مرة أخرى.' });
  } finally {
    lock.releaseLock();
  }
}

function hash_(t) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t)));
}
// يمنع تنفيذ أي نص كمعادلة داخل الجدول
function safe_(t) {
  t = String(t).trim().slice(0, 100);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}
function rows_(name) {
  return SpreadsheetApp.getActive().getSheetByName(name).getDataRange().getDisplayValues().slice(1);
}

function register_(d) {
  const email = String(d.email).trim().toLowerCase();
  if (!d.name || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || CONFIG.stages.indexOf(d.stage) < 0 || !d.key)
    return { ok: false, msg: 'البيانات ناقصة.' };
  const key = hash_(d.key);
  if (rows_('Students').some(r => r[1] === safe_(email) || r[3] === key))
    return { ok: false, msg: 'هذا البريد أو الهاتف مسجل سابقاً. راجع الأستاذ.' };
  SpreadsheetApp.getActive().getSheetByName('Students')
    .appendRow([safe_(d.name), safe_(email), d.stage, key, new Date()]);
  return { ok: true };
}

function meters_(a, b, c, d) {
  const r = x => x * Math.PI / 180;
  const h = Math.pow(Math.sin(r(c - a) / 2), 2) +
    Math.cos(r(a)) * Math.cos(r(c)) * Math.pow(Math.sin(r(d - b) / 2), 2);
  return 12742000 * Math.asin(Math.sqrt(h));
}

function attend_(d) {
  const key = hash_(d.key);
  const st = rows_('Students').filter(r => r[3] === key)[0];
  if (!st) return { ok: false, msg: 'هذا الهاتف غير مسجل. راجع الأستاذ.' };
  if (CONFIG.subjects.indexOf(d.subject) < 0 || CONFIG.times.indexOf(d.time) < 0)
    return { ok: false, msg: 'اختيار غير صحيح.' };
  const dist = meters_(Number(d.lat), Number(d.lon), HALL.lat, HALL.lon);
  if (!(d.acc <= 100)) return { ok: false, msg: 'الموقع غير دقيق. فعّل الموقع الدقيق وحاول قرب النافذة.' };
  if (!(dist <= HALL.radius)) return { ok: false, msg: 'أنت خارج القاعة، لم يُسجل حضورك.' };
  const day = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  if (rows_('Attendance').some(r => r[0] === day && r[1] === d.time && r[3] === d.subject && r[4] === st[1]))
    return { ok: true, msg: 'حضورك مسجل مسبقاً.' };
  const s = SpreadsheetApp.getActive().getSheetByName('Attendance');
  const row = s.getLastRow() + 1;
  s.getRange(row, 1, 1, 7).setNumberFormat('@')
    .setValues([[day, d.time, st[2], d.subject, st[1], st[0], String(Math.round(dist))]]);
  return { ok: true, msg: 'تم تسجيل حضورك ✓' };
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('الحضور').addItem('حساب الحضور والغياب', 'summary').addToUi();
}
// المحاضرة = تاريخ ووقت سُجل فيهما طالب واحد على الأقل
function summary() {
  const students = rows_('Students'), att = rows_('Attendance');
  const out = [['الاسم', 'البريد', 'المرحلة', 'المادة', 'عدد المحاضرات', 'الحضور', 'الغياب', 'نسبة الغياب']];
  const courses = {};
  att.forEach(r => {
    const k = r[2] + '|' + r[3];
    if (!courses[k]) courses[k] = {};
    courses[k][r[0] + '|' + r[1]] = true;
  });
  Object.keys(courses).forEach(k => {
    const [stage, subject] = k.split('|');
    const total = Object.keys(courses[k]).length;
    students.filter(s => s[2] === stage).forEach(s => {
      const n = att.filter(r => r[4] === s[1] && r[2] === stage && r[3] === subject).length;
      out.push([safe_(s[0]), s[1], stage, subject, total, n, total - n, Math.round((total - n) / total * 100) + '%']);
    });
  });
  const sh = sheet_('Summary', out[0]);
  sh.clearContents();
  sh.getRange(1, 1, out.length, out[0].length).setValues(out);
}
