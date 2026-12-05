/** @OnlyCurrentDoc */
// ===== الإعدادات =====
// مهم: عند أي تحديث لا تنشئي «عملية نشر جديدة». استخدمي: نشر ← إدارة عمليات النشر ← ✏️ تعديل ← الإصدار: «إصدار جديد» ← نشر.
// بهذه الطريقة يبقى رابط /exec نفسه، فلا يحتاج أي مستخدم لتغيير رابط Meta أو أي ربط آخر.
const WA_VERIFY_TOKEN = 'furqan-wa-2026';   // أي كلمة تختارينها، وتكتبينها نفسها في Meta
const VERSION = '2026-12-05-scale';               // رقم الإصدار: يظهر عند فتح رابط النشر في المتصفح، ليُعرف هل النشر يعمل بآخر كود
const MSG = 'الرسائل', USR = 'المستخدمون';
const COLS = 11;                              // عدد أعمدة جدول الرسائل
const DEL = 'محذوفة';                         // قديم: صفوف قديمة تُحذف تلقائيًا من الشيت ولا يُكتب هذا النص بعد الآن
const STATUSES_ = ['جديدة', 'تم الرد', 'لم يُرد عليها'];
const AUTO_REPLIED = false;                   // false = «تم الرد» تُضبط يدويًا فقط من الموقع (لا تتغير تلقائيًا عند الرد من الجوال أو البريد)
// إشعارات البريد: تُرسل لرسائل «النموذج» فقط. رسائل الواتساب والبريد لا يُرسل عنها أي إشعار إطلاقًا.

// ===== التشفير =====
// كل بيانات الرسالة (الاسم، الجوال، البريد، النص، الملاحظة) تُحفظ في الشيت مشفّرة،
// فلو فتحتِ الشيت ما ترين إلا رموزًا غير مقروءة. تظهر الرسائل فقط داخل الموقع بعد تسجيل الدخول.
// المفتاح يُنشأ تلقائيًا ويُحفظ في خصائص السكربت (Script Properties) وليس في الشيت.
let KEY_ = null;
function key_() {
  if (KEY_) return KEY_;
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty('MSG_KEY');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid(); p.setProperty('MSG_KEY', k); }
  return (KEY_ = k);
}
// تيار مفاتيح من HMAC-SHA256 (نمط العدّاد) ثم XOR مع بايتات النص
function xor_(bytes, nonce) {
  const key = key_(), out = new Array(bytes.length);
  for (let i = 0; i < bytes.length; i += 32) {
    const ks = Utilities.computeHmacSha256Signature(nonce + ':' + (i / 32), key);
    for (let j = 0; j < 32 && i + j < bytes.length; j++) out[i + j] = bytes[i + j] ^ ks[j];
  }
  return out;
}
function enc_(s) {
  s = String(s == null ? '' : s);
  if (!s) return '';
  const nonce = Utilities.getUuid();
  return 'enc1:' + nonce + ':' + Utilities.base64Encode(xor_(Utilities.newBlob(s).getBytes(), nonce));
}
function dec_(s) {
  s = String(s == null ? '' : s);
  if (s.indexOf('enc1:') !== 0) return s;               // نص قديم غير مشفّر (قبل التحديث)
  const p = s.split(':');
  try { return Utilities.newBlob(xor_(Utilities.base64Decode(p[2]), p[1])).getDataAsString('UTF-8'); }
  catch (err) { return ''; }
}

// ===== الجداول =====
function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(name, header) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { sh = ss_().insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); }
  return sh;
}
function msgs_() {
  const sh = sheet_(MSG, ['المعرف', 'التاريخ', 'الاسم', 'الجوال', 'البريد', 'الرسالة', 'الحالة', 'ملاحظة', 'المصدر', 'المالكة', 'مؤرشفة']);
  const P = PropertiesService.getScriptProperties();
  if (!P.getProperty('HDR')) {   // فحص العناوين مرة واحدة فقط
    const h = sh.getRange(1, 1, 1, COLS).getValues()[0];
    [[9, 'المصدر'], [10, 'المالكة'], [11, 'مؤرشفة']].forEach(x => { if (!h[x[0] - 1]) sh.getRange(1, x[0]).setValue(x[1]); });
    P.setProperty('HDR', '1');
  }
  return sh;
}
// ===== التصنيفات (الوسوم) =====
// ورقة «التصنيفات»: المالكة | معرّف الرسالة | الوسوم (مفصولة بـ |). قائمة وسوم كل مستخدمة تُحفظ في خصائص السكربت.
const TAGS = 'التصنيفات', TAG_DEF = ['عاجل', 'مهم', 'استفسار', 'طلب', 'تعميم', 'مالي', 'إداري', 'متابعة'];
function tagSh_() { return sheet_(TAGS, ['المالكة', 'معرّف الرسالة', 'الوسوم']); }
function tagList_(uid) { try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty('TL_' + uid) || 'null'); return Array.isArray(v) ? v : TAG_DEF.slice(); } catch (e) { return TAG_DEF.slice(); } }
function tagName_(s) { return String(s || '').replace(/[|\n]/g, ' ').trim().slice(0, 24); }
function tagMap_(uid) {   // معرّف الرسالة -> مصفوفة وسوم
  const sh = tagSh_(), m = {};
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => { if (r[0] === uid && r[2]) m[String(r[1])] = String(r[2]).split('|').filter(Boolean); });
  return m;
}
// ===== الإعلانات =====
// ورقة «الإعلانات»: المعرف (وقت النشر) | التاريخ | العنوان | النص | الرابط | الناشرة. نصوص عامة موجّهة للجميع فلا تُشفَّر.
// تنشرها المسؤولة من الموقع (زر الإعلان) فتظهر لكل مستخدمة كنافذة منبثقة مرة واحدة على كل جهاز.
const ANN = 'الإعلانات', ANN_MAX = 40;
function ann_() { return sheet_(ANN, ['المعرف', 'التاريخ', 'العنوان', 'النص', 'الرابط', 'الناشرة']); }
function annRows_() {
  const sh = ann_(), n = sh.getLastRow() - 1; if (n < 1) return [];
  return sh.getRange(2, 1, n, 6).getValues().map(r => ({ id: String(r[0]), ts: Number(r[0]) || 0, title: String(r[2] || ''), text: String(r[3] || ''), link: String(r[4] || ''), by: String(r[5] || '') })).filter(a => a.ts);
}
function annLast_(rows) { const v = rows.reduce((m, a) => Math.max(m, a.ts), 0); PropertiesService.getScriptProperties().setProperty('ANN_LAST', String(v)); return v; }

// ===== التذكيرات والمتابعات =====
// تُحفظ في ورقة مستقلة «التذكيرات»، والعنوان والملاحظة وبيانات الشخص مشفّرة بنفس طريقة الرسائل. الموعد (رقم) والحالة فقط ظاهران.
const REM = 'التذكيرات', RCOLS = 15;
function rems_() {
  const sh = sheet_(REM, ['المعرف', 'الإنشاء', 'المالكة', 'الموعد', 'الحالة', 'العنوان', 'ملاحظة', 'معرّف الرسالة', 'الاسم', 'الجوال', 'البريد', 'المصدر', 'تاريخ الإكمال', 'موعد آخر تنبيه جوال', 'وقت إرسال التنبيه']);
  const P = PropertiesService.getScriptProperties();
  if (!P.getProperty('REMH2')) { sh.getRange(1, 14, 1, 2).setValues([['موعد آخر تنبيه جوال', 'وقت إرسال التنبيه']]); P.setProperty('REMH2', '1'); }
  return sh;
}
function remOut_(r) {
  return {
    id: r[0], created: new Date(r[1]).getTime() || 0, due: Number(r[3]) || 0, done: r[4] === 'مكتمل', doneAt: Number(r[12]) || 0,
    title: dec_(r[5]), note: dec_(r[6]), msgId: String(r[7] || ''), name: dec_(r[8]), phone: dec_(r[9]), email: dec_(r[10]), source: r[11] || ''
  };
}
let LASTRP_ = 0;  // العلامة السابقة لآخر rtouch_
function rtouch_(id) { LASTRP_ = remChOf_(id); PropertiesService.getScriptProperties().setProperty('RDN', '0'); return stampBump_('RC_' + id); }   // RDN=0: يُجبر مشغّل التنبيهات على فحص التذكيرات في دقيقته القادمة
function remChOf_(id) { return Math.max(Number(PropertiesService.getScriptProperties().getProperty('RC_' + id) || 0), glOf_()); }
function findRem_(sh, id, me) {
  const n = sh.getLastRow() - 1; if (n < 1) return null;
  const vals = sh.getRange(2, 1, n, RCOLS).getValues(), i = vals.findIndex(r => r[0] === id && r[2] === me[0]);
  return i < 0 ? null : { row: i + 2, vals: vals[i] };
}
// ===== تنبيهات الجوال (Web Push) =====
// تُرسل من الخادم عند حلول موعد التذكير حتى والموقع مغلق. بلا مكتبات: توقيع VAPID (ES256) مكتوب هنا بـ BigInt.
// المشغّل الزمني pushTick يعمل كل دقيقة (يُنشأ مرة واحدة بتشغيل installPushTrigger من المحرر).
const B0 = BigInt(0), B1 = BigInt(1), B2 = BigInt(2), B3 = BigInt(3);   // بلا حروف BigInt الحرفية (0n) لأن محرر Apps Script لا يدعمها
const P256 = {
  p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
  n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  g: [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')]
};
function pmod_(a, m) { const r = a % m; return r >= B0 ? r : r + m; }
function pinv_(a, m) {
  let r0 = pmod_(a, m), r1 = m, s0 = B1, s1 = B0;
  while (r1) { const q = r0 / r1; [r0, r1] = [r1, r0 - q * r1]; [s0, s1] = [s1, s0 - q * s1]; }
  return pmod_(s0, m);
}
function padd_(A, B) {
  if (!A) return B; if (!B) return A;
  const p = P256.p; let l;
  if (A[0] === B[0]) { if (pmod_(A[1] + B[1], p) === B0) return null; l = pmod_((B3 * A[0] * A[0] - B3) * pinv_(B2 * A[1], p), p); }
  else l = pmod_((B[1] - A[1]) * pinv_(B[0] - A[0], p), p);
  const x = pmod_(l * l - A[0] - B[0], p);
  return [x, pmod_(l * (A[0] - x) - A[1], p)];
}
function pmul_(k, A) { let R = null; while (k > B0) { if (k & B1) R = padd_(R, A); A = padd_(A, A); k >>= B1; } return R; }
function big_(bytes) { let h = '0x'; bytes.forEach(b => { h += ('0' + (b & 255).toString(16)).slice(-2); }); return BigInt(h); }
function bytes_(x, len) { let h = x.toString(16); while (h.length < len * 2) h = '0' + h; return h.match(/../g).map(s => parseInt(s, 16)); }
function sgn_(a) { return a.map(v => v > 127 ? v - 256 : v); }
function b64u_(bytes) { return Utilities.base64EncodeWebSafe(sgn_(bytes)).replace(/=+$/, ''); }
function b64us_(str) { return b64u_(Utilities.newBlob(str).getBytes()); }
function vapid_() {   // المفتاح يُولَّد مرة واحدة داخل الخادم ويبقى في خصائص السكربت (لا يظهر في الموقع)
  const P = PropertiesService.getScriptProperties();
  let hex = P.getProperty('VAPID_D');
  if (!hex) {
    const seed = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid() + Date.now());
    hex = bytes_(pmod_(big_(seed), P256.n - B1) + B1, 32).map(b => ('0' + b.toString(16)).slice(-2)).join('');
    P.setProperty('VAPID_D', hex);
  }
  const d = BigInt('0x' + hex), Q = pmul_(d, P256.g);
  return { d: d, pub: b64u_([4].concat(bytes_(Q[0], 32), bytes_(Q[1], 32))) };
}
function es256_(d, msg) {
  const z = big_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, msg)), zb = bytes_(z, 32), db = sgn_(bytes_(d, 32));
  for (let c = 0; c < 20; c++) {   // k حتمي (RFC 6979 مبسّط)
    const k = pmod_(big_(Utilities.computeHmacSha256Signature(sgn_(zb.concat([c])), db)), P256.n);
    if (k === B0) continue;
    const r = pmod_(pmul_(k, P256.g)[0], P256.n); if (r === B0) continue;
    const s = pmod_(pinv_(k, P256.n) * (z + r * d), P256.n); if (s === B0) continue;
    return bytes_(r, 32).concat(bytes_(s, 32));
  }
  throw new Error('sign');
}
function vapidAuth_(endpoint, cache) {
  const aud = (/^(https:\/\/[^\/]+)/.exec(endpoint) || [])[1]; if (!aud) return null;
  const v = vapid_();
  if (!cache[aud]) {
    let sub = 'mailto:admin@example.com'; try { const m = Session.getEffectiveUser().getEmail(); if (m) sub = 'mailto:' + m; } catch (e) {}
    const input = b64us_(JSON.stringify({ typ: 'JWT', alg: 'ES256' })) + '.' + b64us_(JSON.stringify({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: sub }));
    cache[aud] = input + '.' + b64u_(es256_(v.d, input));
  }
  return 'vapid t=' + cache[aud] + ', k=' + v.pub;
}
function sendPush_(endpoint, cache) {   // إشعار بلا حمولة: الـ Service Worker يجلب التفاصيل من الخادم
  const auth = vapidAuth_(endpoint, cache); if (!auth) return 0;
  try { return UrlFetchApp.fetch(endpoint, { method: 'post', headers: { Authorization: auth, TTL: '86400', Urgency: 'high' }, muteHttpExceptions: true }).getResponseCode(); }
  catch (e) { return 0; }
}
function subs_(uid) { try { const v = JSON.parse(kvGet_('PS_' + uid) || '[]'); return Array.isArray(v) ? v : []; } catch (e) { return []; } }
function setSubs_(uid, a) { kvSet_('PS_' + uid, a.length ? JSON.stringify(a) : ''); }
function pushAll_(uid, cache, kind) {   // يرسل لأجهزتها، ويحذف الأجهزة المنتهية. يعيد عدد ما وصل. kind='msg': للأجهزة المفعّل عليها «جميع الرسائل» فقط
  const gone = []; let okN = 0;
  subs_(uid).forEach(s => {
    if (kind === 'msg' && s.m !== 'all') return;
    const c = sendPush_(s.e, cache);
    if (c === 404 || c === 410) { gone.push(s.e); return; }
    if (c >= 200 && c < 300) okN++;
  });
  if (gone.length) setSubs_(uid, subs_(uid).filter(s => gone.indexOf(s.e) < 0));   // نعيد القراءة قبل الحفظ كي لا نمحو تغييرًا حدث أثناء الإرسال
  return okN;
}
// تنبيه الرسائل الجديدة: تُجمَع أثناء المعالجة ثم تُرسل بعد تحرير القفل فلا تبطّئ الاستقبال
let PEND_ = {};
function queueMsgPush_(uid, id, n) {
  const p = PEND_[uid] || (PEND_[uid] = { n: 0, id: '' });
  p.n += (n || 1); p.id = id || p.id;
}
function flushMsgPush_() {
  const pend = PEND_; PEND_ = {};
  Object.keys(pend).forEach(uid => {
    try {
      if (!subs_(uid).some(s => s.m === 'all')) return;
      PropertiesService.getScriptProperties().setProperty('PN_' + uid, JSON.stringify({ t: Date.now(), n: pend[uid].n, id: pend[uid].id }));
      pushAll_(uid, {}, 'msg');
    } catch (e) {}
  });
}
function pushTick() {
  // فحص سريع بلا قفل ولا قراءة للشيت: إن لم يحن أي موعد نخرج فورًا (يوفّر وقت المشغّلات اليومي المحدود).
  // RDN = أقرب موعد تذكير قادم يحسبه آخر فحص كامل، و0 = «تغيّرت التذكيرات فافحصي». وفحص كامل كل 10 دقائق على الأقل.
  const P = PropertiesService.getScriptProperties(), now = Date.now();
  if (Number(P.getProperty('RDN') || 0) > now && now - Number(P.getProperty('RDS') || 0) < 600000) return;
  const claimed = [], lock = LockService.getScriptLock();
  // نسجّل «وقت الإرسال» في الشيت قبل إرسال الإشعار، لأن الجوال يستدعي remDue فور وصول الإشعار.
  lock.waitLock(20000);
  try {
    const sh = rems_(), n = sh.getLastRow() - 1;
    if (n < 1) { P.setProperty('RDN', '9000000000000000'); P.setProperty('RDS', String(now)); return; }
    const has = {}; let nextDue = 9000000000000000;
    sh.getRange(2, 1, n, RCOLS).getValues().forEach((r, i) => {
      const due = Number(r[3]) || 0;
      if (r[4] !== 'مكتمل' && due > now && due < nextDue) nextDue = due;
      if (r[4] === 'مكتمل' || !due || due > now || now - due > 86400000 || Number(r[13]) === due) return;
      const uid = r[2]; if (has[uid] === undefined) has[uid] = subs_(uid).length > 0;
      if (!has[uid]) return;
      sh.getRange(i + 2, 14, 1, 2).setValues([[due, now]]);
      claimed.push({ id: r[0], uid: uid, due: due });
    });
    P.setProperty('RDN', String(nextDue)); P.setProperty('RDS', String(now));
  } finally { lock.releaseLock(); }
  if (!claimed.length) return;
  const cache = {}, byUid = {}, failed = [];
  claimed.forEach(c => (byUid[c.uid] = byUid[c.uid] || []).push(c));
  Object.keys(byUid).forEach(uid => { if (pushAll_(uid, cache) <= 0) byUid[uid].forEach(c => failed.push(c)); });
  if (!failed.length) return;
  lock.waitLock(20000);   // فشل الإرسال: نلغي التسجيل ليُعاد المحاولة في الدقيقة القادمة
  try {
    const sh = rems_(), n = sh.getLastRow() - 1, ids = sh.getRange(2, 1, n, 1).getValues();
    failed.forEach(c => { const i = ids.findIndex(x => x[0] === c.id); if (i >= 0) sh.getRange(i + 2, 14, 1, 2).setValues([['', '']]); });
    P.setProperty('RDN', '0');   // لتُفحص التذكيرات في الدقيقة القادمة وتُعاد المحاولة
  } finally { lock.releaseLock(); }
}
function installPushTrigger() {
  PropertiesService.getScriptProperties().setProperty('RDN', '0');
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'pushTick') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('pushTick').timeBased().everyMinutes(1).create();
  vapid_();
  Logger.log('تم تفعيل مشغّل تنبيهات الجوال (كل دقيقة).');
}

function dueOk_(v) { v = Number(v); return isFinite(v) && v > 946684800000 && v < 4102444800000; }

function users_() {
  const sh = sheet_(USR, ['المعرف', 'الاسم', 'الجوال', 'البريد', 'التجزئة', 'الملح', 'الرمز', 'التاريخ', 'الدور']);
  const P = PropertiesService.getScriptProperties();
  if (!P.getProperty('PH_FMT')) { sh.getRange('C:C').setNumberFormat('@'); P.setProperty('PH_FMT', '1'); }   // مرة واحدة فقط (كانت تُنفَّذ مع كل طلب فتبطّئ الموقع)
  if (!P.getProperty('ROLEH')) {   // عمود «الدور» (I): اكتبي فيه كلمة «مسؤول» أمام حساب المسؤولة فقط. يُنشأ العنوان مرة واحدة
    if (sh.getMaxColumns() < 9) sh.insertColumnsAfter(sh.getMaxColumns(), 9 - sh.getMaxColumns());
    if (!sh.getRange(1, 9).getValue()) sh.getRange(1, 9).setValue('الدور');
    P.setProperty('ROLEH', '1');
  }
  return sh;
}

// علامة «تغيّر شيء» لكل مستخدمة: يفحصها الموقع كل بضع ثوانٍ بطلب خفيف، فتظهر الرسائل الجديدة فورًا دون تحديث الصفحة
// كل علامة تتزايد دائمًا (لا تتكرر حتى لو حدث تغيّران في اللحظة نفسها). والعلامة العامة GL تُرفع عند أي تغيير يخص الجميع
// (الأرشفة التلقائية، التنظيف، أو تعديل يدوي في الشيت) فتُعيد كل الأجهزة تحميل بياناتها فورًا.
function stampBump_(key) {
  const P = PropertiesService.getScriptProperties(), old = Number(P.getProperty(key) || 0), v = Math.max(Date.now(), old + 1);
  P.setProperty(key, String(v));
  const m = /^(CH|RC|AR)_(.+)$/.exec(key); if (m) { try { CacheService.getScriptCache().remove('pl_' + m[2]); } catch (e) {} }   // لا يبقى فحص قديم في الذاكرة بعد أي تغيير
  return v;
}
function glOf_() { return Number(PropertiesService.getScriptProperties().getProperty('GL') || 0); }
function touchAll_() { return stampBump_('GL'); }
let LASTP_ = 0;   // العلامة السابقة لآخر touch_ (تُرجَع للمتصفح ليعرف هل تغيّر شيء آخر بين تحميله وكتابته)
function touch_(id) { LASTP_ = chOf_(id); return stampBump_('CH_' + id); }
function chOf_(id) { return Math.max(Number(PropertiesService.getScriptProperties().getProperty('CH_' + id) || 0), glOf_()); }
function arOf_(id) { return Math.max(Number(PropertiesService.getScriptProperties().getProperty('AR_' + id) || 0), glOf_()); }
function tOut_(v) { return { ch: v, cp: LASTP_ }; }   // يُضاف لردّ أي كتابة على الرسائل

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function norm_(p) {
  let d = String(p || '').replace(/\D/g, '');
  if (d.indexOf('00') === 0) d = d.slice(2);
  if (d.length === 10 && d[0] === '0') d = '966' + d.slice(1);
  else if (d.length === 9 && d[0] === '5') d = '966' + d;
  return d;
}
function hash_(pw, salt) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw));
}
// المسؤولة: من كُتب أمام حسابها في ورقة «المستخدمون» (العمود I «الدور») كلمة «مسؤول». لا تُعطى الصلاحية من الموقع أبدًا، بل من الشيت فقط.
function isAdm_(r) { return !!r && /^(مس[ؤئ]ول[ةه]?|مدير[ةه]?|admin)$/i.test(String(r[8] || '').trim()); }
function pub_(r) { return { id: r[0], name: r[1], phone: r[2], email: r[3], admin: isAdm_(r), xm: xmMap_(r[0]) }; }
// ===== عدة بريد في حساب واحد =====
// البريد الأساسي هو المسجّل في الحساب (العمود D). والبريد الإضافي (حتى XM_MAX) يُحفظ في خصائص السكربت (لا في الشيت).
// كل بريد يضع سكربت Gmail الخاص به بنفس مفتاح الحساب، فتجتمع رسائلها كلها في صندوق واحد.
const XM_MAX = 20;
function xmails_(uid) { try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty('XM_' + uid) || '[]'); return Array.isArray(v) ? v : []; } catch (e) { return []; } }
function setXmails_(uid, a) { const P = PropertiesService.getScriptProperties(); if (a.length) P.setProperty('XM_' + uid, JSON.stringify(a)); else P.deleteProperty('XM_' + uid); }
function mcode_(em) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'mb:' + String(em).trim().toLowerCase()).slice(0, 3).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }   // 6 خانات ثابتة لكل بريد
function xmMap_(uid) { const o = {}; xmails_(uid).forEach(e => { o[mcode_(e)] = e; }); return o; }   // رمز البريد -> البريد
function mailGate_(me, em) {   // null = مسموح. يُقبل البريد الأساسي وأي بريد من القائمة الإضافية
  const reg = String(me[3] || '').trim().toLowerCase(); em = String(em || '').trim().toLowerCase();
  if (!em || !reg || em === reg || xmails_(me[0]).indexOf(em) >= 0) return null;
  return { ok: false, emailMismatch: true, expected: reg, actual: em };
}
function mailStamps_(uid) { try { const v = JSON.parse(PropertiesService.getScriptProperties().getProperty('MLX_' + uid) || '{}'); return v && typeof v === 'object' ? v : {}; } catch (e) { return {}; } }
function setMailStamp_(me, em) {   // آخر مزامنة لكل بريد على حدة
  const P = PropertiesService.getScriptProperties(), m = mailStamps_(me[0]), k = String(em || me[3] || '').trim().toLowerCase();
  if (k) { m[k] = Date.now(); P.setProperty('MLX_' + me[0], JSON.stringify(m)); }
}
// عند أي تعديل يدوي في الشيت تُمسح ذاكرة المستخدمين المؤقتة، فتظهر صلاحية «مسؤول» فور كتابتها دون انتظار
function onEdit(e) {
  try { usersCacheDrop_(); } catch (err) {}
  try { touchAll_(); } catch (err) {}   // تعديل يدوي في الشيت (رسالة/حالة/تذكير...) يظهر فورًا في الموقع لكل المستخدمات
}

let UC_ = null;   // المستخدمون: تُقرأ من ذاكرة مؤقتة (10 دقائق) بدل قراءة الشيت مع كل طلب
function allUsers_() {
  if (UC_) return UC_;
  const c = usersCacheGet_();
  if (c) { try { return (UC_ = JSON.parse(c)); } catch (e) {} }
  const sh = users_();
  UC_ = sh.getLastRow() < 2 ? [] : sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  try { usersCachePut_(JSON.stringify(UC_)); } catch (e) {}
  return UC_;
}
function dropUsers_() { UC_ = null; usersCacheDrop_(); }
// حد الذاكرة المؤقتة 100KB للقيمة الواحدة (والعربية بايتان للحرف): مع مئات المستخدمات كانت القيمة تتجاوز الحد فتُقرأ الورقة مع كل طلب. الآن تُقسَّم لقطع.
const UCH_ = 30000;
function usersCacheGet_() {
  const c = CacheService.getScriptCache(), n = Number(c.get('USERS_N') || 0); if (!n) return null;
  const keys = []; for (let i = 0; i < n; i++) keys.push('USERS_' + i);
  const m = c.getAll(keys); let s = '';
  for (let i = 0; i < n; i++) { if (m[keys[i]] == null) return null; s += m[keys[i]]; }
  return s;
}
function usersCachePut_(json) {
  const c = CacheService.getScriptCache(), o = {}; let n = 0;
  for (let i = 0; i < json.length; i += UCH_) o['USERS_' + (n++)] = json.slice(i, i + UCH_);
  o['USERS_N'] = String(n); c.putAll(o, 600);
}
function usersCacheDrop_() {
  const c = CacheService.getScriptCache(), n = Number(c.get('USERS_N') || 0), keys = ['USERS_N', 'USERS'];
  for (let i = 0; i < Math.max(n, 12); i++) keys.push('USERS_' + i);
  c.removeAll(keys);
}
// ===== الجلسات: منفصلة تمامًا عن «مفتاح الربط» =====
// الجلسة (تسجيل الدخول من الموقع): تُحفظ بصمتها فقط، وتنتهي بعد 30 يومًا، وتُلغى عند تغيير/استعادة كلمة المرور.
// مفتاح الربط (العمود «الرمز» في المستخدمون): يُستخدم في روابط الواتساب وسكربت البريد، ويسمح بإضافة الرسائل فقط ولا يقرأ شيئًا.
function sh_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'ss:' + s)).slice(0, 16); }

// ===== مخزن الجلسات وأجهزة التنبيه: ورقة مخفية «الجلسات_والأجهزة» بدل خصائص السكربت (حدّها 500 كيلوبايت) =====
// كل صف: المفتاح | القيمة (JSON) | آخر تحديث. المفاتيح كما كانت: S_<معرّف> للجلسات، PS_<معرّف> لأجهزة التنبيه.
// القراءة تمر أولًا بذاكرة مؤقتة (10 دقائق) فلا يبطؤ الموقع، والكتابة تحت القفل وتحدّث الذاكرة فورًا.
// البيانات القديمة في الخصائص تُنقل تلقائيًا عند أول قراءة (ويمكن نقلها كلها دفعة واحدة بتشغيل migrateToSheet).
const KVS = 'الجلسات_والأجهزة', KV_TTL = 600;
let KVM_ = null;
function kvSh_() {
  const existed = !!ss_().getSheetByName(KVS), sh = sheet_(KVS, ['المفتاح', 'القيمة', 'آخر تحديث']);
  if (!existed) { try { sh.getRange('A:B').setNumberFormat('@'); sh.hideSheet(); } catch (e) {} }
  return sh;
}
function kvLoad_() {
  if (KVM_) return KVM_;
  const sh = kvSh_(), n = sh.getLastRow() - 1, m = {};
  if (n > 0) sh.getRange(2, 1, n, 2).getValues().forEach((r, i) => { if (r[0]) m[String(r[0])] = { row: i + 2, val: String(r[1] == null ? '' : r[1]) }; });
  return (KVM_ = m);
}
function kvGet_(key) {
  const cache = CacheService.getScriptCache(), hit = cache.get('kv_' + key);
  if (hit !== null) return hit.slice(1) || null;
  const e = kvLoad_()[key]; let v = e ? e.val : '';
  if (!v) {   // نقل لمرة واحدة من خصائص السكربت القديمة
    const P = PropertiesService.getScriptProperties(), old = P.getProperty(key);
    if (old) { kvSet_(key, old); P.deleteProperty(key); v = old; }
  }
  try { cache.put('kv_' + key, 'v' + v, KV_TTL); } catch (err) {}
  return v || null;
}
function kvSet_(key, val) {   // val فارغة = حذف القيمة (يبقى الصف فارغًا حتى لا تتغير أرقام الصفوف)
  val = (val == null) ? '' : String(val);
  const lock = LockService.getScriptLock(), had = lock.hasLock(); if (!had) lock.waitLock(20000);
  try {
    KVM_ = null;
    const e = kvLoad_()[key], sh = kvSh_();
    if (e) { if (e.val !== val) sh.getRange(e.row, 2, 1, 2).setValues([[val, new Date()]]); }
    else if (val) sh.appendRow([key, val, new Date()]);
    KVM_ = null;
    try { CacheService.getScriptCache().put('kv_' + key, 'v' + val, KV_TTL); } catch (err) {}
  } finally { if (!had) lock.releaseLock(); }
}
// عند تسجيل جهاز: يُفصل عن أي حساب آخر سُجّل به سابقًا (بلا قراءة أجهزة كل الحسابات واحدًا واحدًا)
function dropEndpointElsewhere_(e, myId) {
  const ids = {};
  Object.keys(kvLoad_()).forEach(k => { if (k.indexOf('PS_') === 0 && k !== 'PS_' + myId) ids[k.slice(3)] = 1; });
  PropertiesService.getScriptProperties().getKeys().forEach(k => { if (k.indexOf('PS_') === 0 && k !== 'PS_' + myId) ids[k.slice(3)] = 1; });   // ما لم يُنقل بعد
  Object.keys(ids).forEach(uid => { const o = subs_(uid); if (o.some(s => s.e === e)) setSubs_(uid, o.filter(s => s.e !== e)); });
}
// تشغيل مرة واحدة من المحرر (اختياري): ينقل كل الجلسات والأجهزة القديمة من الخصائص إلى الورقة دفعة واحدة
function migrateToSheet() {
  const P = PropertiesService.getScriptProperties(), all = P.getProperties(), keys = Object.keys(all).filter(k => /^(S|PS)_/.test(k));
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    KVM_ = null; const m = kvLoad_(), sh = kvSh_(), add = [];
    keys.forEach(k => { if (all[k] && !(m[k] && m[k].val)) add.push([k, all[k], new Date()]); });
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
    keys.forEach(k => P.deleteProperty(k));
    KVM_ = null;
    const ck = keys.map(k => 'kv_' + k), c = CacheService.getScriptCache();
    for (let i = 0; i < ck.length; i += 90) c.removeAll(ck.slice(i, i + 90));
  } finally { lock.releaseLock(); }
  Logger.log('تم نقل ' + keys.length + ' مفتاحًا (جلسات وأجهزة) إلى ورقة «' + KVS + '».');
}
function sessions_(id) { try { const v = JSON.parse(kvGet_('S_' + id) || '[]'); return Array.isArray(v) ? v : []; } catch (e) { return []; } }
function newSession_(id) {
  const secret = Utilities.getUuid() + Utilities.getUuid(), now = Math.floor(Date.now() / 60000);
  const keep = sessions_(id).filter(x => parseInt(x.slice(16), 36) > now).slice(-4);
  keep.push(sh_(secret) + (now + 30 * 1440).toString(36));
  kvSet_('S_' + id, JSON.stringify(keep));
  return id + '.' + secret;
}
function endSessions_(id) { kvSet_('S_' + id, ''); }
function dropSession_(t) {
  t = String(t || ''); const i = t.indexOf('.'); if (i < 1) return;
  const id = t.slice(0, i), h = sh_(t.slice(i + 1));
  const left = sessions_(id).filter(x => x.slice(0, 16) !== h); kvSet_('S_' + id, left.length ? JSON.stringify(left) : '');
}
function userBySession_(t) {
  t = String(t || ''); const i = t.indexOf('.'); if (i < 1) return null;
  const id = t.slice(0, i), h = sh_(t.slice(i + 1)), now = Math.floor(Date.now() / 60000);
  return sessions_(id).some(x => x.slice(0, 16) === h && parseInt(x.slice(16), 36) > now) ? (userById_(id) || null) : null;
}
function userByKey_(k) { return k ? allUsers_().find(r => r[6] === k) : null; }
function userById_(id) { return allUsers_().find(r => r[0] === id); }
function userByPhone_(p) { const n = norm_(p); return n ? allUsers_().find(r => norm_(r[2]) === n) : null; }

function rowOut_(r, cm) {
  const o = {
    id: r[0], date: r[1], name: dec_(r[2]), phone: dec_(r[3]), email: dec_(r[4]), message: dec_(r[5]),
    status: r[6], note: dec_(r[7]), source: r[8] || 'النموذج', starred: r[10] === 'نعم'
  };
  if (o.source === 'واتساب') { o.line = o.email; o.email = ''; }   // رقم الواتساب الذي وصلت إليه الرسالة (يُحفظ في عمود البريد لرسائل الواتساب)
  if (cm && o.source === 'واتساب') {   // الاسم الذي سمّتيه في جوالك (من الملف المستورد) يغلب اسم واتساب الذي كتبه المرسل بنفسه
    const nm = cname_(cm, o.phone);
    if (nm) { o.wname = o.name; o.name = nm; }
  }
  return o;
}
// ===== أسماء جهات الاتصال (مستوردة من ملف جهات الاتصال) =====
// ورقة «جهات الاتصال»: المالكة | بصمة الرقم (HMAC لا يُعاد منه الرقم) | الاسم (مشفّر). لا يُحفظ أي رقم مقروء.
// التخزين: صف واحد لكل مستخدمة (وليس صفًا لكل جهة اتصال)، تُحزَم جهاتها داخل خلايا قليلة. فلو أضافت 50 مستخدمة آلاف الأسماء يبقى الشيت صغيرًا وسريعًا.
const CT = 'جهات الاتصال', CT2 = 'حزم جهات الاتصال', CT_MAX = 6000, CT_CELL = 45000;   // CT = الورقة القديمة (تُنقل تلقائيًا مرة واحدة ثم تُحذف)
function ct_() { return sheet_(CT2, ['المالكة', 'العدد', 'الحزم (مشفّرة)']); }
function ctRow_(sh, uid) {   // رقم صف المستخدمة (يقرأ عمود المالكة فقط)
  const n = sh.getLastRow(); if (n < 2) return 0;
  const i = sh.getRange(2, 1, n - 1, 1).getValues().findIndex(r => r[0] === uid);
  return i < 0 ? 0 : i + 2;
}
function ctLoad_(uid) {   // {بصمة: اسم مشفّر} من الشيت مباشرة
  const sh = ct_(), row = ctRow_(sh, uid); if (!row) return {};
  const cells = sh.getRange(row, 3, 1, Math.max(1, sh.getLastColumn() - 2)).getValues()[0];
  const txt = cells.join('');
  try { return txt ? JSON.parse(txt) : {}; } catch (e) { return {}; }
}
function ctSave_(uid, map) {
  const sh = ct_(), txt = JSON.stringify(map), parts = txt.length > 2 ? (txt.match(new RegExp('[\\s\\S]{1,' + CT_CELL + '}', 'g')) || []) : [];
  const need = parts.length + 2; if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  const w = sh.getMaxColumns(); let row = ctRow_(sh, uid);
  if (!parts.length) { if (row) sh.deleteRow(row); return; }
  if (!row) row = sh.getLastRow() + 1;
  const line = [uid, Object.keys(map).length].concat(parts); while (line.length < w) line.push('');
  sh.getRange(row, 1, 1, w).setNumberFormat('@').setValues([line]);
}
function ctMigrate_() {   // مرة واحدة: ينقل ما استوردته المستخدمات سابقًا من الورقة القديمة (صف لكل جهة) إلى الحزم
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('CT_V2')) return;
  const lock = LockService.getScriptLock(), had = lock.hasLock(); if (!had) lock.waitLock(20000);
  try {
    if (P.getProperty('CT_V2')) return;
    const old = ss_().getSheetByName(CT);
    if (old) {
      const n = old.getLastRow(), by = {};
      if (n >= 2) old.getRange(2, 1, n - 1, 3).getValues().forEach(r => { if (r[0] && r[1]) (by[r[0]] = by[r[0]] || {})[r[1]] = r[2]; });
      Object.keys(by).forEach(uid => { ctSave_(uid, by[uid]); P.setProperty('CN_' + uid, String(Object.keys(by[uid]).length)); });
      P.setProperty('CT_V2', '1');
      ss_().deleteSheet(old);
    } else P.setProperty('CT_V2', '1');
  } finally { if (!had) lock.releaseLock(); }
}
function pk_(phone) {   // المفتاح: آخر 9 أرقام، فيتطابق الرقم سواء حُفظ محليًا (05...) أو دوليًا (+966...)
  const n = String(phone || '').replace(/\D/g, '');
  if (n.length < 8) return '';
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('ph:' + n.slice(-9), key_())).slice(0, 14);
}
let CM_ = {};
function cmOf_(uid) {   // null إذا لم تستورد أسماء (فلا تُقرأ الورقة أصلًا ولا يتباطأ الموقع)
  if (!Number(PropertiesService.getScriptProperties().getProperty('CN_' + uid) || 0)) return null;
  if (CM_[uid]) return CM_[uid];
  try { ctMigrate_(); } catch (e) {}
  const cache = CacheService.getScriptCache();
  try {   // الذاكرة المؤقتة (10 دقائق): نفس النص المشفّر مقسّمًا إلى قطع ≤ 90 ألف حرف
    const n = Number(cache.get('CMN_' + uid) || 0);
    if (n) {
      const keys = []; for (let i = 0; i < n; i++) keys.push('CMP_' + uid + '_' + i);
      const got = cache.getAll(keys); let txt = ''; keys.forEach(k => { txt += (got[k] || ''); });
      if (txt && keys.every(k => got[k])) return (CM_[uid] = JSON.parse(txt));
    }
  } catch (e) {}
  const m = ctLoad_(uid);
  try {
    const txt = JSON.stringify(m), put = {}, parts = txt.match(/[\s\S]{1,90000}/g) || [];
    parts.forEach((p, i) => { put['CMP_' + uid + '_' + i] = p; }); put['CMN_' + uid] = String(parts.length);
    cache.putAll(put, 600);
  } catch (e) {}
  return (CM_[uid] = m);
}
function cname_(cm, phone) { const k = pk_(phone); return k && cm[k] ? dec_(cm[k]) : ''; }
function cmDrop_(uid) {
  delete CM_[uid];
  try { const c = CacheService.getScriptCache(), n = Number(c.get('CMN_' + uid) || 0), ks = ['CMN_' + uid]; for (let i = 0; i < n; i++) ks.push('CMP_' + uid + '_' + i); c.removeAll(ks); } catch (e) {}
}
// يجد رسالة تخص هذه المستخدمة (الرسائل القديمة بلا مالكة تعود لأول حساب)
function findRow_(sh, id, me) {
  if (sh.getLastRow() < 2) return null;
  const first = allUsers_()[0][0];
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, COLS).getValues();
  const i = vals.findIndex(r => r[0] === id && (r[9] || first) === me[0] && r[6] !== DEL);
  return i < 0 ? null : { row: i + 2, vals: vals[i] };
}

function doGet(e) {
  const p = e.parameter || {};
  if (p['hub.mode'] === 'subscribe') {
    return ContentService.createTextOutput(p['hub.verify_token'] === WA_VERIFY_TOKEN ? p['hub.challenge'] : 'forbidden');
  }
  if (p.action === 'vapid') return out_({ ok: true, pub: vapid_().pub });
  if (p.action === 'profile') {
    const u = userById_(p.u);
    return u ? out_({ ok: true, user: { name: u[1], phone: u[2], email: u[3] } }) : out_({ ok: false, error: 'الصفحة غير موجودة' });
  }
  if (p.action === 'mailIn' && p.k) {
    const me = userByKey_(p.k);
    if (!me) return out_({ ok: false, auth: false });
    const regEmail = String(me[3] || '').trim().toLowerCase();
    const senderEmail = String(p.em || '').trim().toLowerCase();
    const bad = mailGate_(me, senderEmail);
    if (bad) return out_(bad);
    let items = [];
    if (p.items) {
      try { items = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p.items)).getDataAsString('UTF-8')); } catch (err) {}
    }
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      mailIn_(me, items, senderEmail);
      if (items.length) touch_(me[0]);   // كان مسار GET لا يُعلم الموقع بوصول بريد جديد
      PropertiesService.getScriptProperties().setProperty('ML_' + me[0], String(Date.now()));
      setMailStamp_(me, senderEmail);
    } finally { lock.releaseLock(); }
    flushMsgPush_();
    return out_({ ok: true, count: items.length, expected: regEmail });
  }
  return out_({ ok: true, v: VERSION, url: ScriptApp.getService().getUrl() });
}

function doPost(e) {
  try { return doPost_(e); } finally { flushMsgPush_(); }   // التنبيهات تُرسل بعد تحرير القفل
}
function doPost_(e) {
  const raw = e.postData.contents;
  let d;
  if (raw.indexOf('wa§§') === 0) {                         // إشعار واتساب من تطبيق الجوال
    const p = raw.split('§§');
    d = { action: 'waNotify', token: p[1], title: p[2], text: p.slice(3).join('§§') };
  } else d = JSON.parse(raw);
  const lock = LockService.getScriptLock();
  const needLock = d.action !== 'list' && d.action !== 'keys' && d.action !== 'poll' && d.action !== 'remList' && d.action !== 'msgOne' && d.action !== 'remDue' && d.action !== 'pushTest' && d.action !== 'archPage' && d.action !== 'annList' && d.action !== 'annAll' && d.action !== 'contactsInfo' && d.action !== 'mailList';   // القراءة لا تنتظر بعضها، فيسرع الموقع
  if (needLock) lock.waitLock(20000);
  try {
    if (e.parameter && e.parameter.wh) { handleWhapi_(e.parameter.wh, d); return out_({ ok: true }); }   // Whapi.Cloud
    if (d.object === 'whatsapp_business_account') { handleWhatsApp_(d, e.parameter && e.parameter.k); return out_({ ok: true }); }

    // ---- إنشاء حساب ----
    if (d.action === 'register') {
      const name = String(d.name || '').trim(), phone = norm_(d.phone), email = String(d.email || '').trim().toLowerCase(), pw = String(d.password || '');
      if (!name || phone.length < 11 || email.indexOf('@') < 1 || pw.length < 8)
        return out_({ ok: false, error: 'يرجى إدخال الاسم ورقم جوال صحيح وبريد صحيح وكلمة مرور لا تقل عن 8 أحرف.' });
      const dup = allUsers_().some(r => norm_(r[2]) === phone || String(r[3]).toLowerCase() === email);
      if (dup) return out_({ ok: false, error: 'رقم الجوال أو البريد مسجّل مسبقًا، يرجى تسجيل الدخول.' });
      const id = Utilities.getUuid().replace(/-/g, '').slice(0, 10), salt = Utilities.getUuid(), token = Utilities.getUuid();
      users_().appendRow([id, name, phone, email, hash_(pw, salt), salt, token, new Date()]); dropUsers_();
      return out_({ ok: true, token: newSession_(id), user: { id, name, phone, email } });
    }

    // ---- تسجيل الدخول ----
    if (d.action === 'login') {
      const idf = String(d.identifier || '').trim().toLowerCase(), n = norm_(idf);
      const cache = CacheService.getScriptCache();
      const lk = 'lf_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idf)).slice(0, 12);
      const tries = Number(cache.get(lk) || 0);
      if (tries >= 8) return out_({ ok: false, error: 'محاولات كثيرة، يرجى المحاولة بعد 15 دقيقة.' });
      const u = allUsers_().find(r => String(r[3]).toLowerCase() === idf || (n && norm_(r[2]) === n));
      if (!u || hash_(String(d.password || ''), u[5]) !== u[4]) { cache.put(lk, String(tries + 1), 900); return out_({ ok: false, error: 'بيانات الدخول غير صحيحة.' }); }
      cache.remove(lk);
      return out_({ ok: true, token: newSession_(u[0]), user: pub_(u) });
    }

    // ---- نسيت كلمة المرور: يُرسل رمز من 6 أرقام إلى البريد المسجّل (صالح 15 دقيقة) ----
    if (d.action === 'forgot') {
      const idf = String(d.identifier || '').trim().toLowerCase(), n = norm_(idf), cache = CacheService.getScriptCache();
      const u = idf && allUsers_().find(r => String(r[3]).toLowerCase() === idf || (n && norm_(r[2]) === n));
      if (u && !cache.get('rq_' + u[0])) {
        const code = String(100000 + Math.floor(Math.random() * 900000));
        cache.put('rq_' + u[0], '1', 60);
        cache.put('rs_' + u[0], JSON.stringify({ h: hash_(code, u[5]), t: 0 }), 900);
        sendMail_(u[3], 'رمز استعادة كلمة المرور', 'رمز التحقق: ' + code + '\n\nالرمز صالح لمدة 15 دقيقة. إن لم تطلبي استعادة كلمة المرور فتجاهلي هذه الرسالة، ولن يتغير شيء.');
      }
      return out_({ ok: true });   // نفس الرد دائمًا حتى لا يُعرف هل الحساب موجود
    }
    if (d.action === 'reset') {
      const idf = String(d.identifier || '').trim().toLowerCase(), n = norm_(idf), cache = CacheService.getScriptCache();
      const u = idf && allUsers_().find(r => String(r[3]).toLowerCase() === idf || (n && norm_(r[2]) === n));
      const bad = out_({ ok: false, error: 'الرمز غير صحيح أو منتهي.' });
      const raw = u && cache.get('rs_' + u[0]);
      if (!raw) return bad;
      const pw = String(d.password || '');
      if (pw.length < 8) return out_({ ok: false, error: 'كلمة المرور الجديدة لا تقل عن 8 أحرف.' });
      const st = JSON.parse(raw);
      if (hash_(String(d.code || '').trim(), u[5]) !== st.h) {
        st.t++; if (st.t >= 5) cache.remove('rs_' + u[0]); else cache.put('rs_' + u[0], JSON.stringify(st), 900);
        return bad;
      }
      setPw_(u, pw); endSessions_(u[0]); cache.remove('rs_' + u[0]);
      sendMail_(u[3], 'تم تغيير كلمة المرور', 'تم تغيير كلمة مرور حسابك في صندوق الرسائل. إن لم تكوني أنتِ، فتواصلي مع المسؤول فورًا.');
      return out_({ ok: true });
    }

    // ---- رسالة من زائر إلى صاحبة الصفحة ----
    if (d.action === 'add') {
      const owner = userById_(d.owner);
      if (!owner) return out_({ ok: false, error: 'الصفحة غير موجودة.' });
      if (!d.name || !d.message) return out_({ ok: false, error: 'الاسم والرسالة مطلوبان.' });
      const name = String(d.name).slice(0, 200), message = String(d.message).slice(0, 5000);
      const phone = String(d.phone || '').slice(0, 50), email = String(d.email || '').slice(0, 200);
      const nid = Utilities.getUuid();
      msgs_().appendRow([nid, new Date(), enc_(name), enc_(phone), enc_(email), enc_(message), 'جديدة', '', 'النموذج', owner[0], '']);
      touch_(owner[0]); queueMsgPush_(owner[0], nid, 1);
      notify_(owner[3], name, phone, email, message, 'النموذج');
      return out_({ ok: true });
    }

    // ---- ما يلزم له تسجيل دخول ----
    const me = (d.action === 'waNotify' || d.action === 'mailIn') ? userByKey_(d.token) : userBySession_(d.token);
    if (!me) return out_({ ok: false, error: 'انتهت الجلسة، يرجى تسجيل الدخول.', auth: false });

    if (d.action === 'poll') {
      // العلامات تُخزَّن 5 ثوانٍ في الذاكرة المؤقتة (وتُمسح فور أي تغيير يخصها) بدل 6 قراءات من الخصائص في كل فحص
      const id = me[0], cache = CacheService.getScriptCache(); let st = null;
      try { const c = cache.get('pl_' + id); if (c) st = JSON.parse(c); } catch (e) {}
      if (!st) {
        const PP = PropertiesService.getScriptProperties(), g = k => Number(PP.getProperty(k) || 0), gl = g('GL');
        st = { ch: Math.max(g('CH_' + id), gl), rc: Math.max(g('RC_' + id), gl), ar: Math.max(g('AR_' + id), gl), mail: g('ML_' + id), an: g('ANN_LAST') };
        try { cache.put('pl_' + id, JSON.stringify(st), 5); } catch (e) {}
      }
      return out_({ ok: true, ch: st.ch, rc: st.rc, ar: st.ar, mail: st.mail, adm: isAdm_(me), an: st.an, me: { name: String(me[1] || ''), phone: String(me[2] || ''), email: String(me[3] || '') } });
    }

    // ---- الإعلانات: القراءة لكل مستخدمة، والنشر والحذف للمسؤولة فقط (يُتحقق منها هنا في الخادم) ----
    if (d.action === 'annList') {
      const since = Number(d.since) || 0, min = Date.now() - 30 * 86400000;
      const items = annRows_().filter(a => a.ts > since && a.ts > min).sort((a, b) => a.ts - b.ts).slice(-5).map(a => ({ id: a.id, ts: a.ts, title: a.title, text: a.text, link: a.link }));
      return out_({ ok: true, items: items });
    }
    if (d.action === 'annAll' || d.action === 'annPost' || d.action === 'annDelete') {
      if (!isAdm_(me)) return out_({ ok: false, error: 'هذه الصلاحية للمسؤولة فقط.' });
      const sh = ann_();
      if (d.action === 'annPost') {
        const title = String(d.title || '').trim().slice(0, 100), text = String(d.text || '').trim().slice(0, 3000), link = String(d.link || '').trim().slice(0, 500);
        if (!text) return out_({ ok: false, error: 'اكتبي نص الإعلان.' });
        if (link && !/^https:\/\/[^\s]+$/i.test(link)) return out_({ ok: false, error: 'الرابط يجب أن يبدأ بـ https://' });
        const id = Date.now(), row = sh.getLastRow() + 1;
        sh.getRange(row, 3, 1, 3).setNumberFormat('@');   // نص صريح: حتى لو بدأ الإعلان بعلامة = لا يُعامل كمعادلة
        sh.getRange(row, 1, 1, 6).setValues([[id, new Date(), title, text, link, me[1]]]);
        const n = sh.getLastRow() - 1; if (n > ANN_MAX) sh.deleteRows(2, n - ANN_MAX);
        PropertiesService.getScriptProperties().setProperty('ANN_LAST', String(id));
        return out_({ ok: true, ts: id, items: annRows_().sort((a, b) => b.ts - a.ts).slice(0, 20) });
      }
      if (d.action === 'annDelete') {
        const n = sh.getLastRow() - 1, ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [], i = ids.findIndex(x => String(x[0]) === String(d.id));
        if (i >= 0) sh.deleteRow(i + 2);
        annLast_(annRows_());
      }
      return out_({ ok: true, items: annRows_().sort((a, b) => b.ts - a.ts).slice(0, 20) });
    }
    if (d.action === 'keys') return out_({ ok: true, key: me[6] });
    if (d.action === 'logout') { if (d.endpoint) setSubs_(me[0], subs_(me[0]).filter(s => s.e !== String(d.endpoint))); dropSession_(d.token); return out_({ ok: true }); }

    if (d.action === 'changePassword') {
      const np = String(d.password || '');
      if (hash_(String(d.current || ''), me[5]) !== me[4]) return out_({ ok: false, error: 'كلمة المرور الحالية غير صحيحة.' });
      if (np.length < 8) return out_({ ok: false, error: 'كلمة المرور الجديدة لا تقل عن 8 أحرف.' });
      setPw_(me, np); endSessions_(me[0]);
      sendMail_(me[3], 'تم تغيير كلمة المرور', 'تم تغيير كلمة مرور حسابك في صندوق الرسائل. إن لم تكوني أنتِ، فاستعيديها فورًا من خيار «نسيت كلمة المرور».');
      return out_({ ok: true, token: newSession_(me[0]) });
    }

    // ---- تغيير رقم الجوال ----
    if (d.action === 'changePhone') {
      const bad = pwCheck_(me, d.current); if (bad) return out_({ ok: false, error: bad });
      const phone = norm_(d.phone);
      if (phone.length < 11) return out_({ ok: false, error: 'يرجى إدخال رقم جوال صحيح.' });
      if (phone === norm_(me[2])) return out_({ ok: false, error: 'هذا هو رقم جوالك الحالي.' });
      if (allUsers_().some(r => r[0] !== me[0] && norm_(r[2]) === phone)) return out_({ ok: false, error: 'رقم الجوال مسجّل لحساب آخر.' });
      if (!setContact_(me, 3, phone)) return out_({ ok: false, error: 'تعذّر الحفظ.' });
      sendMail_(me[3], 'تم تغيير رقم الجوال', 'تم تغيير رقم الجوال المسجّل في حسابك بصندوق الرسائل إلى: ' + phone + '\nإن لم تكوني أنتِ، فاستعيدي كلمة المرور فورًا من خيار «نسيت كلمة المرور».');
      return out_({ ok: true, user: { name: me[1], phone: phone, email: me[3] } });
    }

    // ---- تغيير البريد: خطوة 1 (إرسال رمز تحقق إلى البريد الجديد) ----
    if (d.action === 'emailCode') {
      const bad = pwCheck_(me, d.current); if (bad) return out_({ ok: false, error: bad });
      const em = String(d.email || '').trim().toLowerCase(), cache = CacheService.getScriptCache();
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) return out_({ ok: false, error: 'يرجى إدخال بريد إلكتروني صحيح.' });
      if (em === String(me[3]).toLowerCase()) return out_({ ok: false, error: 'هذا هو بريدك الحالي.' });
      if (allUsers_().some(r => r[0] !== me[0] && String(r[3]).toLowerCase() === em)) return out_({ ok: false, error: 'البريد مسجّل لحساب آخر.' });
      if (cache.get('eq_' + me[0])) return out_({ ok: false, error: 'تم إرسال رمز قبل قليل، انتظري دقيقة ثم أعيدي المحاولة.' });
      const code = String(100000 + Math.floor(Math.random() * 900000));
      cache.put('eq_' + me[0], '1', 60);
      cache.put('ec_' + me[0], JSON.stringify({ h: hash_(code, me[5]), e: em, t: 0 }), 900);
      sendMail_(em, 'رمز تأكيد البريد الجديد', 'رمز التحقق: ' + code + '\n\nالرمز صالح لمدة 15 دقيقة. إن لم تطلبي تغيير البريد فتجاهلي هذه الرسالة.');
      return out_({ ok: true });
    }
    // ---- تغيير البريد: خطوة 2 (التحقق من الرمز ثم الحفظ) ----
    if (d.action === 'changeEmail') {
      const cache = CacheService.getScriptCache(), raw = cache.get('ec_' + me[0]);
      if (!raw) return out_({ ok: false, error: 'الرمز غير صحيح أو منتهي.' });
      const st = JSON.parse(raw);
      if (hash_(String(d.code || '').trim(), me[5]) !== st.h) {
        st.t++; if (st.t >= 5) cache.remove('ec_' + me[0]); else cache.put('ec_' + me[0], JSON.stringify(st), 900);
        return out_({ ok: false, error: 'الرمز غير صحيح أو منتهي.' });
      }
      if (allUsers_().some(r => r[0] !== me[0] && String(r[3]).toLowerCase() === st.e)) { cache.remove('ec_' + me[0]); return out_({ ok: false, error: 'البريد مسجّل لحساب آخر.' }); }
      const old = me[3];
      if (!setContact_(me, 4, st.e)) return out_({ ok: false, error: 'تعذّر الحفظ.' });
      cache.remove('ec_' + me[0]);
      sendMail_(old, 'تم تغيير البريد الإلكتروني', 'تم تغيير البريد المسجّل في حسابك بصندوق الرسائل إلى: ' + st.e + '\nإن لم تكوني أنتِ، فتواصلي مع المسؤول فورًا.');
      return out_({ ok: true, user: { name: me[1], phone: me[2], email: st.e } });
    }

    if (d.action === 'waNotify') {
      const title = String(d.title || '').trim(), text = String(d.text || '').trim();
      if (!title || !text) return out_({ ok: true });
      if (/^(whatsapp|واتساب)/i.test(title) || /\d+\s*(new messages|رسائل جديدة|رسالة جديدة)/i.test(text)) return out_({ ok: true });   // إشعارات التجميع
      if (isGoneC_(cid_(me[0], title, text))) return out_({ ok: true });   // رسالة حُذفت قبل قليل: لا تعود
      const sh = msgs_(), n = sh.getLastRow() - 1;
      const recent = n > 0 ? sh.getRange(Math.max(2, n - 98), 1, Math.min(n, 100), COLS).getValues() : [];
      if (recent.some(r => r[9] === me[0] && r[6] !== DEL && dec_(r[2]) === title && dec_(r[5]) === text)) return out_({ ok: true });   // منع التكرار
      const wid = Utilities.getUuid();
      sh.appendRow([wid, new Date(), enc_(title), '', '', enc_(text), 'جديدة', '', 'واتساب', me[0], '']);
      touch_(me[0]); queueMsgPush_(me[0], wid, 1);
      return out_({ ok: true });
    }

    if (d.action === 'mailIn') {
      const regEmail = String(me[3] || '').trim().toLowerCase();
      const senderEmail = String(d.em || '').trim().toLowerCase();
      const bad = mailGate_(me, senderEmail);
      if (bad) return out_(bad);
      mailIn_(me, d.items, senderEmail);
      if (Array.isArray(d.items) && d.items.length) touch_(me[0]);
      PropertiesService.getScriptProperties().setProperty('ML_' + me[0], String(Date.now()));
      setMailStamp_(me, senderEmail);
      return out_({ ok: true, expected: regEmail });
    }

    // ---- عدة بريد في حساب واحد: القائمة · إضافة · حذف ----
    if (d.action === 'mailList') {
      const reg = String(me[3] || '').trim().toLowerCase(), st = mailStamps_(me[0]);
      if (!st[reg]) st[reg] = Number(PropertiesService.getScriptProperties().getProperty('ML_' + me[0]) || 0);   // قبل التحديث كانت العلامة واحدة للبريد الأساسي
      return out_({ ok: true, reg: reg, extra: xmails_(me[0]), xm: xmMap_(me[0]), stamps: st, max: XM_MAX });
    }
    if (d.action === 'mailAdd') {
      const em = String(d.email || '').trim().toLowerCase(), cur = xmails_(me[0]);
      if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(em)) return out_({ ok: false, error: 'يرجى إدخال بريد إلكتروني صحيح.' });
      if (em === String(me[3] || '').trim().toLowerCase()) return out_({ ok: false, error: 'هذا هو بريد حسابك الأساسي، وهو مرتبط أصلًا.' });
      if (cur.indexOf(em) >= 0) return out_({ ok: false, error: 'هذا البريد مضاف مسبقًا.' });
      if (cur.length >= XM_MAX) return out_({ ok: false, error: 'وصلتِ للحد الأقصى (' + XM_MAX + ' بريد إضافي).' });
      cur.push(em); setXmails_(me[0], cur);
      return out_({ ok: true, extra: cur, xm: xmMap_(me[0]) });
    }
    if (d.action === 'mailDel') {   // يزيل البريد من القائمة فقط، وتبقى رسائله السابقة في الصندوق
      const em = String(d.email || '').trim().toLowerCase(), cur = xmails_(me[0]).filter(x => x !== em);
      setXmails_(me[0], cur);
      const st = mailStamps_(me[0]); if (st[em]) { delete st[em]; PropertiesService.getScriptProperties().setProperty('MLX_' + me[0], JSON.stringify(st)); }
      return out_({ ok: true, extra: cur, xm: xmMap_(me[0]) });
    }

    if (d.action === 'addManual') {
      if (!d.name) return out_({ ok: false, error: 'الاسم مطلوب.' });
      msgs_().appendRow([Utilities.getUuid(), new Date(), enc_(String(d.name).slice(0, 200)), enc_(norm_(d.phone)), '', enc_(String(d.message || '').slice(0, 5000)), 'جديدة', '', 'واتساب', me[0], '']);
      return out_(Object.assign({ ok: true }, tOut_(touch_(me[0]))));
    }

    // ---- جلب محادثة واحدة (لفتحها من التذكير) ----
    if (d.action === 'msgOne') {
      const f = findRow_(msgs_(), String(d.id || ''), me);
      return f ? out_({ ok: true, row: rowOut_(f.vals, cmOf_(me[0])) }) : out_({ ok: false, error: 'الرسالة غير موجودة.' });
    }

    // ---- تنبيهات الجوال ----
    if (d.action === 'pushSub') {
      const e = String((d.sub && d.sub.endpoint) || d.endpoint || '');
      if (!/^https:\/\//.test(e) || e.length > 700) return out_({ ok: false, error: 'اشتراك غير صالح.' });
      const mine = subs_(me[0]);
      if (!mine.some(s => s.e === e)) {   // جهاز جديد لهذا الحساب: يُفصل عن أي حساب آخر سُجّل به سابقًا (دخلت منه مستخدمة أخرى)
        dropEndpointElsewhere_(e, me[0]);
      }
      const md = d.mode === 'all' ? 'all' : d.mode === 'rem' ? 'rem' : '', old = mine.find(s => s.e === e), mode = md || (old && old.m) || 'rem';   // الافتراضي: التذكيرات فقط
      const a = mine.filter(s => s.e !== e); a.push({ e: e, t: Date.now(), m: mode });
      setSubs_(me[0], a.slice(-5));
      return out_({ ok: true, mode: mode });
    }
    if (d.action === 'pushMode') {   // تغيير نوع التنبيهات لهذا الجهاز: all = جميع الرسائل والتذكيرات · rem = التذكيرات فقط
      const e = String(d.endpoint || ''), mode = d.mode === 'all' ? 'all' : 'rem', mine = subs_(me[0]);
      if (!mine.some(s => s.e === e)) return out_({ ok: false, error: 'هذا الجهاز غير مفعّل للتنبيهات.' });
      setSubs_(me[0], mine.map(s => s.e === e ? { e: s.e, t: s.t, m: mode } : s));
      return out_({ ok: true, mode: mode });
    }
    if (d.action === 'pushUnsub') { setSubs_(me[0], subs_(me[0]).filter(s => s.e !== String(d.endpoint || ''))); return out_({ ok: true }); }
    if (d.action === 'pushTest') {
      PropertiesService.getScriptProperties().setProperty('PT_' + me[0], String(Date.now()));
      const n = subs_(me[0]).length; if (!n) return out_({ ok: false, error: 'لا يوجد جهاز مفعّل.' });
      const okN = pushAll_(me[0], {});
      return out_(okN ? { ok: true, sent: okN } : { ok: false, error: 'تعذّر الإرسال. تأكدي من تشغيل installPushTrigger ومنح الصلاحيات ثم نشر إصدار جديد.' });
    }
    if (d.action === 'remDue') {   // يستدعيها الـ Service Worker عند وصول إشعار
      const sh = rems_(), n = sh.getLastRow() - 1, now = Date.now(), rows = [];
      if (n > 0) sh.getRange(2, 1, n, RCOLS).getValues().forEach(r => { if (r[2] === me[0] && r[4] !== 'مكتمل' && Number(r[14]) > now - 180000) rows.push(r); });
      const pt = Number(PropertiesService.getScriptProperties().getProperty('PT_' + me[0]) || 0);
      let msg = null;   // رسائل جديدة وصلت قبل لحظات (للأجهزة المفعّل عليها «جميع الرسائل» فقط). لا يُرسل نص الرسالة، بل الاسم والمصدر
      if (d.mode === 'all') {
        let pn = null; try { pn = JSON.parse(PropertiesService.getScriptProperties().getProperty('PN_' + me[0]) || 'null'); } catch (e) {}
        if (pn && now - Number(pn.t) < 180000) {
          msg = { n: Number(pn.n) || 1, id: String(pn.id || '') };
          if (msg.n === 1 && msg.id) { const f = findRow_(msgs_(), msg.id, me); if (f) { msg.name = dec_(f.vals[2]); msg.source = f.vals[8] || ''; } }
        }
      }
      return out_({ ok: true, rows: rows.slice(0, 5).map(remOut_), test: now - pt < 180000, msg: msg });
    }

    // ---- التذكيرات والمتابعات ----
    if (d.action === 'remList') {
      // كل التذكيرات المعلّقة + آخر 100 مكتملة (ويُفكّ تشفير المعروض فقط)
      const rcBefore = remChOf_(me[0]), sh = rems_(), n = sh.getLastRow() - 1, pend = [], done = [];
      if (n > 0) sh.getRange(2, 1, n, RCOLS).getValues().forEach(r => { if (r[2] === me[0]) (r[4] === 'مكتمل' ? done : pend).push(r); });
      pend.sort((a, b) => (Number(a[3]) || 0) - (Number(b[3]) || 0));
      done.sort((a, b) => (Number(b[12]) || 0) - (Number(a[12]) || 0));
      return out_({ ok: true, rows: pend.slice(0, 500).concat(done.slice(0, 100)).map(remOut_), doneTotal: done.length, rc: rcBefore });
    }
    if (d.action === 'remAdd') {
      const title = String(d.title || '').trim().slice(0, 200), due = Number(d.due);
      if (!title) return out_({ ok: false, error: 'عنوان التذكير مطلوب.' });
      if (!dueOk_(due)) return out_({ ok: false, error: 'موعد التذكير غير صحيح.' });
      let name = String(d.name || '').trim().slice(0, 200), phone = norm_(d.phone), email = '', source = '', msgId = '';
      if (d.msgId) {   // بيانات الشخص تُؤخذ من الرسالة نفسها في الخادم (ولا تُقبل إلا رسالة تخص هذه المستخدمة)
        const f = findRow_(msgs_(), String(d.msgId), me);
        if (!f) return out_({ ok: false, error: 'المحادثة غير موجودة.' });
        msgId = String(f.vals[0]); name = dec_(f.vals[2]); phone = dec_(f.vals[3]); email = dec_(f.vals[4]); source = f.vals[8] || 'النموذج';
      }
      const row = [Utilities.getUuid(), new Date(), me[0], due, 'معلّق', enc_(title), enc_(String(d.note || '').slice(0, 2000)), msgId, enc_(name), enc_(phone), enc_(email), source, ''];
      rems_().appendRow(row);
      const rcN = rtouch_(me[0]);
      return out_({ ok: true, rem: remOut_(row), rc: rcN, rp: LASTRP_ });
    }
    if (d.action === 'remUpdate') {
      const sh = rems_(), f = findRem_(sh, String(d.id || ''), me);
      if (!f) return out_({ ok: false, error: 'التذكير غير موجود.' });
      const row = f.vals;
      if (d.title !== undefined) { const t = String(d.title).trim().slice(0, 200); if (!t) return out_({ ok: false, error: 'عنوان التذكير مطلوب.' }); row[5] = enc_(t); }
      if (d.note !== undefined) row[6] = enc_(String(d.note).slice(0, 2000));
      if (d.due !== undefined) { if (!dueOk_(d.due)) return out_({ ok: false, error: 'موعد التذكير غير صحيح.' }); row[3] = Number(d.due); }
      if (d.done !== undefined) { row[4] = d.done ? 'مكتمل' : 'معلّق'; row[12] = d.done ? Date.now() : ''; }
      if (!row[7]) {   // التذكير اليدوي فقط يمكن تعديل بيانات الشخص فيه
        if (d.name !== undefined) row[8] = enc_(String(d.name).trim().slice(0, 200));
        if (d.phone !== undefined) row[9] = enc_(norm_(d.phone));
      }
      sh.getRange(f.row, 1, 1, RCOLS).setValues([row]);
      const rcN = rtouch_(me[0]);
      return out_({ ok: true, rc: rcN, rp: LASTRP_ });
    }
    if (d.action === 'remDelete') {
      const sh = rems_(), f = findRem_(sh, String(d.id || ''), me);
      if (f) sh.deleteRow(f.row);
      const rcN = rtouch_(me[0]);
      return out_({ ok: true, rc: rcN, rp: LASTRP_ });
    }

    if (d.action === 'list') {
      // يُرجع أحدث رسائل العرض المطلوب فقط (الافتراضي 100) مع أعداد الحالات كاملة، ويفك تشفير المعروض فقط
      if (d.archive) return listArchive_(me, d);   // عرض الرسائل المؤرشفة (للقراءة والحذف فقط)
      const first = allUsers_()[0][0], chBefore = chOf_(me[0]);   // العلامة تُقرأ قبل الصفوف: لو تغيّر شيء أثناء القراءة يُعاد التحميل في الفحص التالي ولا يضيع تحديث
      const sh = msgs_(), wantStarred = !!(d.starred || d.archived), limit = Math.min(Math.max(Number(d.limit) || 100, 1), 1000);
      cleanDeleted_(sh);
      let starredCount = 0;
      const mine = [], counts = {}, tc = {}, tm = tagMap_(me[0]), cm = cmOf_(me[0]), wantTag = d.tag ? String(d.tag) : '';
      if (sh.getLastRow() >= 2) {
        sh.getRange(2, 1, sh.getLastRow() - 1, COLS).getValues().forEach(r => {
          if ((r[9] || first) !== me[0] || r[6] === DEL) return;       // الرسائل القديمة بلا مالكة تعود لأول حساب
          const isStar = r[10] === 'نعم';                              // عمود «نعم» القديم (الأرشيف) صار يعني: مميزة بنجمة
          if (isStar) starredCount++;
          counts[r[6]] = (counts[r[6]] || 0) + 1;
          (tm[r[0]] || []).forEach(t => { tc[t] = (tc[t] || 0) + 1; });
          if (wantTag ? (tm[r[0]] || []).indexOf(wantTag) >= 0 : (!wantStarred || isStar)) mine.push(r);
        });
      }
      const ord = new Map(mine.map((r, i) => [r, i]));
      mine.sort((a, b) => (new Date(b[1]).getTime() || 0) - (new Date(a[1]).getTime() || 0) || ord.get(b) - ord.get(a));   // الأحدث أولًا
      return out_({ ok: true, v: VERSION, rows: mine.slice(0, limit).map(r => { const o = rowOut_(r, cm); o.tags = tm[r[0]] || []; return o; }), starredCount, counts, tl: tagList_(me[0]), tc, total: mine.length, archDays: ARCHIVE_DAYS, archKeep: ARCHIVE_KEEP_DAYS, archWarn: archWarn_(me[0]), ch: chBefore, mail: Number(PropertiesService.getScriptProperties().getProperty('ML_' + me[0]) || 0), xm: xmMap_(me[0]) });
    }

    // ---- تحميل الرسائل المؤرشفة (صفحات) ----
    if (d.action === 'archPage') {
      const all = archMine_(me), off = Math.max(0, Number(d.offset) || 0), lim = Math.min(Math.max(Number(d.limit) || 200, 1), 300);
      return out_({ ok: true, total: all.length, rows: (function (cm) { return all.slice(off, off + lim).map(r => archOut_(r, cm)); })(cmOf_(me[0])) });
    }

    // ---- حذف رسالة مؤرشفة نهائيًا ----
    if (d.action === 'archDelete') {
      const first = allUsers_()[0][0];
      for (const id of archIds_()) {
        try {
          const ash = SpreadsheetApp.openById(id).getSheetByName('الأرشيف');
          if (!ash || ash.getLastRow() < 2) continue;
          const vals = ash.getRange(2, 1, ash.getLastRow() - 1, COLS).getValues();
          const i = vals.findIndex(r => r[0] === d.id && (r[9] || first) === me[0]);
          if (i >= 0) { ash.deleteRow(i + 2); setArchWarn_(me[0], archWarnCalc_(archMine_(me))); stampBump_('AR_' + me[0]); return out_({ ok: true }); }
        } catch (e) {}
      }
      return out_({ ok: false, error: 'الرسالة غير موجودة.' });
    }

    if (d.action === 'update') {
      const sh = msgs_(), f = findRow_(sh, d.id, me);
      if (!f) return out_({ ok: false, error: 'الرسالة غير موجودة.' });
      if (d.status !== undefined && STATUSES_.indexOf(d.status) < 0) return out_({ ok: false, error: 'حالة غير صحيحة.' });
      if (d.status !== undefined) sh.getRange(f.row, 7).setValue(d.status);
      if (d.note !== undefined) sh.getRange(f.row, 8).setValue(enc_(String(d.note).slice(0, 2000)));
      const st = d.starred !== undefined ? d.starred : d.archived;
      if (st !== undefined) sh.getRange(f.row, 11).setValue(st ? 'نعم' : '');
      return out_(Object.assign({ ok: true }, tOut_(touch_(me[0]))));
    }

    if (d.action === 'tagSet') {   // يضبط تصنيفات رسالة واحدة
      const f = findRow_(msgs_(), String(d.id || ''), me);
      if (!f) return out_({ ok: false, error: 'الرسالة غير موجودة.' });
      const list = tagList_(me[0]), id = String(f.vals[0]);
      const tags = (Array.isArray(d.tags) ? d.tags : []).map(tagName_).filter((t, i, a) => t && a.indexOf(t) === i && list.indexOf(t) >= 0).slice(0, 12);
      const sh = tagSh_(), n = sh.getLastRow(), v = n >= 2 ? sh.getRange(2, 1, n - 1, 3).getValues() : [];
      const i = v.findIndex(r => r[0] === me[0] && String(r[1]) === id);
      if (i >= 0) { if (tags.length) sh.getRange(i + 2, 3).setValue(tags.join('|')); else sh.deleteRow(i + 2); }
      else if (tags.length) sh.appendRow([me[0], id, tags.join('|')]);
      return out_(Object.assign({ ok: true, tags }, tOut_(touch_(me[0]))));
    }
    if (d.action === 'tagSave') {   // حفظ قائمة التصنيفات (إضافة/تعديل اسم/حذف) وتطبيق ذلك على الرسائل
      const list = (Array.isArray(d.list) ? d.list : []).map(tagName_).filter((t, i, a) => t && a.indexOf(t) === i).slice(0, 30);
      const ren = d.renames && typeof d.renames === 'object' ? d.renames : {};
      const sh = tagSh_(), n = sh.getLastRow();
      if (n >= 2) {
        const rg = sh.getRange(2, 1, n - 1, 3), v = rg.getValues();
        v.forEach(r => {
          if (r[0] !== me[0]) return;
          r[2] = String(r[2]).split('|').filter(Boolean).map(t => ren[t] !== undefined ? tagName_(ren[t]) : t).filter((t, i, x) => list.indexOf(t) >= 0 && x.indexOf(t) === i).join('|');
        });
        rg.setValues(v);
      }
      PropertiesService.getScriptProperties().setProperty('TL_' + me[0], JSON.stringify(list));
      return out_(Object.assign({ ok: true, list }, tOut_(touch_(me[0]))));
    }

    // ---- أسماء جهات الاتصال: استيراد من ملف (vcf / csv) يُقرأ في المتصفح، ولا يصل للخادم إلا الاسم والرقم ----
    if (d.action === 'contactsInfo') return out_({ ok: true, count: Number(PropertiesService.getScriptProperties().getProperty('CN_' + me[0]) || 0) });
    if (d.action === 'contactsImport') {   // يخدم الاستيراد من ملف، والإضافة اليدوية (عنصر واحد)
      ctMigrate_();
      const items = Array.isArray(d.items) ? d.items.slice(0, 1500) : [];
      const map = ctLoad_(me[0]); let upd = 0, add = 0, full = false, cnt = Object.keys(map).length;
      items.forEach(it => {
        const k = pk_(it && it.p), name = String((it && it.n) || '').replace(/\s+/g, ' ').trim().slice(0, 80);
        if (!k || !name) return;
        if (map[k] !== undefined) { map[k] = enc_(name); upd++; return; }
        if (cnt + add >= CT_MAX) { full = true; return; }
        map[k] = enc_(name); add++;
      });
      if (add || upd) ctSave_(me[0], map);
      const total = cnt + add;
      PropertiesService.getScriptProperties().setProperty('CN_' + me[0], String(total)); cmDrop_(me[0]);
      return out_(Object.assign({ ok: true, added: add, updated: upd, total, full, max: CT_MAX }, tOut_(touch_(me[0]))));
    }
    if (d.action === 'contactsClear') {
      ctMigrate_();
      ctSave_(me[0], {});
      PropertiesService.getScriptProperties().deleteProperty('CN_' + me[0]); cmDrop_(me[0]);
      return out_(Object.assign({ ok: true }, tOut_(touch_(me[0]))));
    }

    if (d.action === 'delete') {
      const sh = msgs_(), f = findRow_(sh, d.id, me);
      if (!f) return out_({ ok: false, error: 'الرسالة غير موجودة.' });
      buryRows_([f.vals], me[0]); sh.deleteRow(f.row);          // حذف الصف كاملًا من الشيت، بلا أي أثر نصي
      return out_(Object.assign({ ok: true }, tOut_(touch_(me[0]))));
    }
    if (d.action === 'bulk') {
      // إجراء جماعي على رسائل محددة: status (تم الرد...) | star (تمييز/إزالة) | delete
      const ids = (Array.isArray(d.ids) ? d.ids : []).map(String).slice(0, 1000), set = new Set(ids);
      if (!set.size) return out_({ ok: true, count: 0 });
      if (['status', 'star', 'delete'].indexOf(d.op) < 0) return out_({ ok: false, error: 'إجراء غير صحيح.' });
      if (d.op === 'status' && STATUSES_.indexOf(d.value) < 0) return out_({ ok: false, error: 'حالة غير صحيحة.' });
      const sh = msgs_();
      if (sh.getLastRow() < 2) return out_({ ok: true, count: 0 });
      const first = allUsers_()[0][0], hit = [];
      sh.getRange(2, 1, sh.getLastRow() - 1, COLS).getValues().forEach((r, i) => {
        if ((r[9] || first) === me[0] && set.has(String(r[0]))) hit.push({ row: i + 2, vals: r });
      });
      if (d.op === 'delete') {
        if (hit.length) { buryRows_(hit.map(h => h.vals), me[0]); hit.slice().reverse().forEach(h => sh.deleteRow(h.row)); }
      } else {
        hit.forEach(h => d.op === 'status' ? sh.getRange(h.row, 7).setValue(d.value) : sh.getRange(h.row, 11).setValue(d.value ? 'نعم' : ''));
      }
      return out_(Object.assign({ ok: true, count: hit.length }, hit.length ? tOut_(touch_(me[0])) : {}));
    }
    if (d.action === 'deleteReplied') {
      const sh = msgs_();
      if (sh.getLastRow() < 2) return out_({ ok: true, deleted: 0 });
      const first = allUsers_()[0][0], ids = [], rows = [];
      sh.getRange(2, 1, sh.getLastRow() - 1, COLS).getValues().forEach((r, i) => {
        if ((r[9] || first) !== me[0] || r[6] !== 'تم الرد' || r[10] === 'نعم') return;
        ids.push(r); rows.push(i + 2);
      });
      let tt = {};
      if (ids.length) { buryRows_(ids, me[0]); rows.reverse().forEach(x => sh.deleteRow(x)); tt = tOut_(touch_(me[0])); }
      return out_(Object.assign({ ok: true, deleted: ids.length }, tt));
    }
    return out_({ ok: false, error: 'طلب غير معروف.' });
  } finally { if (needLock) lock.releaseLock(); }
}

// بريد المستخدمة: يصل من سكربت تشغّله هي في حسابها (Gmail) فلا يُقرأ بريد أي حساب آخر
function mailIn_(me, items, em) {
  items = Array.isArray(items) ? items.slice(0, 50) : [];
  if (!items.length) return;
  em = String(em || '').trim().toLowerCase();
  const pre = (em && em !== String(me[3] || '').trim().toLowerCase()) ? mcode_(em) + '.' : '';   // بريد إضافي: بادئة قصيرة تمنع تعارض معرّفات المحادثات بين البريدين                                        // لا شيء لمعالجته: لا نقرأ الشيت أصلًا
  const sh = msgs_(), n = sh.getLastRow() - 1;
  const idCol = n > 0 ? sh.getRange(2, 1, n, 1).getValues() : [];   // عمود المعرّفات فقط (أسرع بكثير من قراءة كل الأعمدة)
  const index = {};
  idCol.forEach((r, i) => { index[r[0]] = i; });
  items.forEach(it => {
    if (!it || !it.id) return;
    const id = 'mail_' + me[0] + '_' + pre + String(it.id).slice(0, 40);
    if (isGone_(id)) return;
    const when = it.date ? new Date(Number(it.date)) : new Date();
    const text = (String(it.subject || '') + '\n' + String(it.body || '')).slice(0, 1000);
    if (id in index) {
      const i = index[id], row = sh.getRange(i + 2, 1, 1, COLS).getValues()[0];   // نقرأ الصف المطلوب فقط
      if (row[9] !== me[0] || row[6] === DEL) return;
      if (it.fromMe) { if (AUTO_REPLIED && row[6] !== 'تم الرد') sh.getRange(i + 2, 7).setValue('تم الرد'); }
      else if ((row[6] === 'تم الرد' || row[10] === 'نعم') && when > new Date(row[1])) {   // رسالة جديدة بعد ردّك أو بعد الأرشفة
        sh.getRange(i + 2, 7).setValue('جديدة');
        sh.getRange(i + 2, 2).setValue(when);
        sh.getRange(i + 2, 6).setValue(enc_(text));
        sh.getRange(i + 2, 11).setValue('');
        queueMsgPush_(me[0], id, 1);
      }
      return;
    }
    if (it.fromMe) return;
    const from = String(it.from || '').slice(0, 300);
    const name = from.replace(/<.*>/, '').replace(/"/g, '').trim() || from;
    const mail = (from.match(/<(.+?)>/) || [])[1] || from;
    sh.appendRow([id, when, enc_(name), '', enc_(mail), enc_(text), 'جديدة', '', 'البريد', me[0], '']);
    queueMsgPush_(me[0], id, 1);
  });
}

function handleWhatsApp_(d, key) {
  const owner = key ? userByKey_(key) : null;          // الرابط الخاص بكل حساب يحمل مفتاحه (?k=...)
  if (!owner) return;
  const sh = msgs_();
  let ids = null;
  (d.entry || []).forEach(entry => (entry.changes || []).forEach(ch => {
    const v = ch.value || {};

    (v.messages || []).forEach(m => {
      if (!ids) { const last = sh.getLastRow(), from = Math.max(2, last - 1999); ids = last > 1 ? sh.getRange(from, 1, last - from + 1, 1).getValues().flat() : []; }   // آخر 2000 صف تكفي لمنع التكرار، وتُقرأ مرة واحدة لكل طلب
      if (ids.indexOf(m.id) >= 0 || isGone_(m.id)) return;
      ids.push(m.id);
      const c = (v.contacts || []).find(x => x.wa_id === m.from);
      const name = (c && c.profile && c.profile.name) || m.from;
      let text = m.type === 'text' ? m.text.body : m.type === 'button' ? m.button.text : '[رسالة من نوع: ' + m.type + ']';
      const ts = m.timestamp ? new Date(Number(m.timestamp) * 1000) : new Date();
      const line = String((v.metadata && v.metadata.display_phone_number) || '').replace(/\D/g, '');   // رقم الواتساب المستلِم (إن أرسله المزوّد)
      sh.appendRow([m.id, ts, enc_(name), enc_(m.from), line ? enc_(line) : '', enc_(text), 'جديدة', '', 'واتساب', owner[0], '']);
      queueMsgPush_(owner[0], m.id, 1);
    });

    (v.message_echoes || []).forEach(m => {
      const to = norm_(m.to);
      if (!AUTO_REPLIED || !to || sh.getLastRow() < 2) return;
      sh.getRange(2, 1, sh.getLastRow() - 1, COLS).getValues().forEach((r, i) => {
        if (r[8] === 'واتساب' && r[9] === owner[0] && r[6] !== 'تم الرد' && r[6] !== DEL && norm_(dec_(r[3])) === to) sh.getRange(i + 2, 7).setValue('تم الرد');
      });
    });
  }));
  touch_(owner[0]);
}

// الإشعار يُرسل دائمًا إلى البريد المسجّل لصاحبة الصندوق فقط، ولا تُرسل نسخة إلى أي بريد آخر.
// الردود لا تعود إلى بريد حساب النشر: تذهب إلى بريد الزائر إن وُجد، وإلا يُرسل الإشعار بلا خاصية الرد.
function notify_(to, name, phone, email, message, source) {
  if (source !== 'النموذج') return;   // لا إشعارات بريد لرسائل الواتساب
  to = String(to || '').trim();
  if (to.indexOf('@') < 1) return;
  const opt = { name: 'صندوق الرسائل' };
  const reply = String(email || '').trim();
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(reply)) opt.replyTo = reply; else opt.noReply = true;
  try {
    MailApp.sendEmail(to, 'رسالة جديدة (' + source + ') من ' + name,
      'الاسم: ' + name + '\nالجوال: ' + (phone || '-') + '\nالبريد: ' + (email || '-') + '\n\n' + message, opt);
  } catch (err) { Logger.log('تعذّر إرسال إشعار البريد: ' + err); }
}


// ===== سجل منع العودة =====
// عند الحذف يُمسح الصف كاملًا من الشيت، وتُحفظ بصمة مقتطعة (Hash) لمعرّف الرسالة فقط في خصائص السكربت (ليس في الشيت).
// السجل مقسّم بالأيام، فلا يمتلئ ولا يُمسح بعضه ببعض مهما كثر الحذف (كان سابقًا سقفه 450 بصمة لكل المستخدمات معًا).
// معرّفات الرسائل تُحفظ 9 أيام (Meta قد تعيد الإرسال حتى 7 أيام)، وبصمات نص إشعارات الجوال 4 أيام.
const TOMB_DAYS = 9, TOMBC_DAYS = 4;
function tb_(id) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'tb:' + id)).slice(0, 8); }
function day_() { return Math.floor(Date.now() / 86400000); }
let TS_ = {};   // ذاكرة داخل التنفيذ الواحد
function tombSet_(pre, days) {
  const k = pre + days;
  if (TS_[k]) return TS_[k];
  const P = PropertiesService.getScriptProperties(), set = {}, d0 = day_(), all = P.getProperties();   // طلب واحد بدل عشرات القراءات
  for (let d = d0; d > d0 - days; d--) for (let n = 0; ; n++) {
    const v = all[pre + d + '.' + n]; if (v == null) break;
    for (let i = 0; i + 8 <= v.length; i += 8) set[v.substr(i, 8)] = 1;
  }
  try {   // السجل القديم (قبل هذا الإصدار) يبقى معتمدًا حتى لا يعود ما حُذف قريبًا
    JSON.parse(all[pre === 'T' ? 'TOMB' : 'TOMBC'] || '[]').forEach(x => { set[String(x).slice(0, 8)] = 1; });
  } catch (e) {}
  return (TS_[k] = set);
}
function addTombs_(hs, pre, days) {
  const P = PropertiesService.getScriptProperties(), d = day_(), set = tombSet_(pre, days);
  let n = 0, cur = '';
  while (true) { cur = P.getProperty(pre + d + '.' + n) || ''; if (cur.length + 8 <= 8000) break; n++; }   // الخاصية الواحدة تتسع لنحو 1000 بصمة
  hs.forEach(h => {
    set[h] = 1;
    if (cur.length + 8 > 8000) { P.setProperty(pre + d + '.' + n, cur); n++; cur = ''; }
    cur += h;
  });
  P.setProperty(pre + d + '.' + n, cur);
  for (let od = d - days - 2; od <= d - days; od++) for (let m = 0; P.getProperty(pre + od + '.' + m) != null; m++) P.deleteProperty(pre + od + '.' + m);   // تنظيف الأيام المنتهية
}
function isGone_(id) { return !!tombSet_('T', TOMB_DAYS)[tb_(id)]; }
function bury_(ids) { if (ids.length) addTombs_(ids.map(tb_), 'T', TOMB_DAYS); }
// إشعارات الواتساب القادمة من تطبيق الجوال ليس لها معرّف ثابت، فنمنع عودتها بحسب (المالكة + المرسل + النص).
function cid_(owner, name, text) { return owner + '|' + name + '|' + text; }
function isGoneC_(c) { return !!tombSet_('C', TOMBC_DAYS)[tb_(c)]; }
function buryRows_(rows, owner) {   // rows: صفوف الشيت المحذوفة (مصفوفات)
  bury_(rows.map(r => r[0]));
  const c = rows.filter(r => r[8] === 'واتساب').map(r => cid_(owner, dec_(r[2]), dec_(r[5])));
  if (c.length) addTombs_(c.map(tb_), 'C', TOMBC_DAYS);
}
// تنظيف الصفوف القديمة المكتوب فيها «محذوفة»: تُحذف نهائيًا من الشيت
function cleanDeleted_(sh) {
  const P = PropertiesService.getScriptProperties(); if (P.getProperty('CLEAN1')) return;   // تنظيف لمرة واحدة فقط
  const n = sh.getLastRow() - 1; if (n < 1) return;
  const gone = [], rows = [];
  sh.getRange(2, 1, n, 7).getValues().forEach((r, i) => { if (r[6] === DEL) { gone.push(r[0]); rows.push(i + 2); } });
  if (gone.length) { bury_(gone); rows.reverse().forEach(x => sh.deleteRow(x)); }
  P.setProperty('CLEAN1', '1');
}

// ===== كلمة المرور =====
function sendMail_(to, subject, body) {
  try { MailApp.sendEmail(to, subject, body, { name: 'صندوق الرسائل', noReply: true }); } catch (err) { Logger.log('تعذّر إرسال البريد: ' + err); }
}
// تغيير بيانات التواصل (الجوال/البريد): الرسائل والتذكيرات مرتبطة بمعرّف الحساب (العمود الأول) لا بالجوال ولا بالبريد، فلا يضيع منها شيء.
function setContact_(u, col, val) {
  const i = allUsers_().findIndex(r => r[0] === u[0]); if (i < 0) return false;
  users_().getRange(i + 2, col).setValue(val); dropUsers_(); return true;
}
// فحص كلمة المرور الحالية مع حدّ للمحاولات (5 كل 15 دقيقة). يعيد نص الخطأ أو '' عند النجاح
function pwCheck_(me, pw) {
  const c = CacheService.getScriptCache(), k = 'pf_' + me[0], t = Number(c.get(k) || 0);
  if (t >= 5) return 'محاولات كثيرة، يرجى المحاولة بعد 15 دقيقة.';
  if (hash_(String(pw || ''), me[5]) !== me[4]) { c.put(k, String(t + 1), 900); return 'كلمة المرور الحالية غير صحيحة.'; }
  c.remove(k); return '';
}
function setPw_(u, pw) {
  const i = allUsers_().findIndex(r => r[0] === u[0]); if (i < 0) return;
  const salt = Utilities.getUuid();
  users_().getRange(i + 2, 5, 1, 2).setValues([[hash_(pw, salt), salt]]); dropUsers_();
}

// ===== تشفير الرسائل القديمة (شغّليها مرة واحدة فقط بعد تحديث الكود) =====
function migrateEncrypt() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = msgs_(), n = sh.getLastRow() - 1;
    if (n < 1) { Logger.log('لا توجد رسائل لتشفيرها.'); return; }
    const rng = sh.getRange(2, 1, n, COLS), vals = rng.getValues();
    let done = 0;
    vals.forEach(r => {
      [2, 3, 4, 5, 7].forEach(c => {
        const v = String(r[c] == null ? '' : r[c]);
        if (v && v.indexOf('enc1:') !== 0) { r[c] = enc_(v); done++; }
      });
    });
    rng.setValues(vals);
    Logger.log('تم تشفير ' + done + ' خانة.');
  } finally { lock.releaseLock(); }
}


// ===== استقبال الواتساب من Whapi.Cloud (ربط بمسح QR) =====
function handleWhapi_(token, d) {
  const me = userByKey_(token);
  if (!me) return;
  const sh = msgs_();
  (d.messages || []).forEach(m => {
    const chat = String(m.chat_id || '');
    if (chat.indexOf('@s.whatsapp.net') < 0) return;                 // المحادثات الفردية فقط
    const phone = chat.split('@')[0];
    const n = sh.getLastRow() - 1;
    const vals = n > 0 ? sh.getRange(2, 1, n, COLS).getValues() : [];

    if (m.from_me) {                                                 // ردّك من الجوال: تُعلَّم المحادثة «تم الرد»
      if (AUTO_REPLIED) vals.forEach((r, i) => {
        if (r[9] === me[0] && r[8] === 'واتساب' && r[6] !== 'تم الرد' && r[6] !== DEL && norm_(dec_(r[3])) === phone) sh.getRange(i + 2, 7).setValue('تم الرد');
      });
      return;
    }
    if (vals.some(r => r[0] === m.id) || isGone_(m.id)) return;                       // منع التكرار
    const text = m.type === 'text' ? ((m.text && m.text.body) || '') : '[رسالة من نوع: ' + m.type + ']';
    const when = m.timestamp ? new Date(Number(m.timestamp) * 1000) : new Date();
    sh.appendRow([m.id, when, enc_(m.from_name || phone), enc_(phone), '', enc_(text), 'جديدة', '', 'واتساب', me[0], '']);
    queueMsgPush_(me[0], m.id, 1);
  });
  touch_(me[0]);
}
// ===== للمسؤولة: إعادة تعيين كلمة مرور أي مستخدمة بدون بريد =====
// غيّري القيمتين ثم اختاري adminResetPassword وشغّليها من المحرر، ثم امسحي كلمة المرور من الكود.
function adminResetPassword() {
  const IDENT = 'ضعي-هنا-البريد-أو-الجوال', NEW_PASSWORD = 'ضعي-هنا-كلمة-مرور-جديدة';
  const idf = IDENT.trim().toLowerCase(), n = norm_(idf);
  const u = allUsers_().find(r => String(r[3]).toLowerCase() === idf || (n && norm_(r[2]) === n));
  if (!u) { Logger.log('لا يوجد حساب بهذه البيانات.'); return; }
  if (NEW_PASSWORD.length < 8) { Logger.log('كلمة المرور لا تقل عن 8 أحرف.'); return; }
  setPw_(u, NEW_PASSWORD); endSessions_(u[0]);
  Logger.log('تم تعيين كلمة مرور جديدة للحساب: ' + u[1] + '. يمكنها الدخول بها الآن.');
}

function diag() {
  Logger.log('الرصيد اليومي المتبقي: ' + MailApp.getRemainingDailyQuota());
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'تجربة', 'وصلت الرسالة');
}


// ===== الأرشفة التلقائية: تحافظ على سرعة الموقع مهما كثرت الرسائل =====
// الرسائل الأقدم من ARCHIVE_DAYS يومًا (وغير المميّزة بنجمة) تُنقل تلقائيًا كل يوم إلى ملف أرشيف منفصل
// (بنفس التشفير، وبلا حد المليون خلية للملف الرئيسي)، فيبقى شيت الرسائل صغيرًا وسريعًا.
// لا تظهر الرسائل المؤرشفة في الموقع. المميّزة بنجمة تبقى دائمًا.
// تشغيل مرة واحدة فقط من المحرر: installArchiveTrigger  (ثم امنحي الصلاحيات)
const ARCHIVE_DAYS = 90, ARCHIVE_MAX_ROWS = 800000;
const ARCHIVE_KEEP_DAYS = 30, ARCHIVE_WARN_DAYS = 7, REM_KEEP_DAYS = 30, ARCH_COLS = COLS + 1;   // بقاء الأرشيف / مدة التنبيه قبل الحذف / بقاء التذكيرات المكتملة

function archSheet_(need) {
  const P = PropertiesService.getScriptProperties();
  let id = P.getProperty('ARCH_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  let sh = ss && ss.getSheetByName('الأرشيف');
  if (sh && sh.getLastRow() + need > ARCHIVE_MAX_ROWS) { ss = null; sh = null; }   // امتلأ ملف الأرشيف → ملف جديد
  if (!sh) {
    ss = SpreadsheetApp.create('أرشيف صندوق الرسائل - ' + Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy-MM-dd'));
    sh = ss.getSheets()[0]; sh.setName('الأرشيف');
    sh.appendRow(msgs_().getRange(1, 1, 1, COLS).getValues()[0].concat(['تاريخ الأرشفة'])); sh.setFrozenRows(1);
    P.setProperty('ARCH_ID', ss.getId());
    P.setProperty('ARCH_ALL', (P.getProperty('ARCH_ALL') ? P.getProperty('ARCH_ALL') + ',' : '') + ss.getId());   // سجل بكل ملفات الأرشيف
  }
  return sh;
}

function archiveOld() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    [moveOld_, purgeArchive_, purgeReminders_].forEach(f => { try { f(); } catch (e) { Logger.log(f.name + ': ' + e); } });
    touchAll_();   // الرسائل والتذكيرات والأرشيف تغيّرت للجميع
  } finally { lock.releaseLock(); }
}
function moveOld_() {
  {
    const sh = msgs_(), n = sh.getLastRow() - 1;
    if (n < 1) return;
    const vals = sh.getRange(2, 1, n, COLS).getValues(), cutoff = Date.now() - ARCHIVE_DAYS * 86400000;
    const move = [], keep = [];
    vals.forEach(r => {
      const t = new Date(r[1]).getTime();
      (t && t < cutoff && r[10] !== 'نعم') ? move.push(r) : keep.push(r);
    });
    if (!move.length) { Logger.log('لا توجد رسائل للأرشفة.'); return; }
    const ar = archSheet_(move.length);
    const stamp = Date.now();
    ar.getRange(ar.getLastRow() + 1, 1, move.length, ARCH_COLS).setValues(move.map(r => r.concat([stamp])));   // أولًا نكتب في الأرشيف، وبعدها فقط نحذف من الأصل
    sh.getRange(2, 1, n, COLS).clearContent();
    if (keep.length) sh.getRange(2, 1, keep.length, COLS).setValues(keep);
    if (n > keep.length && sh.getMaxRows() - (keep.length + 1) > 1) sh.deleteRows(keep.length + 2, Math.min(n - keep.length, sh.getMaxRows() - (keep.length + 1)));
    Logger.log('تمت أرشفة ' + move.length + ' رسالة، وبقي ' + keep.length + ' في الصندوق.');
  }
}

// ===== مدة بقاء الأرشيف والتذكيرات المكتملة =====
// الرسائل تبقى في الأرشيف ARCHIVE_KEEP_DAYS يومًا من تاريخ نقلها إليه ثم تُحذف نهائيًا، وقبل ذلك بـ ARCHIVE_WARN_DAYS أيام
// يظهر للمستخدمة تنبيه مع خيار تحميل رسائلها. والتذكيرات المكتملة تُحذف بعد REM_KEEP_DAYS يومًا من إكمالها.
// يعمل كل ذلك ضمن الأرشفة اليومية archiveOld (الساعة 3 فجرًا) دون مشغّل إضافي.
function purgeArchive_() {
  const now = Date.now(), life = ARCHIVE_KEEP_DAYS * 86400000, warnMs = ARCHIVE_WARN_DAYS * 86400000, users = allUsers_(), first = users[0][0], warn = {};
  archIds_().forEach(id => {
    try {
      const sh = SpreadsheetApp.openById(id).getSheetByName('الأرشيف'); if (!sh) return;
      if (!sh.getRange(1, ARCH_COLS).getValue()) sh.getRange(1, ARCH_COLS).setValue('تاريخ الأرشفة');
      const n = sh.getLastRow() - 1; if (n < 1) return;
      const vals = sh.getRange(2, 1, n, ARCH_COLS).getValues(), keep = []; let stamped = false;
      vals.forEach(r => {
        let t = Number(r[COLS]);
        if (!t) { t = now; r[COLS] = t; stamped = true; }   // رسائل أُرشفت قبل هذه الميزة: تبدأ مدتها من الآن
        if (now - t >= life) return;                       // انتهت مدتها → تُحذف
        keep.push(r);
        const exp = t + life;
        if (exp - now <= warnMs) { const o = r[9] || first, w = warn[o] || (warn[o] = { n: 0, at: exp }); w.n++; if (exp < w.at) w.at = exp; }
      });
      if (keep.length === n && !stamped) return;
      sh.getRange(2, 1, n, ARCH_COLS).clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, ARCH_COLS).setValues(keep);
      if (n > keep.length && sh.getMaxRows() - (keep.length + 1) > 1) sh.deleteRows(keep.length + 2, Math.min(n - keep.length, sh.getMaxRows() - (keep.length + 1)));
      Logger.log('حُذفت ' + (n - keep.length) + ' رسالة منتهية من الأرشيف.');
    } catch (e) { Logger.log('purgeArchive_ ' + id + ': ' + e); }
  });
  const P = PropertiesService.getScriptProperties();
  users.forEach(u => { const w = warn[u[0]]; if (w) P.setProperty('AW_' + u[0], JSON.stringify(w)); else P.deleteProperty('AW_' + u[0]); });
}
function purgeReminders_() {
  const sh = rems_(), n = sh.getLastRow() - 1; if (n < 1) return;
  const vals = sh.getRange(2, 1, n, 5).getValues(), cut = Date.now() - REM_KEEP_DAYS * 86400000, extra = sh.getRange(2, 13, n, 1).getValues(), del = [];
  vals.forEach((r, i) => { if (r[4] === 'مكتمل') { const t = Number(extra[i][0]) || Number(r[3]) || 0; if (t && t < cut) del.push(i + 2); } });
  del.reverse().forEach(row => sh.deleteRow(row));   // من الأسفل حتى لا تتغير أرقام الصفوف
  if (del.length) Logger.log('حُذف ' + del.length + ' تذكير مكتمل قديم.');
}
function archWarn_(uid) {
  try { const w = JSON.parse(PropertiesService.getScriptProperties().getProperty('AW_' + uid) || 'null'); return w && w.at > Date.now() ? w : null; } catch (e) { return null; }
}
// رسائل هذه المستخدمة فقط من كل ملفات الأرشيف (خام)، الأحدث أولًا
function archMine_(me) {
  const first = allUsers_()[0][0], mine = [];
  archIds_().forEach(id => {
    try {
      const ash = SpreadsheetApp.openById(id).getSheetByName('الأرشيف');
      if (ash && ash.getLastRow() >= 2) ash.getRange(2, 1, ash.getLastRow() - 1, ARCH_COLS).getValues().forEach(r => { if ((r[9] || first) === me[0]) mine.push(r); });
    } catch (e) {}
  });
  mine.sort((a, b) => (new Date(b[1]).getTime() || 0) - (new Date(a[1]).getTime() || 0));
  return mine;
}
// تنبيه «ستُحذف قريبًا» يُحسب من الرسائل الموجودة فعلًا في الأرشيف (فيزول فور حذفها أو تحميلها وحذفها)
function archWarnCalc_(rows) {
  const now = Date.now(), life = ARCHIVE_KEEP_DAYS * 86400000, warnMs = ARCHIVE_WARN_DAYS * 86400000; let n = 0, at = 0;
  rows.forEach(r => { const t = Number(r[COLS]); if (!t) return; const exp = t + life; if (exp - now <= warnMs) { n++; if (!at || exp < at) at = exp; } });
  return n ? { n: n, at: at } : null;
}
function setArchWarn_(uid, w) { const P = PropertiesService.getScriptProperties(); if (w) P.setProperty('AW_' + uid, JSON.stringify(w)); else P.deleteProperty('AW_' + uid); }
function archOut_(r, cm) { const o = rowOut_(r, cm), t = Number(r[COLS]); o.exp = t ? t + ARCHIVE_KEEP_DAYS * 86400000 : 0; return o; }

function installArchiveTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'archiveOld') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('archiveOld').timeBased().everyDays(1).atHour(3).create();
  Logger.log('تم ضبط الأرشفة اليومية (الساعة 3 فجرًا). يمكنك تشغيل archiveOld الآن للتجربة.');
}


function archIds_() { return (PropertiesService.getScriptProperties().getProperty('ARCH_ALL') || '').split(',').filter(Boolean); }
function listArchive_(me, d) {
  const arBefore = arOf_(me[0]), limit = Math.min(Math.max(Number(d.limit) || 100, 1), 1000), mine = archMine_(me);
  return out_({ ok: true, v: VERSION, archive: true, ar: arBefore, archDays: ARCHIVE_DAYS, archKeep: ARCHIVE_KEEP_DAYS, archWarn: (function () { const w = archWarnCalc_(mine); setArchWarn_(me[0], w); return w; })(), rows: (function (cm) { return mine.slice(0, limit).map(r => archOut_(r, cm)); })(cmOf_(me[0])), total: mine.length });
}
