/**
 * «نفتح مع الفجر» — الخادم الخلفي للتسجيلات (Google Apps Script)
 *
 * يعمل مع جدول Google: كل تسجيل جديد يُضاف صفًا في ورقة «التسجيلات».
 * - غيّر خانة «الحالة» إلى «معتمد» ليظهر المحل في الدليل على الموقع.
 * - إن طلب المسجّل الشعار، يُرسل إليه تلقائيًا من بريدك مع ملفات الشعار.
 * - يصلك بريد تنبيه بكل تسجيل جديد (يمكن إيقافه من الإعدادات أدناه).
 */

// ===== الإعدادات =====
const SITE_URL = 'https://maalfajr.ly/';           // عنوان الموقع، وينتهي بـ /
const AUTO_APPROVE = false;            // true: يظهر المحل في الدليل فور تسجيله دون مراجعة
const NOTIFY_OWNER = true;             // true: يصلك بريد عند كل تسجيل جديد
const SENDER_NAME = 'حملة نفتح مع الفجر';
const SHEET_ID = '1xICVjzeLxRnRuYX69dAZzem_ZOTriNyhjwbtBzq5osk'; // جدول «تسجيلات نفتح مع الفجر»
const GOOGLE_CLIENT_ID = '526809233707-n2grp1r8lovqul9eci8cul4cm7nopbtr.apps.googleusercontent.com'; // معرّف «الدخول بحساب قوقل» من Google Cloud (ليس سرًّا)

// ===== لا حاجة لتعديل ما يلي =====
const SHEET = 'التسجيلات';
const STATUS = { pending: 'قيد المراجعة', approved: 'معتمد', rejected: 'مرفوض' };
const HEAD = ['تاريخ التسجيل', 'الحالة', 'اسم المحل أو الجهة', 'النشاط', 'المدينة', 'الحي',
  'وقت الفتح', 'خط العرض', 'خط الطول', 'اسم المسؤول أو المُدخل', 'البريد الإلكتروني', 'الهاتف',
  'طلب الشعار بالبريد', 'أُرسل الشعار', 'أيام العمل', 'وصف المكان أو ملاحظات', 'المصدر', 'رابط الخريطة', 'يُذكر اسمه ضمن المساهمين',
  'المعرّف', 'حساب المُضيف', 'أُبلغ بالاعتماد'];
const DAYS = ['السبت', 'الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة'];
const COL = { status: 2, sent: 14 };

/** شغّل هذه الدالة مرة واحدة بعد لصق الكود لتجهيز الجدول ومنح الصلاحيات. */
function setup() {
  const sh = sheet_();
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#0f1638').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList([STATUS.pending, STATUS.approved, STATUS.rejected], true).build();
  sh.getRange(2, COL.status, 2000, 1).setDataValidation(rule);
  sh.getRange(2, 7, 2000, 1).setNumberFormat('@');   // وقت الفتح نصًا
  sh.getRange(2, 12, 2000, 1).setNumberFormat('@');  // الهاتف نصًا
  sh.setColumnWidths(1, HEAD.length, 140);
  // يطلب صلاحية الإرسال وجلب الملفات مسبقًا
  MailApp.getRemainingDailyQuota();
  UrlFetchApp.fetch(SITE_URL + 'favicon.png', { muteHttpExceptions: true });
}

/** طلبات القراءة: الدليل، وتعليقات محل، وإحصاءات المحلات، وقائمة المساهمين. */
function doGet(e) {
  const p = (e && e.parameter) || {}, a = p.action || 'list';
  try { dailyIfDue_(); } catch (err) {}
  try { notifyApprovals_(); } catch (err) {}
  if (a === 'social') return json_(socialFor_(String(p.shop || '').slice(0, 20)));
  if (a === 'stats') return json_(shopStats_());
  if (a === 'top') return json_(leaderboard_());
  return json_(listShops_());
}

/** قائمة المحلات المعتمدة للدليل (بيانات عامة فقط، بلا بريد أو هاتف). */
function listShops_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('shops');
  if (hit) return JSON.parse(hit);
  const sh = sheet_();
  const rows = sh.getDataRange().getValues().slice(1);
  ensureShopIds_(sh, rows);
  fillCoords_(sh, rows, 3);
  const by = {};
  rows_(accSheet_()).forEach(a => { if (a[8] === ACC_STATUS.active && a[7] !== 'لا' && a[2]) by[a[0]] = String(a[2]); });
  const shops = rows.filter(r => r[1] === STATUS.approved && r[2]).map(r => ({
    id: String(r[19] || ''), by: by[r[20]] || '', n: String(r[2]), c: String(r[3]), city: String(r[4]), a: String(r[5]),
    t: /24\s*ساع|مدار الساعة|24\/7/.test(r[6]) ? '24h' : /الفجر/.test(r[6]) ? 'fajr' : ((String(r[6]).match(/\d{2}:\d{2}/) || [''])[0]),
    lat: num_(r[7]), lng: num_(r[8]),
    days: String(r[14] || ''), note: String(r[15] || ''), src: r[16] === 'اقتراح زائر' ? 's' : (r[16] === 'صاحب المحل' ? 'o' : ''), m: mapUrl_(r[17])
  }));
  const out = { ok: true, shops: shops };
  cache.put('shops', JSON.stringify(out), 120); // يتحدّث الدليل خلال دقيقتين من أي تعديل
  return out;
}

/** استقبال تسجيل جديد من الموقع. */
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'invalid' }); }
  if (ACCOUNT_KINDS.indexOf(d.kind) >= 0) return json_(handleAccount_(d)); // الحسابات: يحميها الدخول بقوقل لا Turnstile
  if (d.website) return json_({ ok: true }); // حقل فخ للبرامج الآلية
  if (tooFast_(d)) return json_({ ok: true }); // نموذج عُبّئ أسرع من أي إنسان
  if (!turnstileOk_(d.ts)) return json_({ ok: false, error: 'captcha' }); // تحقق Cloudflare Turnstile
  if (d.kind === 'contact') return handleContact_(d);

  // يضيف المحل صاحبه أو زبون يعرفه، بالنموذج نفسه
  const role = d.role === 'visitor' ? 'visitor' : 'owner';
  const name = txt_(d.n, 120);
  let email = txt_(d.email, 120);
  const okEmail = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email);
  if (!okEmail) email = '';
  if (email && fakeEmail_(email)) return json_({ ok: false, error: 'email' }); // بريد وهمي أو نطاقه غير موجود
  const phone = txt_(d.phone, 30), okPhone = String(phone).replace(/\D/g, '').length >= 7;
  if (!name || (!okEmail && !okPhone)) return json_({ ok: false, error: 'invalid' });
  const contactKey = (email || String(phone).replace(/\D/g, '')).toLowerCase();

  let lat = Number(d.lat), lng = Number(d.lng);
  let hasLoc = d.lat !== '' && d.lat != null && isFinite(lat) && isFinite(lng) && Math.abs(lat) <= 90 && Math.abs(lng) <= 180;
  const mapLink = mapUrl_(d.map);
  if (!hasLoc && mapLink) {
    const p = coordsFromMapUrl_(mapLink, d.city);
    if (p) { lat = p.lat; lng = p.lng; hasLoc = true; }
  }
  const time = d.t === '24h' ? 'مفتوح 24 ساعة' : d.t === 'fajr' ? 'بعد صلاة الفجر مباشرة' : (/^\d{2}:\d{2}$/.test(d.t) ? 'الساعة ' + d.t : 'بعد صلاة الفجر مباشرة');
  const wants = role === 'owner' && d.wantsLogo === true && !!email;
  const dayList = String(d.days || '').split(/[،,]\s*/).map(x => x.trim()).filter(x => DAYS.indexOf(x) >= 0);
  const days = d.days === 'كل يوم' || dayList.length === 7 ? 'كل يوم' : dayList.join('، ');

  const acc = d.tok ? accRow_(uidFromToken_(d.tok)) : null; // إن كان المُضيف داخلًا بحسابه تُنسب إليه الإضافة
  const uid = acc && acc.status === ACC_STATUS.active ? acc.id : '';

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let rowNo, sameEmail = false, sid = '';
  try {
    const sh = sheet_();
    // منع التكرار: نفس وسيلة التواصل ونفس الاسم خلال آخر 24 ساعة
    const last = sh.getLastRow();
    let recent = [];
    if (last > 1) {
      const start = Math.max(2, last - 199);
      recent = sh.getRange(start, 1, last - start + 1, 21).getValues()
        .filter(r => ((String(r[10]).toLowerCase() || String(r[11]).replace(/\D/g, '')) === contactKey) && (new Date() - new Date(r[0])) < 864e5);
      const dup = recent.find(r => String(r[2]) === name);
      if (dup) return json_({ ok: true, duplicate: true, mine: !!uid && dup[20] === uid, claim: !uid && !dup[20] && dup[19] ? claimTok_(String(dup[19])) : '' });
    }
    sameEmail = !!email && recent.some(r => String(r[10]).toLowerCase() === email.toLowerCase());
    if (!bump_('reg', LIMITS.regs)) return json_({ ok: false, error: 'busy' });
    ensureRegHead_(sh);
    sh.appendRow([new Date(), AUTO_APPROVE ? STATUS.approved : STATUS.pending, safe_(name), safe_(txt_(d.c, 40)),
      safe_(txt_(d.city, 40)), safe_(txt_(d.a, 80)), time, hasLoc ? lat : '', hasLoc ? lng : '',
      safe_(txt_(d.person, 80)), safe_(email), phone ? "'" + phone : '', wants ? 'نعم' : 'لا', '',
      days, safe_(txt_(d.note, 160)), role === 'visitor' ? 'اقتراح زائر' : 'صاحب المحل', mapLink,
      d.credit === true ? 'نعم' : 'لا', sid = newId_('s', 6, shopIds_(sh)), uid]);
    rowNo = sh.getLastRow();
  } finally {
    lock.releaseLock();
  }

  let logo = '';
  if (wants) {
    if (sameEmail) { logo = 'dup'; sheet_().getRange(rowNo, COL.sent).setValue('أُرسل لهذا البريد اليوم'); }
    else if (canMail_('logo', LIMITS.logos)) {
      try { sendLogo_(email, name); sheet_().getRange(rowNo, COL.sent).setValue('نعم'); logo = 'sent'; }
      catch (err) { sheet_().getRange(rowNo, COL.sent).setValue('تعذّر: ' + err.message); logo = 'later'; }
    } else { logo = 'later'; sheet_().getRange(rowNo, COL.sent).setValue('مؤجَّل'); }
  }
  if (NOTIFY_OWNER && canMail_('owner', LIMITS.owner)) {
    try {
      MailApp.sendEmail({
        to: Session.getEffectiveUser().getEmail(), name: SENDER_NAME,
        subject: (role === 'visitor' ? 'اقتراح محل جديد: ' : 'تسجيل جديد من صاحب محل: ') + name,
        htmlBody: '<div dir="rtl" style="font-family:Tahoma,sans-serif;font-size:15px">' +
          '<p>' + (role === 'visitor' ? 'اقترح زائرٌ' : 'سجّل صاحبُ المحل') + ' <b>' + esc_(name) + '</b> (' + esc_(txt_(d.city, 40)) + ').</p>' +
          '<p>افتح الجدول وغيّر «الحالة» إلى «معتمد» ليظهر في الدليل:</p>' +
          '<p><a href="' + SpreadsheetApp.openById(SHEET_ID).getUrl() + '">فتح جدول التسجيلات</a></p></div>'
      });
    } catch (err) {}
  }
  if (uid) bust_('points', 'top');
  return json_({ ok: true, logo: logo, mine: !!uid, claim: uid ? '' : claimTok_(sid) });
}

/** إرسال الشعار إلى المسجّل مع الملفات مرفقة. */
function sendLogo_(to, shopName) {
  const files = ['dl/sticker-round-4000.png', 'dl/logo-black-4000.png', 'dl/logo-white-4000.png', 'dl/logo-a4.pdf'];
  const attachments = files.map(f => UrlFetchApp.fetch(SITE_URL + f).getBlob().setName('naftah-ma-alfajr-' + f.split('/')[1]));
  const html =
    '<div dir="rtl" style="font-family:Tahoma,sans-serif;font-size:16px;line-height:1.8;color:#12152b">' +
    '<p>السلام عليكم ورحمة الله،</p>' +
    '<p>جزاكم الله خيرًا على انضمام <b>' + esc_(shopName) + '</b> إلى حملة «نفتح مع الفجر».</p>' +
    '<p>تجدون في المرفقات شعار الحملة بجودة عالية:</p>' +
    '<ul><li>ملصق دائري للباب أو الزجاج (يُنصح بقطر 15 إلى 20 سم).</li>' +
    '<li>الشعار الأسود للواجهات الفاتحة، والأبيض للواجهات الداكنة واللوحات المضيئة.</li>' +
    '<li>ورقة A4 جاهزة للطباعة.</li></ul>' +
    '<p>وللمطابع واللوحات الكبيرة: <a href="' + SITE_URL + 'dl/logo-black.svg">ملف SVG المتجه</a>.</p>' +
    '<p>سيظهر محلكم في الدليل بعد مراجعة البيانات: <a href="' + SITE_URL + '#find">' + SITE_URL + '</a></p>' +
    '<p>«اللهم بارك لأمتي في بكورها»</p>' +
    '<p>فريق حملة نفتح مع الفجر</p></div>';
  MailApp.sendEmail({ to: to, subject: 'شعار حملة «نفتح مع الفجر»', htmlBody: html, name: SENDER_NAME, attachments: attachments });
}

/** يرسل الشعار لكل من طلبه ولم يصله بعد (مثلًا بعد تجاوز حد الإرسال اليومي). شغّلها من المحرر. */
function resendPendingLogos() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const rows = sh.getRange(2, 1, last - 1, HEAD.length).getValues();
  const done = new Set(rows.filter(v => v[13] === 'نعم').map(v => String(v[10]).toLowerCase()));
  for (let i = 0; i < rows.length; i++) {
    const v = rows[i], em = String(v[10]).toLowerCase(), st = String(v[13]);
    if (v[12] !== 'نعم' || !em || v[1] === STATUS.rejected || !(st === 'مؤجَّل' || /^تعذّر/.test(st))) continue;
    if (done.has(em)) { sh.getRange(i + 2, COL.sent).setValue('أُرسل سابقًا لهذا البريد'); continue; }
    if (!canMail_('logo', LIMITS.logos)) break;
    try { sendLogo_(v[10], v[2]); sh.getRange(i + 2, COL.sent).setValue('نعم'); done.add(em); }
    catch (err) { sh.getRange(i + 2, COL.sent).setValue('تعذّر: ' + err.message); }
  }
}

// ===== ركن التواصل =====
const CONTACT_SHEET = 'التواصل';
const CONTACT_HEAD = ['التاريخ', 'النوع', 'الاسم', 'وسيلة التواصل', 'المحل أو الجهة المعنية', 'الرسالة', 'الحالة'];
const CONTACT_TYPES = ['اقتراح أو فكرة', 'مساهمة أو تطوير', 'إبلاغ عن معلومة غير صحيحة', 'اقتراح محل يفتح مع الفجر', 'تعديل أو حذف بيانات محلي', 'أخرى'];

function contactSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(CONTACT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONTACT_SHEET);
    sh.getRange(1, 1, 1, CONTACT_HEAD.length).setValues([CONTACT_HEAD]).setFontWeight('bold').setBackground('#0f1638').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(['جديد', 'قيد المتابعة', 'تمت المعالجة'], true).build();
    sh.getRange(2, 7, 2000, 1).setDataValidation(rule);
    sh.setColumnWidths(1, 5, 150);
    sh.setColumnWidth(6, 420);
  }
  return sh;
}

/** رسالة من صفحة «تواصل معنا»: تُحفظ في ورقة «التواصل» ويصلك بها بريد. */
function handleContact_(d) {
  const msg = String(d.message == null ? '' : d.message).trim().slice(0, 2000);
  if (!msg) return json_({ ok: false, error: 'invalid' });
  const type = CONTACT_TYPES.indexOf(d.type) >= 0 ? d.type : 'أخرى';
  const name = txt_(d.name, 80), reach = txt_(d.reach, 120), shop = txt_(d.shop, 120);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!bump_('contact', LIMITS.contacts)) return json_({ ok: false, error: 'busy' });
    contactSheet_().appendRow([new Date(), type, safe_(name), safe_(reach), safe_(shop), safe_(msg), 'جديد']);
  } finally {
    lock.releaseLock();
  }
  if (NOTIFY_OWNER && canMail_('owner', LIMITS.owner)) {
    try {
      const mail = {
        to: Session.getEffectiveUser().getEmail(), name: SENDER_NAME,
        subject: 'رسالة جديدة (' + type + ') — نفتح مع الفجر',
        htmlBody: '<div dir="rtl" style="font-family:Tahoma,sans-serif;font-size:15px;line-height:1.8">' +
          '<p><b>' + esc_(type) + '</b></p>' + (shop ? '<p>المحل أو الجهة: ' + esc_(shop) + '</p>' : '') +
          '<p style="white-space:pre-wrap">' + esc_(msg) + '</p>' +
          '<p>من: ' + esc_(name || '—') + ' · ' + esc_(reach || 'لم يترك وسيلة تواصل') + '</p>' +
          '<p><a href="' + SpreadsheetApp.openById(SHEET_ID).getUrl() + '">فتح الجدول</a></p></div>'
      };
      if (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(reach)) mail.replyTo = reach;
      MailApp.sendEmail(mail);
    } catch (err) {}
  }
  return json_({ ok: true });
}

// ===== حدود الاستخدام (حماية من الإساءة) =====
// حصة البريد في حساب قوقل المجاني 100 مستلم في اليوم، فنقسمها: الشعار 40، تنبيهاتك 15، والملخص اليومي، ونُبقي 10 احتياطًا.
const LIMITS = { regs: 80, contacts: 80, logos: 40, owner: 15, notify: 25, reserve: 10, minFillMs: 1500 };
function today_() { return Utilities.formatDate(new Date(), 'Africa/Tripoli', 'yyyy-MM-dd'); }
/** عدّاد يومي: يزيد ويرجع true ما دام تحت الحد. */
function bump_(key, max) {
  const props = PropertiesService.getScriptProperties();
  const k = 'n_' + key + '_' + today_();
  const n = Number(props.getProperty(k) || 0);
  if (n >= max) return false;
  props.setProperty(k, String(n + 1));
  return true;
}
/** هل نرسل بريدًا من هذا النوع الآن؟ */
function canMail_(kind, max) {
  try { if (MailApp.getRemainingDailyQuota() <= LIMITS.reserve) return false; } catch (err) {}
  return bump_('mail_' + kind, max);
}
/**
 * تحقق Cloudflare Turnstile. يعمل فقط بعد حفظ المفتاح السري في
 * إعدادات المشروع ← Script Properties باسم TURNSTILE_SECRET (لا يُكتب المفتاح في الشيفرة أبدًا).
 */
function turnstileOk_(token) {
  const secret = PropertiesService.getScriptProperties().getProperty('TURNSTILE_SECRET');
  if (!secret) return true;
  if (!token) return false;
  try {
    const res = UrlFetchApp.fetch('https://challenges.cloudflare.com/turnstile/v0/siteverify', {
      method: 'post', muteHttpExceptions: true,
      payload: { secret: secret, response: String(token).slice(0, 2048) }
    });
    if (res.getResponseCode() >= 500) return true; // Cloudflare نفسه متعطل: لا نوقف التسجيلات، والحدود اليومية تحمينا
    const j = JSON.parse(res.getContentText());
    return j.success === true && (!j.hostname || /(^|\.)maalfajr\.ly$/.test(j.hostname));
  } catch (err) { return true; }
}
/** النموذج أُرسل بعد أقل من ثانية ونصف من بدء تعبئته: برنامج آلي لا إنسان. */
function tooFast_(d) { return d.ft != null && !(Number(d.ft) >= LIMITS.minFillMs); }

/** مهمة يومية بلا مشغّلات: تعمل مع أول طلب للدليل بعد السابعة صباحًا بتوقيت ليبيا. */
function dailyIfDue_() {
  const props = PropertiesService.getScriptProperties(), day = today_();
  if (props.getProperty('daily') === day) return;
  if (Number(Utilities.formatDate(new Date(), 'Africa/Tripoli', 'H')) < 7) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return;
  try {
    if (props.getProperty('daily') === day) return;
    props.setProperty('daily', day);
  } finally { lock.releaseLock(); }
  try { resendPendingLogos(); } catch (err) {}
  try { sendDigest_(); } catch (err) {}
  try { cleanCounters_(); } catch (err) {}
}
/** ملخص يومي واحد بما ينتظر المراجعة، بدل أن تفوتك التنبيهات بعد نفاد حصتها. */
function sendDigest_() {
  const pend = sheet_().getDataRange().getValues().slice(1).filter(r => r[1] === STATUS.pending && r[2]);
  const msgs = contactSheet_().getDataRange().getValues().slice(1).filter(r => r[6] === 'جديد');
  const day = Date.now() - 864e5;
  const coms = comSheet_().getDataRange().getValues().slice(1).filter(r => r[0] && new Date(r[1]).getTime() > day);
  const hid = coms.filter(r => r[7] === COM_STATUS.hidden);
  if (!pend.length && !msgs.length && !hid.length) return;
  if (!canMail_('digest', 2)) return;
  const list = a => '<ul>' + a.slice(0, 25).map(x => '<li>' + esc_(x) + '</li>').join('') +
    (a.length > 25 ? '<li>و' + (a.length - 25) + ' غيرها</li>' : '') + '</ul>';
  let html = '<div dir="rtl" style="font-family:Tahoma,sans-serif;font-size:15px;line-height:1.8">';
  if (pend.length) html += '<p><b>تسجيلات تنتظر المراجعة: ' + pend.length + '</b></p>' + list(pend.map(r => r[2] + ' (' + r[4] + ')'));
  if (msgs.length) html += '<p><b>رسائل جديدة: ' + msgs.length + '</b></p>' + list(msgs.map(r => r[1] + (r[4] ? ': ' + r[4] : '')));
  if (coms.length) html += '<p>تعليقات جديدة في آخر يوم: ' + coms.length + '</p>';
  if (hid.length) html += '<p><b>تعليقات أُخفيت بعد بلاغات الزوار: ' + hid.length + '</b> (راجعها في ورقة «التعليقات»: أعدها «منشور» أو اجعلها «محذوف»)</p>' + list(hid.map(r => r[2] + ': ' + String(r[6]).slice(0, 80)));
  html += '<p><a href="' + SpreadsheetApp.openById(SHEET_ID).getUrl() + '">فتح الجدول</a></p></div>';
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), name: SENDER_NAME,
    subject: 'ملخص اليوم — نفتح مع الفجر: ' + pend.length + ' تسجيل و' + msgs.length + ' رسالة', htmlBody: html });
}
function cleanCounters_() {
  const props = PropertiesService.getScriptProperties(), keep = new Date(Date.now() - 3 * 864e5);
  Object.keys(props.getProperties()).forEach(k => {
    const m = k.match(/^n_.+_(\d{4}-\d{2}-\d{2})$/);
    if (m && new Date(m[1]) < keep) props.deleteProperty(k);
  });
}

// ===== أدوات مساعدة =====
let SS_ = null;
function ss_() { return SS_ || (SS_ = SpreadsheetApp.openById(SHEET_ID)); }
function sheet_() {
  const ss = ss_();
  return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function txt_(v, n) { return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n); }
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
/**
 * يملأ خطَّي العرض والطول آليًا لكل صف فيه «رابط الخريطة» وخانتا الإحداثيات فارغتان.
 * يُستدعى من doGet (كل دقيقتين على الأكثر)، ويمكن تشغيله يدويًا من المحرر: fillCoordsNow
 */
function fillCoords_(sh, rows, max) {
  const cache = CacheService.getScriptCache();
  let done = 0;
  for (let i = 0; i < rows.length && done < max; i++) {
    const r = rows[i], link = mapUrl_(r[17]);
    if (!link || (num_(r[7]) !== '' && num_(r[8]) !== '')) continue;
    if (cache.get('nomap:' + link)) continue;
    done++;
    let p = null;
    try { p = coordsFromMapUrl_(link, r[4]); } catch (err) { p = null; }
    if (!p) { cache.put('nomap:' + link, '1', 21600); continue; } // لا نعيد المحاولة قبل 6 ساعات
    sh.getRange(i + 2, 8, 1, 2).setValues([[p.lat, p.lng]]);
    r[7] = p.lat; r[8] = p.lng;
  }
}
function fillCoordsNow() {
  const sh = sheet_();
  fillCoords_(sh, sh.getDataRange().getValues().slice(1), 50);
  CacheService.getScriptCache().remove('shops');
}

/**
 * يستخرج الإحداثيات من رابط خرائط قوقل:
 * 1) من الرابط نفسه إن كان كاملًا، 2) وإلا يتبع تحويلات الرابط المختصر خطوة خطوة ويقرأ الرابط الكامل،
 * 3) وإلا يقرأ صفحة المكان نفسها، 4) وإلا يبحث عن اسم المكان الوارد في الرابط قرب مدينته.
 */
function coordsFromMapUrl_(url, city) {
  const ref = CITY_LL[String(city || '')] || CITY_LL['طرابلس'];
  const inLibya = p => p && p.lat > 19 && p.lat < 34 && p.lng > 9 && p.lng < 26 ? p : null;
  let u = String(url || '').trim(), place = '';
  for (let hop = 0; hop < 5 && /^https:\/\//i.test(u); hop++) {
    const p = inLibya(parseCoords_(u)) || inLibya(plusCodeIn_(u, ref));
    if (p) return p;
    place = placeName_(u) || place;
    const res = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true,
      headers: { 'Accept-Language': 'ar,en' } });
    const code = res.getResponseCode(), h = res.getHeaders();
    const loc = h.Location || h.location;
    if (code >= 300 && code < 400 && loc) { u = loc; continue; }
    if (code === 200) { const q = inLibya(parseCoords_(res.getContentText().slice(0, 500000))); if (q) return q; }
    break;
  }
  return place ? lookupPlace_(place, city, ref) : null;
}

/** اسم المكان من رابط مثل /maps/place/FIFTY+CAFE,+Unnamed+Road,+Tripoli/data=… أو ?q=اسم المكان */
function placeName_(u) {
  const m = String(u).match(/\/maps\/place\/([^\/@?]+)/) || String(u).match(/[?&]q=([^&]+)/);
  if (!m) return '';
  let t = m[1];
  try { t = decodeURIComponent(t.replace(/\+/g, ' ')); } catch (err) { t = t.replace(/\+/g, ' '); }
  t = t.replace(/Unnamed Road|طريق بدون اسم|طريق غير مسمى/gi, '').replace(/\s*,\s*(,\s*)+/g, ', ').replace(/^[\s,،]+|[\s,،]+$/g, '').trim();
  if (!t || /^-?\d{1,2}\.\d+\s*,\s*-?\d{1,3}\.\d+$/.test(t)) return ''; // إحداثيات لا اسم
  return t.slice(0, 120);
}

/** يجد إحداثيات مكان باسمه، ولا يقبل إلا نتيجة لمنشأة قريبة من مدينة المحل (خلال 80 كم). */
function lookupPlace_(place, city, ref) {
  const known = !!CITY_LL[String(city || '')];
  const near = p => p && p.lat > 19 && p.lat < 34 && p.lng > 9 && p.lng < 26 && (!known || kmBetween_(p, ref) <= 80) ? p : null;
  const q = place + (city && place.indexOf(city) < 0 ? '، ' + city : '') + '، ليبيا';
  try { // 1) خدمة الخرائط المدمجة في Apps Script (رسمية ومجانية)
    const g = Maps.newGeocoder().setRegion('ly').geocode(q);
    for (const r of (g.results || [])) {
      if (!(r.types || []).some(t => /establishment|point_of_interest|premise/.test(t))) continue;
      const p = near({ lat: r.geometry.location.lat, lng: r.geometry.location.lng });
      if (p) return p;
    }
  } catch (err) {}
  try { // 2) بحث خرائط قوقل: نأخذ أكثر زوج إحداثيات تكرارًا قرب المدينة
    const t = UrlFetchApp.fetch('https://www.google.com/search?tbm=map&hl=ar&gl=ly&q=' + encodeURIComponent(q),
      { muteHttpExceptions: true, headers: { 'Accept-Language': 'ar,en' } }).getContentText().slice(0, 300000);
    const count = {};
    (t.match(/\b(?:19|2\d|3[0-3])\.\d{4,},(?:9|1\d|2[0-5])\.\d{4,}\b/g) || []).forEach(k => {
      const a = k.split(','), p = near({ lat: Number(a[0]), lng: Number(a[1]) });
      if (p) count[k] = (count[k] || 0) + 1;
    });
    const best = Object.keys(count).sort((a, b) => count[b] - count[a])[0];
    if (best) { const a = best.split(','); return { lat: Number(a[0]), lng: Number(a[1]) }; }
  } catch (err) {}
  return null;
}
function kmBetween_(p, ll) {
  const R = 6371, toR = Math.PI / 180, dLat = (p.lat - ll[0]) * toR, dLng = (p.lng - ll[1]) * toR;
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(ll[0] * toR) * Math.cos(p.lat * toR) * Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}

/**
 * يكشف البريد الوهمي: نطاقات الأمثلة والبريد المؤقت، والأسماء العبثية، والنطاقات التي لا تستقبل بريدًا أصلًا.
 * (لا يكشف صندوقًا غير موجود في نطاق صحيح مثل gmail.com؛ هذا لا يُعرف إلا بالإرسال.)
 */
const FAKE_DOMAINS = /^(example\.(com|net|org)|test\.com|domain\.com|email\.test|mailinator\.com|yopmail\.com|guerrillamail\.(com|net)|sharklasers\.com|10minutemail\.com|tempmail\.(com|net)|temp-mail\.org|trashmail\.com|fakeinbox\.com|dispostable\.com|getnada\.com)$/i;
const BIG_MAIL = /^(gmail|googlemail|hotmail|outlook|live|msn|yahoo|ymail|icloud|me|aol|protonmail|proton|yandex|zoho|gmx|mail)\.(com|me|net)$/i; // معروفة، لا داعي لفحص نطاقها
function fakeEmail_(email) {
  const at = email.lastIndexOf('@'), local = email.slice(0, at).toLowerCase(), dom = email.slice(at + 1).toLowerCase();
  if (FAKE_DOMAINS.test(dom) || /\.(test|example|invalid|localhost|local)$/.test(dom)) return true;
  if (/^(test|testing|asdf+|qwert?y?|aaa+|abc|abcd|xxx+|x|a|no|none|noemail|nomail|null|fake|123+|1234+)$/.test(local)) return true;
  if (/^(gmail|googlemail)\.com$/.test(dom) && local.split('+')[0].replace(/\./g, '').length < 6) return true; // حساب Gmail لا يقل عن 6 أحرف
  if (BIG_MAIL.test(dom)) return false;
  const cache = CacheService.getScriptCache(), key = 'mx:' + dom, hit = cache.get(key);
  if (hit) return hit === 'bad';
  let bad = false;
  try { // نسأل نظام أسماء النطاقات: هل لهذا النطاق خادم بريد؟
    const ask = type => JSON.parse(UrlFetchApp.fetch('https://dns.google/resolve?name=' + encodeURIComponent(dom) + '&type=' + type,
      { muteHttpExceptions: true }).getContentText() || '{}');
    const mx = ask('MX');
    if (mx.Status === 3) bad = true; // النطاق غير موجود
    else if (mx.Status === 0 && !(mx.Answer || []).some(a => a.type === 15)) {
      const a = ask('A');
      bad = a.Status === 3 || (a.Status === 0 && !(a.Answer || []).length);
    }
  } catch (err) { bad = false; } // إن تعذّر الفحص لا نرفض
  cache.put(key, bad ? 'bad' : 'ok', 21600);
  return bad;
}
// مراكز المدن الليبية: مرجع لفك «رموز الموقع» المختصرة (Plus Codes) التي تعطيها روابط المشاركة أحيانًا
const CITY_LL = {"طرابلس":[32.887,13.191],"بنغازي":[32.116,20.067],"مصراتة":[32.375,15.092],"الزاوية":[32.757,12.728],"سبها":[27.037,14.426],"زليتن":[32.467,14.569],"صبراتة":[32.793,12.484],"غريان":[32.172,13.02],"سرت":[31.205,16.588],"اجدابيا":[30.755,20.226],"درنة":[32.767,22.636],"طبرق":[32.076,23.96],"ترهونة":[32.435,13.634],"الكفرة":[24.182,23.282],"القبة":[32.762,22.246],"بني وليد":[31.757,13.993],"المرج":[32.492,20.831],"نالوت":[31.868,10.982],"صرمان":[32.756,12.572],"تاورغاء":[31.97,15.13],"يفرن":[32.063,12.528],"زوارة":[32.931,12.082],"أوباري":[26.59,12.776],"مرزق":[25.916,13.918],"البريقة":[30.406,19.578],"هون":[29.127,15.948],"جالو":[29.034,21.553],"سلوق":[31.668,20.252],"الأصابعة":[32.02,12.88],"الزنتان":[31.932,12.249],"الجفرة":[29.13,15.95],"مزدة":[31.446,12.984],"البطنان":[32.08,23.96],"الجبل الأخضر":[32.762,21.755],"الواحات":[29.03,21.55],"وادي الشاطئ":[27.55,14.27],"وادي الحياة":[26.55,13.0],"غات":[24.963,10.18],"المرقب":[32.649,14.262],"الجفارة":[32.531,13.02],"الجبل الغربي":[32.06,12.7],"توكرة":[32.535,20.578],"الأبيار":[32.19,20.597],"أوجلة":[29.141,21.287],"مردة":[29.23,19.21],"راس لانوف":[30.48,18.55],"ودان":[29.161,16.139],"براك":[27.548,14.276],"الماية":[32.77,12.93],"الجميل":[32.85,12.06],"غدامس":[30.132,9.5],"سوسة":[32.898,21.963],"العجيلات":[32.757,12.376],"رقدالين":[32.89,11.88],"زلطن":[32.947,11.866],"مسلاتة":[32.616,14.0],"الخمس":[32.649,14.262],"قصر الاخيار":[32.71,13.85]};

/** يجد رمز موقع (Plus Code) في رابط مثل ?q=V877+6R3+اسم المكان ويحوّله إلى إحداثيات. */
function plusCodeIn_(u, ref) {
  const A = '23456789CFGHJMPQRVWX';
  const m = String(u).match(/[?&](?:q|query)=([23456789CFGHJMPQRVWX]{2,8})(?:\+|%2B)([23456789CFGHJMPQRVWX]{2,3})/i);
  if (!m) return null;
  let code = (m[1] + '+' + m[2]).toUpperCase();
  const sep = code.indexOf('+');
  const decode = full => { // مركز الخلية
    const c = full.replace('+', '');
    let lat = -90, lng = -180, res = 20;
    for (let i = 0; i < Math.min(c.length, 10); i += 2) {
      lat += A.indexOf(c[i]) * res; lng += A.indexOf(c[i + 1]) * res;
      if (i + 2 < Math.min(c.length, 10)) res /= 20;
    }
    let latRes = res, lngRes = res;
    for (let i = 10; i < c.length; i++) {
      const d = A.indexOf(c[i]); latRes /= 5; lngRes /= 4;
      lat += Math.floor(d / 4) * latRes; lng += (d % 4) * lngRes;
    }
    return { lat: lat + latRes / 2, lng: lng + lngRes / 2 };
  };
  if (sep === 8) return decode(code);
  if (!ref || sep < 2 || sep % 2) return null;
  // رمز مختصر: نكمله من مرجع قريب (مركز المدينة) كما تنص مواصفة Open Location Code
  const pad = 8 - sep, resolution = Math.pow(20, 2 - pad / 2), half = resolution / 2;
  let latV = ref[0] + 90, lngV = ref[1] + 180, prefix = '', r = 20;
  for (let i = 0; i < 4 && prefix.length < pad; i++) {
    const a = Math.floor(latV / r), b = Math.floor(lngV / r);
    latV -= a * r; lngV -= b * r; prefix += A[a] + A[b]; r /= 20;
  }
  const p = decode(prefix.slice(0, pad) + code);
  if (ref[0] + half < p.lat) p.lat -= resolution; else if (ref[0] - half > p.lat) p.lat += resolution;
  if (ref[1] + half < p.lng) p.lng -= resolution; else if (ref[1] - half > p.lng) p.lng += resolution;
  return { lat: Math.round(p.lat * 1e7) / 1e7, lng: Math.round(p.lng * 1e7) / 1e7 };
}

function parseCoords_(s) {
  let t = String(s || '');
  try { t = decodeURIComponent(t.replace(/\+/g, ' ')); } catch (err) {}
  const N = '(-?\\d{1,2}\\.\\d+)', E = '(-?\\d{1,3}\\.\\d+)';
  const pats = [
    new RegExp('!3d' + N + '!4d' + E),                                         // دبوس المكان نفسه (الأدق)
    new RegExp('[?&](?:q|query|ll|destination|daddr|center)=(?:loc:)?\\s*' + N + '\\s*,\\s*' + E),
    new RegExp('/(?:place|search|dir)/' + N + '\\s*,\\s*' + E),
    new RegExp('@' + N + ',' + E),                                             // مركز الخريطة المعروضة
    new RegExp('center=' + N + ',' + E)
  ];
  for (const re of pats) {
    const m = t.match(re);
    if (!m) continue;
    const lat = Number(m[1]), lng = Number(m[2]);
    if (Math.abs(lat) <= 90 && Math.abs(lng) <= 180 && !(lat === 0 && lng === 0)) return { lat: lat, lng: lng };
  }
  return null;
}

/** يقبل روابط خرائط قوقل فقط (المختصرة والكاملة). */
function mapUrl_(v) {
  const u = String(v || '').trim();
  return /^https:\/\/(maps\.app\.goo\.gl|goo\.gl\/maps|(www\.|maps\.)?google\.[a-z.]{2,6}\/maps|maps\.google\.[a-z.]{2,6})\/[^\s<>"']*$/i.test(u) ? u.slice(0, 300) : '';
}
function num_(v) { const n = Number(v); return v === '' || !isFinite(n) ? '' : n; }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

// ===== الحسابات والنقاط والتعليقات =====
// الدخول بحساب قوقل فقط: لا نحفظ كلمات مرور. نتحقق من بطاقة قوقل مرة عند الدخول، ثم نعطي الزائر مفتاح جلسة موقَّعًا.
const ACC_SHEET = 'الحسابات', COM_SHEET = 'التعليقات', CONF_SHEET = 'التأكيدات';
const ACC_HEAD = ['المعرّف', 'تاريخ الإنشاء', 'الاسم الظاهر', 'البريد (من قوقل)', 'معرّف قوقل', 'رمز الدعوة',
  'دعاه (معرّف الحساب)', 'يظهر في قائمة المساهمين', 'الحالة', 'آخر دخول'];
const COM_HEAD = ['المعرّف', 'التاريخ', 'المحل', 'معرّف المحل', 'الحساب', 'الاسم الظاهر', 'التعليق', 'الحالة', 'عدد البلاغات', 'المبلِّغون'];
const CONF_HEAD = ['التاريخ', 'المحل', 'معرّف المحل', 'الحساب'];
const ACC_STATUS = { active: 'نشط', blocked: 'موقوف', deleted: 'محذوف' };
const COM_STATUS = { live: 'منشور', hidden: 'مخفي بالبلاغات', deleted: 'محذوف' };
const POINTS = { shop: 10, confirm: 2, comment: 1, invite: 5 };   // نقاط كل مساهمة
const TITLES = [[100, 'سفير الفجر'], [30, 'ناشر الخير'], [1, 'مساهم'], [0, 'عضو جديد']]; // الألقاب حسب مجموع النقاط
const HIDE_AFTER_REPORTS = 2;  // يُخفى التعليق تلقائيًا بعد هذا العدد من البلاغات
const SOCIAL = { logins: 500, comments: 300, confirms: 400, perUserComments: 10, perUserConfirms: 10, confirmEveryDays: 7 };
const ACCOUNT_KINDS = ['login', 'me', 'profile', 'comment', 'report', 'confirm', 'delete'];

function tab_(name, head, setup) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0f1638').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    if (setup) setup(sh);
  }
  return sh;
}
const listRule_ = vals => SpreadsheetApp.newDataValidation().requireValueInList(vals, true).build();
function accSheet_() { return tab_(ACC_SHEET, ACC_HEAD, sh => { sh.getRange(2, 9, 5000, 1).setDataValidation(listRule_([ACC_STATUS.active, ACC_STATUS.blocked, ACC_STATUS.deleted])); sh.getRange(2, 5, 5000, 1).setNumberFormat('@'); }); }
function comSheet_() { return tab_(COM_SHEET, COM_HEAD, sh => { sh.getRange(2, 8, 5000, 1).setDataValidation(listRule_([COM_STATUS.live, COM_STATUS.hidden, COM_STATUS.deleted])); sh.setColumnWidth(7, 420); }); }
function confSheet_() { return tab_(CONF_SHEET, CONF_HEAD); }
function rows_(sh) { return sh.getDataRange().getValues().slice(1); }
function bust_() { try { CacheService.getScriptCache().removeAll([].slice.call(arguments)); } catch (err) {} }

// ---- المعرّفات ----
function newId_(prefix, n, taken) {
  const A = 'abcdefghjkmnpqrstuvwxyz23456789';
  for (;;) {
    let id = prefix;
    for (let i = 0; i < n; i++) id += A[Math.floor(Math.random() * A.length)];
    if (!taken || !taken.has(id)) return id;
  }
}
function shopIds_(sh) {
  const last = sh.getLastRow();
  return new Set(last > 1 ? sh.getRange(2, 20, last - 1, 1).getValues().map(r => String(r[0])).filter(Boolean) : []);
}
function ensureRegHead_(sh) {
  if (sh.getRange(1, 20).getValue() !== HEAD[19]) sh.getRange(1, 20, 1, 2).setValues([[HEAD[19], HEAD[20]]]).setFontWeight('bold').setBackground('#0f1638').setFontColor('#ffffff');
}
/** لكل محل معرّف ثابت (يُعطى للصفوف القديمة مرة واحدة) تُربط به التعليقات والتأكيدات. */
function ensureShopIds_(sh, rows) {
  if (!rows.some(r => r[2] && !r[19])) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
    ensureRegHead_(sh);
    const last = sh.getLastRow();
    if (last < 2) return;
    const col = sh.getRange(2, 20, last - 1, 1).getValues(), names = sh.getRange(2, 3, last - 1, 1).getValues();
    const taken = new Set(col.map(r => String(r[0])).filter(Boolean));
    let changed = false;
    col.forEach((r, i) => { if (names[i][0] && !r[0]) { r[0] = newId_('s', 6, taken); taken.add(r[0]); changed = true; } });
    if (changed) sh.getRange(2, 20, last - 1, 1).setValues(col);
    col.forEach((r, i) => { if (rows[i]) rows[i][19] = r[0]; });
  } finally { lock.releaseLock(); }
}

// ---- الجلسات ----
function secret_() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('SESSION_SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SESSION_SECRET', s); }
  return s;
}
function sign_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_())).replace(/=+$/, ''); }
function makeToken_(uid) { const b = uid + '.' + (Date.now() + 90 * 864e5).toString(36); return b + '.' + sign_(b); }
function uidFromToken_(tok) {
  const p = String(tok || '').split('.');
  if (p.length !== 3 || !/^u[a-z0-9]{8}$/.test(p[0])) return '';
  const b = p[0] + '.' + p[1];
  if (sign_(b) !== p[2] || parseInt(p[1], 36) < Date.now()) return '';
  return p[0];
}

// ---- الحسابات ----
function accRow_(uid) {
  if (!uid) return null;
  const rows = rows_(accSheet_());
  const i = rows.findIndex(r => r[0] === uid);
  if (i < 0) return null;
  const r = rows[i];
  return { row: i + 2, id: r[0], name: String(r[2]), email: String(r[3]), code: String(r[5]), inviter: String(r[6]), listed: r[7] !== 'لا', status: r[8] };
}
function cleanName_(v) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f<>@]/g, ' ').replace(/https?:\/\/\S+|www\.\S+/gi, '').replace(/\s+/g, ' ').trim().slice(0, 30);
}
function cleanText_(v) {
  return String(v == null ? '' : v).replace(/\r/g, '').replace(/[\u0000-\u0009\u000b-\u001f]/g, ' ').replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim().slice(0, 500);
}
function titleOf_(p) {
  const i = TITLES.findIndex(t => p >= t[0]);
  const next = i > 0 ? { t: TITLES[i - 1][1], need: TITLES[i - 1][0] - p } : null;
  return { t: TITLES[i][1], next: next };
}
function handleAccount_(d) {
  if (d.kind === 'login') return login_(d);
  const acc = accRow_(uidFromToken_(d.tok));
  if (!acc || acc.status !== ACC_STATUS.active) return { ok: false, error: 'auth' };
  if (d.kind === 'me') { const claimed = applyClaims_(acc.id, d.claims); return { ok: true, claimed: claimed, me: meOf_(acc) }; }
  if (d.kind === 'profile') return profile_(acc, d);
  if (d.kind === 'comment') return comment_(acc, d);
  if (d.kind === 'report') return report_(acc, d);
  if (d.kind === 'confirm') return confirm_(acc, d);
  if (d.kind === 'delete') return deleteAcc_(acc);
  return { ok: false, error: 'invalid' };
}
/** يتحقق من بطاقة الدخول التي أعطتها قوقل للمتصفح، وينشئ الحساب عند أول دخول. */
function login_(d) {
  if (!/\.apps\.googleusercontent\.com$/.test(GOOGLE_CLIENT_ID)) return { ok: false, error: 'auth' };
  const cred = String(d.cred || '');
  if (cred.length < 100 || cred.length > 4096) return { ok: false, error: 'auth' };
  if (!bump_('login', SOCIAL.logins)) return { ok: false, error: 'busy' };
  let j;
  try {
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(cred), { muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return { ok: false, error: 'auth' };
    j = JSON.parse(r.getContentText());
  } catch (err) { return { ok: false, error: 'auth' }; }
  if (j.aud !== GOOGLE_CLIENT_ID || !/^(https:\/\/)?accounts\.google\.com$/.test(j.iss) || !(Number(j.exp) * 1000 > Date.now()) ||
      String(j.email_verified) !== 'true' || !j.sub) return { ok: false, error: 'auth' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let id, isNew = false;
  try {
    const sh = accSheet_(), rows = rows_(sh);
    const i = rows.findIndex(r => String(r[4]) === String(j.sub) && r[8] !== ACC_STATUS.deleted);
    if (i >= 0) {
      if (rows[i][8] === ACC_STATUS.blocked) return { ok: false, error: 'blocked' };
      id = rows[i][0];
      sh.getRange(i + 2, 10).setValue(new Date());
    } else {
      const ids = new Set(rows.map(r => r[0])), codes = new Set(rows.map(r => String(r[5])));
      id = newId_('u', 8, ids);
      let code;
      do { code = newId_('', 6).toUpperCase(); } while (codes.has(code));
      const ref = String(d.ref || '').toUpperCase().slice(0, 8);
      const k = ref ? rows.findIndex(r => String(r[5]) === ref && r[8] === ACC_STATUS.active) : -1;
      const name = cleanName_(j.given_name || j.name) || 'مساهم';
      sh.appendRow([id, new Date(), safe_(name), safe_(String(j.email || '')), "'" + j.sub, code, k >= 0 ? rows[k][0] : '', 'نعم', ACC_STATUS.active, new Date()]);
      isNew = true;
      bust_('points', 'top');
    }
  } finally { lock.releaseLock(); }
  const claimed = applyClaims_(id, d.claims);
  return { ok: true, tok: makeToken_(id), isNew: isNew, claimed: claimed, me: meOf_(accRow_(id)) };
}
function meOf_(acc) {
  const m = pointsMap_()[acc.id] || { shops: 0, confirms: 0, comments: 0, invites: 0, p: 0 };
  const regs = rows_(sheet_()).filter(r => r[20] === acc.id && r[2]);
  const pend = regs.filter(r => r[1] === STATUS.pending).length;
  const mine = regs.slice(-20).reverse().map(r => ({ n: String(r[2]), st: r[1] === STATUS.approved ? 'ok' : r[1] === STATUS.rejected ? 'no' : 'wait', d: new Date(r[0]).toISOString() }));
  const t = titleOf_(m.p);
  return { id: acc.id, name: acc.name, email: acc.email, code: acc.code, listed: acc.listed, p: m.p, title: t.t, next: t.next,
    parts: { shops: m.shops, confirms: m.confirms, comments: m.comments, invites: m.invites, pending: pend }, pts: POINTS, mine: mine };
}
function profile_(acc, d) {
  const name = cleanName_(d.name);
  if (d.name != null && name.length < 2) return { ok: false, error: 'name' };
  const sh = accSheet_();
  if (d.name != null) sh.getRange(acc.row, 3).setValue(safe_(name));
  if (typeof d.listed === 'boolean') sh.getRange(acc.row, 8).setValue(d.listed ? 'نعم' : 'لا');
  bust_('top', 'stats');
  return { ok: true, me: meOf_(accRow_(acc.id)) };
}
function deleteAcc_(acc) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    accSheet_().getRange(acc.row, 3, 1, 3).setValues([['', '', '']]);
    accSheet_().getRange(acc.row, 9).setValue(ACC_STATUS.deleted);
    const sh = comSheet_(), rows = rows_(sh);
    rows.forEach((r, i) => { if (r[4] === acc.id && r[7] !== COM_STATUS.deleted) sh.getRange(i + 2, 8).setValue(COM_STATUS.deleted); });
  } finally { lock.releaseLock(); }
  bust_('points', 'top', 'stats');
  return { ok: true };
}

// ---- النقاط ----
/** نقاط كل حساب، تُحسب من الجداول نفسها: المحلات المعتمدة، والتأكيدات، والتعليقات المنشورة، والدعوات المثمرة. */
function pointsMap_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('points');
  if (hit) return JSON.parse(hit);
  const m = {};
  const add = (u, k) => { if (!u) return; m[u] = m[u] || { shops: 0, confirms: 0, comments: 0, invites: 0, p: 0 }; m[u][k]++; };
  rows_(sheet_()).forEach(r => { if (r[1] === STATUS.approved && r[2] && r[20]) add(String(r[20]), 'shops'); });
  rows_(confSheet_()).forEach(r => add(String(r[3]), 'confirms'));
  rows_(comSheet_()).forEach(r => { if (r[7] === COM_STATUS.live) add(String(r[4]), 'comments'); });
  const active = u => m[u] && (m[u].shops + m[u].confirms + m[u].comments) > 0;
  rows_(accSheet_()).forEach(r => { if (r[6] && r[8] !== ACC_STATUS.deleted && active(r[0])) add(String(r[6]), 'invites'); });
  Object.keys(m).forEach(u => { const x = m[u]; x.p = x.shops * POINTS.shop + x.confirms * POINTS.confirm + x.comments * POINTS.comment + x.invites * POINTS.invite; });
  cache.put('points', JSON.stringify(m), 120);
  return m;
}
function leaderboard_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('top');
  if (hit) return JSON.parse(hit);
  const m = pointsMap_();
  const all = rows_(accSheet_()).filter(r => r[8] === ACC_STATUS.active && m[r[0]] && m[r[0]].p > 0);
  const top = all.filter(r => r[7] !== 'لا').map(r => ({ n: String(r[2]) || 'مساهم', p: m[r[0]].p, t: titleOf_(m[r[0]].p).t }))
    .sort((a, b) => b.p - a.p).slice(0, 30);
  const out = { ok: true, top: top, total: all.length };
  cache.put('top', JSON.stringify(out), 300);
  return out;
}

// ---- التعليقات والتأكيدات ----
function approvedShop_(id) {
  if (!/^s[a-z0-9]{6}$/.test(id)) return null;
  const r = rows_(sheet_()).find(x => x[19] === id && x[1] === STATUS.approved);
  return r ? { id: id, name: String(r[2]) } : null;
}
function comment_(acc, d) {
  const shop = approvedShop_(String(d.shop || ''));
  if (!shop) return { ok: false, error: 'invalid' };
  const text = cleanText_(d.text);
  if (text.length < 2) return { ok: false, error: 'invalid' };
  if (/https?:\/\/|www\.|\.(com|net|org|ly)\b/i.test(text)) return { ok: false, error: 'link' };
  if (!bump_('c_' + acc.id, SOCIAL.perUserComments) || !bump_('comments', SOCIAL.comments)) return { ok: false, error: 'busy' };
  const sh = comSheet_(), id = newId_('c', 7);
  sh.appendRow([id, new Date(), safe_(shop.name), shop.id, acc.id, safe_(acc.name), safe_(text), COM_STATUS.live, 0, '']);
  bust_('social:' + shop.id, 'stats', 'points', 'top');
  return { ok: true, c: { id: id, n: acc.name, x: text, d: new Date().toISOString(), u: acc.id } };
}
function report_(acc, d) {
  const cid = String(d.id || '');
  if (!/^c[a-z0-9]{7}$/.test(cid)) return { ok: false, error: 'invalid' };
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let hidden = false, shopId = '', r;
  try {
    const sh = comSheet_(), rows = rows_(sh), i = rows.findIndex(x => x[0] === cid);
    if (i < 0) return { ok: false, error: 'invalid' };
    r = rows[i]; shopId = r[3];
    if (r[4] === acc.id) return { ok: false, error: 'own' };
    const by = String(r[9]).split(',').filter(Boolean);
    if (by.indexOf(acc.id) >= 0) return { ok: true, already: true };
    by.push(acc.id);
    hidden = by.length >= HIDE_AFTER_REPORTS && r[7] === COM_STATUS.live;
    sh.getRange(i + 2, 8, 1, 3).setValues([[hidden ? COM_STATUS.hidden : r[7], by.length, by.join(',')]]);
  } finally { lock.releaseLock(); }
  if (hidden) {
    bust_('social:' + shopId, 'stats', 'points', 'top');
    if (NOTIFY_OWNER && canMail_('owner', LIMITS.owner)) {
      try {
        MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), name: SENDER_NAME, subject: 'أُخفي تعليق بعد بلاغات الزوار — ' + r[2],
          htmlBody: '<div dir="rtl" style="font-family:Tahoma,sans-serif;font-size:15px;line-height:1.8"><p>أُخفي هذا التعليق على <b>' + esc_(r[2]) + '</b>:</p>' +
            '<p style="white-space:pre-wrap">' + esc_(r[6]) + '</p><p>إن رأيته سليمًا فأعد حالته إلى «منشور» في ورقة «التعليقات»، وإلا فاجعلها «محذوف».</p>' +
            '<p><a href="' + ss_().getUrl() + '">فتح الجدول</a></p></div>' });
      } catch (err) {}
    }
  }
  return { ok: true, hidden: hidden };
}
function confirm_(acc, d) {
  const shop = approvedShop_(String(d.shop || ''));
  if (!shop) return { ok: false, error: 'invalid' };
  const since = Date.now() - SOCIAL.confirmEveryDays * 864e5;
  const sh = confSheet_();
  if (rows_(sh).some(r => r[2] === shop.id && r[3] === acc.id && new Date(r[0]).getTime() > since)) return { ok: true, already: true, s: statOf_(shop.id) };
  if (!bump_('k_' + acc.id, SOCIAL.perUserConfirms) || !bump_('confirms', SOCIAL.confirms)) return { ok: false, error: 'busy' };
  sh.appendRow([new Date(), safe_(shop.name), shop.id, acc.id]);
  bust_('social:' + shop.id, 'stats', 'points', 'top');
  return { ok: true, s: statOf_(shop.id) };
}
/** لكل محل: عدد التعليقات المنشورة، وعدد تأكيدات آخر 30 يومًا، وتاريخ آخر تأكيد. */
function shopStats_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('stats');
  if (hit) return JSON.parse(hit);
  const out = {}, month = Date.now() - 30 * 864e5;
  const st = id => (out[id] = out[id] || [0, 0, '']);
  rows_(comSheet_()).forEach(r => { if (r[7] === COM_STATUS.live && r[3]) st(r[3])[0]++; });
  rows_(confSheet_()).forEach(r => {
    if (!r[2]) return;
    const t = new Date(r[0]).getTime(), s = st(r[2]);
    if (t > month) s[1]++;
    if (!s[2] || t > new Date(s[2]).getTime()) s[2] = new Date(t).toISOString();
  });
  const ids = rows_(sheet_()).filter(r => r[1] === STATUS.approved && r[2] && r[19]).map(r => String(r[19]));
  const res = { ok: true, s: out, h: idsHash_(ids), n: ids.length };
  cache.put('stats', JSON.stringify(res), 120);
  return res;
}
function statOf_(id) { bust_('stats'); return shopStats_().s[id] || [0, 0, '']; }
function socialFor_(id) {
  if (!/^s[a-z0-9]{6}$/.test(id)) return { ok: false, error: 'invalid' };
  const cache = CacheService.getScriptCache(), hit = cache.get('social:' + id);
  if (hit) return JSON.parse(hit);
  const names = {};
  rows_(accSheet_()).forEach(r => { names[r[0]] = r[8] === ACC_STATUS.active ? String(r[2]) : ''; });
  const list = rows_(comSheet_()).filter(r => r[3] === id && r[7] === COM_STATUS.live && names[r[4]] !== '')
    .map(r => ({ id: r[0], n: names[r[4]] || String(r[5]) || 'مساهم', x: String(r[6]), d: new Date(r[1]).toISOString(), u: r[4] }))
    .sort((a, b) => b.d.localeCompare(a.d)).slice(0, 50);
  const out = { ok: true, c: list, s: shopStats_().s[id] || [0, 0, ''] };
  cache.put('social:' + id, JSON.stringify(out), 60);
  return out;
}


// ---- نسبة الإضافة لصاحبها بعد إرسالها، وإشعار الاعتماد ----
/** بصمة قائمة المحلات المعتمدة: يقارنها الموقع ببصمة shops.json ليعرف إن فاته محل جديد. */
function idsHash_(ids) {
  let h = 5381;
  const s = ids.slice().sort().join(',');
  for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  return (h >>> 0).toString(36);
}
/** «سند» يثبت أن هذا المتصفح هو من أضاف المحل، فإذا دخل صاحبه بحسابه لاحقًا نُسبت الإضافة إليه. */
function claimTok_(sid) { return sid ? sid + '.' + sign_('claim:' + sid).slice(0, 16) : ''; }
function applyClaims_(uid, claims) {
  const want = (Array.isArray(claims) ? claims : []).slice(0, 10).map(String).filter(c => {
    const p = c.split('.');
    return p.length === 2 && /^s[a-z0-9]{6}$/.test(p[0]) && claimTok_(p[0]) === c;
  }).map(c => c.split('.')[0]);
  if (!want.length) return 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let n = 0;
  try {
    const sh = sheet_(), last = sh.getLastRow();
    if (last < 2) return 0;
    const tu = sh.getRange(2, 20, last - 1, 2).getValues();
    tu.forEach(r => { if (want.indexOf(String(r[0])) >= 0 && !r[1]) { r[1] = uid; n++; } });
    if (n) sh.getRange(2, 20, last - 1, 2).setValues(tu);
  } finally { lock.releaseLock(); }
  if (n) bust_('points', 'top', 'shops');
  return n;
}
/** عند اعتماد محل: رسالة شكر لمن أضافه (صاحب الحساب، أو من ترك بريده) — مرة واحدة لكل محل. */
function notifyApprovals_() {
  const cache = CacheService.getScriptCache();
  if (cache.get('nchk')) return;
  cache.put('nchk', '1', 300);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(3000)) return;
  try {
    const sh = sheet_(), rows = rows_(sh);
    if (!rows.length) return;
    if (sh.getRange(1, 22).getValue() !== HEAD[21]) sh.getRange(1, 22).setValue(HEAD[21]).setFontWeight('bold').setBackground('#0f1638').setFontColor('#ffffff');
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('NOTIFY_INIT')) { // أول تشغيل: المحلات المعتمدة قبل هذه الميزة لا تُراسَل
      sh.getRange(2, 22, rows.length, 1).setValues(rows.map(r => [r[21] || (r[1] === STATUS.approved ? 'سابق' : '')]));
      props.setProperty('NOTIFY_INIT', '1');
      return;
    }
    const accs = {};
    rows_(accSheet_()).forEach(a => { accs[a[0]] = a; });
    if (rows.some(r => r[1] === STATUS.approved && !r[21] && r[2])) bust_('points'); // ليظهر في الرسالة مجموع النقاط بعد الاعتماد
    let sent = 0;
    rows.forEach((r, i) => {
      if (sent >= 5 || r[1] !== STATUS.approved || r[21] || !r[2]) return;
      const a = r[20] && accs[r[20]] && accs[r[20]][8] === ACC_STATUS.active ? accs[r[20]] : null;
      const to = a ? String(a[3]) : (/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(r[10])) ? String(r[10]) : '');
      let mark = 'لا بريد';
      if (to) {
        if (!canMail_('notify', LIMITS.notify)) return; // نفدت حصة اليوم: نعيد المحاولة لاحقًا
        try { approvalMail_(to, r, a); mark = 'نعم'; sent++; } catch (err) { mark = 'تعذّر'; }
      }
      sh.getRange(i + 2, 22).setValue(mark);
    });
    if (sent) bust_('shops');
  } finally { lock.releaseLock(); }
}
function approvalMail_(to, r, a) {
  const shop = esc_(r[2]), site = SITE_URL.replace(/\/$/, '');
  const btn = (href, t) => '<p><a href="' + href + '" style="display:inline-block;background:#0f1638;color:#fff;text-decoration:none;padding:10px 20px;border-radius:999px">' + t + '</a></p>';
  let body;
  if (a) {
    const m = pointsMap_()[a[0]] || { p: 0 };
    body = '<p>جزاك الله خيرًا يا ' + esc_(a[2]) + '!</p><p>اعتُمد <b>' + shop + '</b> الذي أضفته، وصار ظاهرًا في دليل «نفتح مع الفجر»، وأُضيفت إلى حسابك ' + POINTS.shop + ' نقاط.</p>' +
      '<p>مجموع نقاطك الآن: <b>' + m.p + '</b> (' + titleOf_(m.p).t + ').</p>' + btn(site + '/#me', 'افتح حسابك') +
      '<p>هل تعرف محلًا آخر يفتح مع الفجر؟ <a href="' + site + '/#join">أضفه من هنا</a>، ولك أجر الدلالة على الخير إن شاء الله.</p>';
  } else {
    body = '<p>السلام عليكم ورحمة الله،</p><p>اعتُمد <b>' + shop + '</b> الذي أضفته، وصار ظاهرًا في دليل «نفتح مع الفجر». جزاك الله خيرًا.</p>' +
      '<p>أنشئ حسابك بضغطة واحدة بحساب قوقل لتُحسب لك ' + POINTS.shop + ' نقاط عن هذا المحل، ونقاط كل مساهمة بعده:</p>' +
      btn(site + '/?c=' + claimTok_(String(r[19])) + '#me', 'احسب نقاطي');
  }
  MailApp.sendEmail({ to: to, name: SENDER_NAME, subject: 'اعتُمد «' + String(r[2]).slice(0, 60) + '» في دليل نفتح مع الفجر',
    htmlBody: '<div dir="rtl" style="font-family:Tahoma,sans-serif;font-size:15px;line-height:1.9;color:#14182b">' + body + '</div>' });
}
