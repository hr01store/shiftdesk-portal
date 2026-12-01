/**
 * بوابة الفريق — حضور وانصراف بالموقع + طلبات إجازة وأذونات
 * Google Apps Script web app، كل البيانات بتتسجل في نفس شيت جوجل درايف.
 *
 * التشغيل لأول مرة: اختار الدالة setup من فوق واضغط Run مرة واحدة.
 */

var SHEETS = {
  SETTINGS: 'الإعدادات',
  EMP: 'الموظفين',
  ATT: 'الحضور والانصراف',
  REQ: 'الطلبات',
  REPORT: 'تقرير الإجازات'
};

var EMP_HEADERS = ['كود الموظف', 'الاسم', 'الوظيفة/الفريق', 'الصلاحية', 'كود المدير المباشر', 'الرقم السري (مشفر)', 'نشط', 'رصيد الإجازات', 'تاريخ الإضافة', 'حد الإجازات في الشهر (أيام)'];
var ATT_HEADERS = ['التاريخ', 'الوقت', 'كود الموظف', 'الاسم', 'النوع', 'خط العرض', 'خط الطول', 'دقة الموقع (متر)', 'رابط الخريطة', 'ملاحظة'];
var REQ_HEADERS = ['رقم الطلب', 'تاريخ التقديم', 'كود الموظف', 'الاسم', 'نوع الطلب', 'التفاصيل', 'من', 'إلى', 'المدة', 'السبب', 'الحالة', 'موافقة المدير', 'ملاحظة المدير', 'وقت رد المدير', 'موافقة HR', 'ملاحظة HR', 'وقت رد HR', 'كود القائم بالعمل', 'اسم القائم بالعمل', 'رد القائم بالعمل', 'ملاحظة القائم بالعمل', 'وقت رد القائم بالعمل'];
var REPORT_HEADERS = ['الشهر', 'كود الموظف', 'الموظف', 'نوع الإجازة', 'من', 'إلى', 'المدة', 'القائم بالعمل (البديل)', 'كود البديل', 'رقم الطلب', 'تاريخ الاعتماد'];

var ROLES = { EMPLOYEE: 'موظف', MANAGER: 'مدير', HR: 'HR', ADMIN: 'أدمن' };
var STATUS = { WAIT_SUB: 'في انتظار القائم بالعمل', WAIT_MGR: 'في انتظار المدير', WAIT_HR: 'في انتظار HR', APPROVED: 'معتمد', REJECTED: 'مرفوض' };
var SESSION_HOURS = 6;

/* ---------------- Setup ---------------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheet_(ss, SHEETS.SETTINGS, ['الإعداد', 'القيمة']);
  ensureSheet_(ss, SHEETS.EMP, EMP_HEADERS);
  ensureSheet_(ss, SHEETS.ATT, ATT_HEADERS);
  ensureSheet_(ss, SHEETS.REQ, REQ_HEADERS);
  ensureSheet_(ss, SHEETS.REPORT, REPORT_HEADERS);

  var st = ss.getSheetByName(SHEETS.SETTINGS);
  if (st.getLastRow() < 2) {
    st.getRange(2, 1, 4, 2).setValues([
      ['اسم الشركة', 'بوابة الفريق'],
      ['المنطقة الزمنية', 'Africa/Cairo'],
      ['إلزام الموقع في البصمة', 'نعم'],
      ['أقصى دقة مقبولة للموقع (متر)', 500]
    ]);
  }

  var emp = ss.getSheetByName(SHEETS.EMP);
  if (emp.getLastRow() < 2) {
    emp.appendRow(['admin', 'مدير النظام', 'الإدارة', ROLES.ADMIN, '', hash_('1234'), 'نعم', 21, new Date(), '']);
  }
  emp.getRange('A:A').setNumberFormat('@');
  SpreadsheetApp.flush();
  return 'تم التجهيز. ادخل بالكود admin والرقم السري 1234 وغيّره فوراً.';
}

function ensureSheet_(ss, name, headers) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() > 0 && sh.getLastColumn() < headers.length) {
    // ترقية: إضافة الأعمدة الجديدة لشيت موجود من غير ما نلمس البيانات
    var start = sh.getLastColumn() + 1;
    sh.getRange(1, start, 1, headers.length - start + 1).setValues([headers.slice(start - 1)])
      .setFontWeight('bold').setBackground('#1f2a44').setFontColor('#ffffff');
  }
  if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1f2a44').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
  }
  return sh;
}

/* ---------------- Web app ---------------- */

function doGet() {
  var t = HtmlService.createTemplateFromFile('Index');
  t.companyName = setting_('اسم الشركة', 'بوابة الفريق');
  return t.evaluate()
    .setTitle(t.companyName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------- Helpers ---------------- */

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }

function setting_(key, fallback) {
  var sh = sheet_(SHEETS.SETTINGS);
  if (!sh) return fallback;
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) if (String(rows[i][0]).trim() === key) return rows[i][1];
  return fallback;
}

function cell_(v, kind) {
  if (v instanceof Date) {
    if (kind === 'time') return fmt_(v, 'HH:mm:ss');
    if (kind === 'date') return fmt_(v, 'yyyy-MM-dd');
    return (v.getHours() === 0 && v.getMinutes() === 0) ? fmt_(v, 'yyyy-MM-dd') : fmt_(v, 'yyyy-MM-dd HH:mm');
  }
  return String(v == null ? '' : v);
}

function tz_() { return setting_('المنطقة الزمنية', 'Africa/Cairo'); }
function fmt_(d, p) { return Utilities.formatDate(d, tz_(), p); }

function hash_(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'tp-salt::' + String(text));
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function employees_() {
  var rows = sheet_(SHEETS.EMP).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0]) continue;
    out.push({ row: i + 1, code: String(r[0]).trim(), name: r[1], team: r[2], role: r[3], manager: String(r[4] || '').trim(), pin: r[5], active: r[6] !== 'لا', balance: r[7], monthly: (r[9] === '' || r[9] == null) ? '' : Number(r[9]) });
  }
  return out;
}

function findEmp_(code) {
  code = String(code || '').trim().toLowerCase();
  var list = employees_();
  for (var i = 0; i < list.length; i++) if (list[i].code.toLowerCase() === code) return list[i];
  return null;
}

function publicEmp_(e) { return { code: e.code, name: e.name, team: e.team, role: e.role, manager: e.manager, active: e.active, balance: e.balance, monthly: e.monthly }; }

function auth_(token) {
  var code = CacheService.getScriptCache().get('s_' + token);
  if (!code) throw new Error('انتهت الجلسة، ادخل تاني.');
  var e = findEmp_(code);
  if (!e || !e.active) throw new Error('الحساب ده مش نشط.');
  CacheService.getScriptCache().put('s_' + token, e.code, SESSION_HOURS * 3600);
  return e;
}

function isHR_(e) { return e.role === ROLES.HR || e.role === ROLES.ADMIN; }
function isAdmin_(e) { return e.role === ROLES.ADMIN; }

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------------- Auth API ---------------- */

function login(code, pin) {
  var e = findEmp_(code);
  if (!e || e.pin !== hash_(pin)) throw new Error('الكود أو الرقم السري غلط.');
  if (!e.active) throw new Error('الحساب ده موقوف، كلم الأدمن.');
  var token = Utilities.getUuid();
  CacheService.getScriptCache().put('s_' + token, e.code, SESSION_HOURS * 3600);
  return { token: token, user: publicEmp_(e), company: setting_('اسم الشركة', 'بوابة الفريق') };
}

function logout(token) { CacheService.getScriptCache().remove('s_' + token); return true; }

function changePin(token, oldPin, newPin) {
  var e = auth_(token);
  if (e.pin !== hash_(oldPin)) throw new Error('الرقم السري القديم غلط.');
  if (!/^\d{4,8}$/.test(String(newPin))) throw new Error('الرقم السري لازم يكون من 4 لـ 8 أرقام.');
  sheet_(SHEETS.EMP).getRange(e.row, 6).setValue(hash_(newPin));
  return true;
}

/* ---------------- Dashboard ---------------- */

function getDashboard(token) {
  var e = auth_(token);
  var today = fmt_(new Date(), 'yyyy-MM-dd');
  var att = sheet_(SHEETS.ATT).getDataRange().getValues();
  var todayLog = [];
  for (var i = att.length - 1; i >= 1; i--) {
    var d = cell_(att[i][0], 'date');
    if (String(att[i][2]) === e.code && d === today) todayLog.unshift({ time: cell_(att[i][1], 'time'), type: att[i][4], map: att[i][8] });
  }
  var mine = myRequests_(e.code);
  var counts = { total: mine.length, pending: 0, approved: 0, rejected: 0 };
  mine.forEach(function (r) {
    if (r.status === STATUS.APPROVED) counts.approved++;
    else if (r.status === STATUS.REJECTED) counts.rejected++;
    else counts.pending++;
  });
  var last = todayLog.length ? todayLog[todayLog.length - 1].type : null;
  return {
    user: publicEmp_(e),
    today: fmt_(new Date(), 'EEEE d MMMM yyyy'),
    todayLog: todayLog,
    nextAction: last === 'دخول' ? 'خروج' : 'دخول',
    counts: counts,
    approvalsWaiting: pendingForMe_(e).length
  };
}

/* ---------------- Attendance ---------------- */

function punch(token, type, loc) {
  var e = auth_(token);
  if (type !== 'دخول' && type !== 'خروج') throw new Error('نوع البصمة غير معروف.');
  var mustLoc = setting_('إلزام الموقع في البصمة', 'نعم') === 'نعم';
  var maxAcc = Number(setting_('أقصى دقة مقبولة للموقع (متر)', 500)) || 500;
  var lat = loc && Number(loc.lat), lng = loc && Number(loc.lng), acc = loc && Number(loc.acc);
  var hasLoc = loc && isFinite(lat) && isFinite(lng);
  if (mustLoc && !hasLoc) throw new Error('لازم تسمح بالموقع عشان تبصم.');
  var note = '';
  if (hasLoc && acc > maxAcc) note = 'دقة الموقع ضعيفة (' + Math.round(acc) + ' م)';

  return withLock_(function () {
    var now = new Date();
    var mapLink = hasLoc ? 'https://maps.google.com/?q=' + lat + ',' + lng : '';
    sheet_(SHEETS.ATT).appendRow([fmt_(now, 'yyyy-MM-dd'), fmt_(now, 'HH:mm:ss'), e.code, e.name, type,
      hasLoc ? lat : '', hasLoc ? lng : '', hasLoc ? Math.round(acc) : '', mapLink, note]);
    return { time: fmt_(now, 'hh:mm a'), type: type, note: note };
  });
}

/* ---------------- Requests ---------------- */

function rowToReq_(r) {
  function s(v) { return cell_(v); }
  return { id: s(r[0]), created: s(r[1]), code: s(r[2]), name: s(r[3]), kind: s(r[4]), detail: s(r[5]), from: s(r[6]), to: s(r[7]),
    duration: s(r[8]), reason: s(r[9]), status: s(r[10]), mgr: s(r[11]), mgrNote: s(r[12]), mgrAt: s(r[13]), hr: s(r[14]), hrNote: s(r[15]), hrAt: s(r[16]),
    subCode: s(r[17]), subName: s(r[18]), sub: s(r[19]), subNote: s(r[20]), subAt: s(r[21]) };
}

function allRequests_() {
  var rows = sheet_(SHEETS.REQ).getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) if (rows[i][0]) { var o = rowToReq_(rows[i]); o.row = i + 1; out.push(o); }
  return out;
}

function myRequests_(code) { return allRequests_().filter(function (r) { return r.code === code; }); }

function submitRequest(token, data) {
  var e = auth_(token);
  data = data || {};
  var kind = data.kind, detail = String(data.detail || ''), reason = String(data.reason || '').slice(0, 500);
  var from, to, duration, sub = null;

  if (kind === 'إجازة') {
    if (!data.fromDate || !data.toDate) throw new Error('اختار تاريخ البداية والنهاية.');
    var a = new Date(data.fromDate + 'T00:00:00'), b = new Date(data.toDate + 'T00:00:00');
    if (b < a) throw new Error('تاريخ النهاية قبل تاريخ البداية.');
    var days = Math.round((b - a) / 86400000) + 1;
    from = data.fromDate; to = data.toDate; duration = days + (days === 1 ? ' يوم' : ' أيام');
    sub = findEmp_(data.substitute);
    if (!sub || !sub.active) throw new Error('اختار القائم بالعمل (زميل يغطي مكانك).');
    if (sub.code.toLowerCase() === e.code.toLowerCase()) throw new Error('مينفعش تختار نفسك قائم بالعمل.');
    checkMonthlyLimit_(e, from, to);
  } else if (kind === 'إذن') {
    if (!data.date || !data.fromTime || !data.toTime) throw new Error('اختار اليوم ووقت البداية والنهاية.');
    var t1 = toMin_(data.fromTime), t2 = toMin_(data.toTime);
    if (t2 <= t1) throw new Error('وقت النهاية لازم يكون بعد وقت البداية.');
    var mins = t2 - t1;
    from = data.date + ' ' + data.fromTime; to = data.date + ' ' + data.toTime;
    duration = (mins >= 60 ? Math.floor(mins / 60) + ' س ' : '') + (mins % 60 ? (mins % 60) + ' د' : '');
  } else {
    throw new Error('نوع الطلب غير معروف.');
  }

  var hasMgr = e.manager && findEmp_(e.manager);
  var status = sub ? STATUS.WAIT_SUB : (hasMgr ? STATUS.WAIT_MGR : STATUS.WAIT_HR);

  return withLock_(function () {
    var sh = sheet_(SHEETS.REQ);
    var id = 'REQ-' + fmt_(new Date(), 'yyMMdd') + '-' + ('000' + sh.getLastRow()).slice(-4);
    sh.appendRow([id, fmt_(new Date(), 'yyyy-MM-dd HH:mm'), e.code, e.name, kind, detail, from, to, duration.trim(), reason, status,
      hasMgr ? '' : 'لا يوجد مدير مباشر', '', '', '', '', '',
      sub ? sub.code : '', sub ? sub.name : '', '', '', '']);
    return { id: id, status: status };
  });
}

/* أيام الإجازة لكل شهر (yyyy-MM) في فترة من/إلى */
function daysByMonth_(fromStr, toStr) {
  var out = {}, a = new Date(String(fromStr).slice(0, 10) + 'T00:00:00'), b = new Date(String(toStr).slice(0, 10) + 'T00:00:00');
  if (isNaN(a) || isNaN(b)) return out;
  for (var d = new Date(a); d <= b; d.setDate(d.getDate() + 1)) {
    var k = d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2);
    out[k] = (out[k] || 0) + 1;
  }
  return out;
}

function checkMonthlyLimit_(e, from, to) {
  if (e.monthly === '' || e.monthly == null || isNaN(e.monthly)) return; // مفيش حد
  var limit = Number(e.monthly);
  var used = {};
  myRequests_(e.code).forEach(function (r) {
    if (r.kind !== 'إجازة') return;
    if (r.status === STATUS.REJECTED || r.status.indexOf('ملغي') === 0) return;
    var m = daysByMonth_(r.from, r.to);
    for (var k in m) used[k] = (used[k] || 0) + m[k];
  });
  var add = daysByMonth_(from, to);
  for (var k in add) {
    var u = used[k] || 0;
    if (u + add[k] > limit) {
      var left = Math.max(0, limit - u);
      throw new Error('مينفعش: حدك ' + limit + ' أيام إجازة في شهر ' + k + '، واستخدمت/طلبت ' + u + '. المتاح ' + left + ' بس.');
    }
  }
}

function toMin_(t) { var p = String(t).split(':'); return Number(p[0]) * 60 + Number(p[1]); }

function getMyRequests(token) {
  var e = auth_(token);
  return myRequests_(e.code).reverse();
}

function cancelRequest(token, id) {
  var e = auth_(token);
  return withLock_(function () {
    var r = allRequests_().filter(function (x) { return x.id === id && x.code === e.code; })[0];
    if (!r) throw new Error('الطلب مش موجود.');
    if (r.status !== STATUS.WAIT_SUB && r.status !== STATUS.WAIT_MGR && r.status !== STATUS.WAIT_HR) throw new Error('مينفعش تلغي طلب اتحسم.');
    sheet_(SHEETS.REQ).getRange(r.row, 11).setValue('ملغي من الموظف');
    return true;
  });
}

function pendingForMe_(e) {
  return allRequests_().filter(function (r) {
    if (r.status === STATUS.WAIT_SUB) return r.subCode.toLowerCase() === e.code.toLowerCase();
    if (r.status === STATUS.WAIT_MGR) {
      var emp = findEmp_(r.code);
      return emp && emp.manager.toLowerCase() === e.code.toLowerCase();
    }
    if (r.status === STATUS.WAIT_HR) return isHR_(e) && r.code !== e.code;
    return false;
  });
}

function getApprovals(token) {
  var e = auth_(token);
  return { pending: pendingForMe_(e).reverse(), isHR: isHR_(e) };
}

function decide(token, id, approve, note) {
  var e = auth_(token);
  note = String(note || '').slice(0, 300);
  return withLock_(function () {
    var r = pendingForMe_(e).filter(function (x) { return x.id === id; })[0];
    if (!r) throw new Error('الطلب ده مش في انتظارك.');
    var sh = sheet_(SHEETS.REQ), now = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
    if (r.status === STATUS.WAIT_SUB) {
      sh.getRange(r.row, 20, 1, 3).setValues([[(approve ? 'موافق' : 'رافض') + ' — ' + e.name, note, now]]);
      var emp = findEmp_(r.code), mgr = emp && emp.manager && findEmp_(emp.manager);
      if (approve && !mgr) sh.getRange(r.row, 12).setValue('لا يوجد مدير مباشر');
      sh.getRange(r.row, 11).setValue(approve ? (mgr ? STATUS.WAIT_MGR : STATUS.WAIT_HR) : STATUS.REJECTED);
    } else if (r.status === STATUS.WAIT_MGR) {
      sh.getRange(r.row, 12, 1, 3).setValues([[(approve ? 'موافق' : 'رافض') + ' — ' + e.name, note, now]]);
      sh.getRange(r.row, 11).setValue(approve ? STATUS.WAIT_HR : STATUS.REJECTED);
    } else {
      sh.getRange(r.row, 15, 1, 3).setValues([[(approve ? 'موافق' : 'رافض') + ' — ' + e.name, note, now]]);
      sh.getRange(r.row, 11).setValue(approve ? STATUS.APPROVED : STATUS.REJECTED);
      if (approve && r.kind === 'إجازة') {
        sheet_(SHEETS.REPORT).appendRow([String(r.from).slice(0, 7), r.code, r.name, r.detail, r.from, r.to, r.duration,
          r.subName || '—', r.subCode || '', r.id, now]);
      }
    }
    return true;
  });
}

function getColleagues(token) {
  var e = auth_(token);
  return employees_().filter(function (x) { return x.active && x.code.toLowerCase() !== e.code.toLowerCase(); })
    .sort(function (a, b) { return (a.team === e.team ? 0 : 1) - (b.team === e.team ? 0 : 1); })
    .map(function (x) { return { code: x.code, name: x.name, team: x.team }; });
}

function leaveInfo(token) {
  var e = auth_(token);
  var k = fmt_(new Date(), 'yyyy-MM'), used = 0;
  myRequests_(e.code).forEach(function (r) {
    if (r.kind !== 'إجازة' || r.status === STATUS.REJECTED || r.status.indexOf('ملغي') === 0) return;
    used += daysByMonth_(r.from, r.to)[k] || 0;
  });
  return { month: k, limit: e.monthly, used: used };
}

/* تقرير الإجازات المعتمدة (للـ HR والأدمن والمدير لفريقه) */
function getLeaveReport(token, month) {
  var e = auth_(token);
  if (!isHR_(e) && e.role !== ROLES.MANAGER) throw new Error('مش مسموح.');
  var team = isHR_(e) ? null : employees_().filter(function (x) { return x.manager.toLowerCase() === e.code.toLowerCase(); }).map(function (x) { return x.code; });
  var rows = sheet_(SHEETS.REPORT).getDataRange().getValues(), out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i]; if (!r[1]) continue;
    var from = cell_(r[4], 'date'), to = cell_(r[5], 'date');
    if (month && !(from.slice(0, 7) <= month && to.slice(0, 7) >= month)) continue;
    if (team && team.indexOf(String(r[1])) < 0) continue;
    out.push({ code: String(r[1]), name: String(r[2]), type: String(r[3]), from: from, to: to, duration: String(r[6]), sub: String(r[7]), id: String(r[9]) });
  }
  return out.reverse();
}

/* ---------------- Admin ---------------- */

function adminListEmployees(token) {
  var e = auth_(token);
  if (!isAdmin_(e) && !isHR_(e)) throw new Error('الصفحة دي للأدمن بس.');
  return employees_().map(publicEmp_);
}

function adminSaveEmployee(token, data) {
  var e = auth_(token);
  if (!isAdmin_(e)) throw new Error('الأدمن بس اللي يقدر يضيف أو يعدّل موظفين.');
  data = data || {};
  var code = String(data.code || '').trim();
  if (!/^[A-Za-z0-9_-]{2,20}$/.test(code)) throw new Error('الكود لازم يكون حروف إنجليزي أو أرقام (2 لـ 20).');
  if (!data.name) throw new Error('اكتب اسم الموظف.');
  var roles = [ROLES.EMPLOYEE, ROLES.MANAGER, ROLES.HR, ROLES.ADMIN];
  if (roles.indexOf(data.role) < 0) throw new Error('اختار الصلاحية.');
  if (data.manager && !findEmp_(data.manager)) throw new Error('كود المدير المباشر مش موجود.');
  if (data.manager && String(data.manager).toLowerCase() === code.toLowerCase()) throw new Error('الموظف مينفعش يبقى مدير نفسه.');

  return withLock_(function () {
    var sh = sheet_(SHEETS.EMP);
    var ex = findEmp_(code);
    var balance = data.balance === '' || data.balance == null ? 21 : Number(data.balance);
    var monthly = data.monthly === '' || data.monthly == null ? '' : Number(data.monthly);
    if (monthly !== '' && (!isFinite(monthly) || monthly < 0 || monthly > 31)) throw new Error('حد الإجازات في الشهر لازم يكون رقم من 0 لـ 31 (أو سيبه فاضي = من غير حد).');
    if (ex) {
      sh.getRange(ex.row, 2, 1, 6).setValues([[data.name, data.team || '', data.role, data.manager || '', ex.pin, data.active === false ? 'لا' : 'نعم']]);
      sh.getRange(ex.row, 8).setValue(balance);
      sh.getRange(ex.row, 10).setValue(monthly);
      if (data.pin) {
        if (!/^\d{4,8}$/.test(String(data.pin))) throw new Error('الرقم السري لازم يكون من 4 لـ 8 أرقام.');
        sh.getRange(ex.row, 6).setValue(hash_(data.pin));
      }
      return { updated: true };
    }
    if (!/^\d{4,8}$/.test(String(data.pin || ''))) throw new Error('حط رقم سري للموظف الجديد (4 لـ 8 أرقام).');
    sh.appendRow([code, data.name, data.team || '', data.role, data.manager || '', hash_(data.pin), 'نعم', balance, new Date(), monthly]);
    return { created: true };
  });
}

function adminTodayAttendance(token) {
  var e = auth_(token);
  if (!isHR_(e) && e.role !== ROLES.MANAGER) throw new Error('مش مسموح.');
  var today = fmt_(new Date(), 'yyyy-MM-dd');
  var rows = sheet_(SHEETS.ATT).getDataRange().getValues();
  var team = isHR_(e) ? null : employees_().filter(function (x) { return x.manager.toLowerCase() === e.code.toLowerCase(); }).map(function (x) { return x.code; });
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var d = cell_(rows[i][0], 'date');
    if (d !== today) continue;
    if (team && team.indexOf(String(rows[i][2])) < 0) continue;
    out.push({ time: cell_(rows[i][1], 'time'), code: String(rows[i][2]), name: rows[i][3], type: rows[i][4], acc: rows[i][7], map: rows[i][8], note: rows[i][9] });
  }
  return out.reverse();
}

/* ---------------- JSON API (v3) ----------------
 * الواجهة المستقلة (اللينك الخاص) بتكلم السكربت هنا.
 * الطلب: POST بنص JSON (Content-Type: text/plain) شكله {"fn":"login","args":[...]}
 * الرد: {"ok":true,"data":...} أو {"ok":false,"error":"رسالة"}
 */
var API_FUNCS = {
  login: login, logout: logout, changePin: changePin, getDashboard: getDashboard, punch: punch,
  getColleagues: getColleagues, leaveInfo: leaveInfo, submitRequest: submitRequest, getMyRequests: getMyRequests,
  cancelRequest: cancelRequest, getApprovals: getApprovals, decide: decide, getLeaveReport: getLeaveReport,
  adminListEmployees: adminListEmployees, adminSaveEmployee: adminSaveEmployee, adminTodayAttendance: adminTodayAttendance
};

function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = String(body.fn || '');
    if (!Object.prototype.hasOwnProperty.call(API_FUNCS, fn)) throw new Error('طلب غير معروف.');
    var args = Array.isArray(body.args) ? body.args.slice(0, 5) : [];
    out = { ok: true, data: API_FUNCS[fn].apply(null, args) };
  } catch (err) {
    out = { ok: false, error: (err && err.message) ? String(err.message) : 'حصل خطأ، جرّب تاني.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
