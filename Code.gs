/**
 * Max's — backend (Google Apps Script + Google Sheets)
 *
 * بيعمل 3 شيتات أوتوماتيك جوه الملف:
 *   Users   : كل حساب جديد (الاسم، الموبايل، كلمة السر مشفّرة، بيانات الجهاز)
 *   Logins  : كل عملية تسجيل دخول (الموبايل، الوقت، نوع الجهاز، الموديل، المتصفح...)
 *   Orders  : كل طلب (رقم الطلب، العميل، الفرع، العنوان، الأصناف، الإجمالي، الجهاز)
 *
 * خطوات التركيب (5 دقايق):
 *  1) افتح https://sheets.google.com وأنشئ Google Sheet جديد (سمّيه Maxs DB مثلاً).
 *  2) من القائمة: Extensions (الإضافات) > Apps Script.
 *  3) امسح الكود الموجود والصق الملف ده كله، واضغط Save.
 *  4) غيّر SETTINGS تحت (SALT لازم يتغير لأي كلام عشوائي طويل).
 *  5) Deploy > New deployment > النوع: Web app
 *        Execute as: Me        Who has access: Anyone
 *     اضغط Deploy ووافق على الصلاحيات، وانسخ رابط الـ Web app (بينتهي بـ /exec).
 *  6) الصق الرابط في index.html جوه CONFIG.BACKEND_URL وارفع الملف.
 *  ملاحظة: لو عدّلت في الكود بعد كده لازم Deploy > Manage deployments > Edit > New version.
 */

const SETTINGS = {
  SALT: "CHANGE-ME-to-a-long-random-text",   // غيّره قبل ما تنشر
  NOTIFY_EMAIL: "",                          // اختياري: إيميل بيوصله إشعار بكل حساب/طلب جديد
  // اختياري: إشعار واتساب مجاني عن طريق CallMeBot (سجّل رقمك عندهم واحصل على key من https://www.callmebot.com/blog/free-api-whatsapp-messages/)
  CALLMEBOT_PHONE: "",                       // مثال: "201123727783"
  CALLMEBOT_KEY: ""
};

const HEAD = {
  Users:  ["Created","Name","Phone","PasswordHash","Salt","DeviceType","OS","OSVersion","Browser","Model","Screen","Language","Timezone","UserAgent"],
  Logins: ["Time","Phone","Name","Result","DeviceType","OS","OSVersion","Browser","Model","Screen","Language","Timezone","UserAgent"],
  Orders: ["Time","OrderID","Name","Phone","AccountPhone","Type","Branch","Address","Items","Total","Notes","Status","DeviceType","OS","Browser","Model","Screen","UserAgent"]
};

function doGet() { return out({ ok: true, service: "Maxs backend" }); }

function doPost(e) {
  var data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: "bad_request" }); }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (data.action === "signup") return out(signup_(data));
    if (data.action === "login")  return out(login_(data));
    if (data.action === "order")  return out(order_(data));
    return out({ ok: false, error: "unknown_action" });
  } catch (err) {
    return out({ ok: false, error: "server_error", detail: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEAD[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD[name].length).setFontWeight("bold").setBackground("#D72027").setFontColor("#ffffff");
    // خلّي أعمدة الموبايل نص عشان الصفر اللي في الأول ميتشالش
    var phoneCols = { Users: [3], Logins: [2], Orders: [4, 5] }[name] || [];
    phoneCols.forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat("@"); });
  }
  return sh;
}

function clean_(v, max) { return String(v == null ? "" : v).replace(/[\u0000-\u001f]/g, " ").slice(0, max || 200); }
function validPhone_(p) { return /^01[0125][0-9]{8}$/.test(p); }
function hash_(salt, pw) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SETTINGS.SALT + salt + pw, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ("0" + (b & 0xff).toString(16)).slice(-2); }).join("");
}
function dev_(d) {
  d = d || {};
  return { type: clean_(d.type, 20), os: clean_(d.os, 30), osv: clean_(d.osVersion, 30), br: clean_(d.browser, 30), model: clean_(d.model, 60),
           screen: clean_(d.screen, 30), lang: clean_(d.language, 20), tz: clean_(d.timezone, 40), ua: clean_(d.userAgent, 300) };
}
function findUser_(phone) {
  var sh = sheet_("Users"), last = sh.getLastRow();
  if (last < 2) return null;
  var rows = sh.getRange(2, 1, last - 1, HEAD.Users.length).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][2]) === phone) return { row: rows[i], index: i + 2 };
  }
  return null;
}

function signup_(d) {
  var name = clean_(d.name, 80).trim(), phone = clean_(d.phone, 20), pw = String(d.password || "");
  if (name.length < 2 || !validPhone_(phone) || pw.length < 6) return { ok: false, error: "invalid" };
  if (findUser_(phone)) return { ok: false, error: "exists" };
  var salt = Utilities.getUuid(), x = dev_(d.device);
  sheet_("Users").appendRow([new Date(), name, phone, hash_(salt, pw), salt, x.type, x.os, x.osv, x.br, x.model, x.screen, x.lang, x.tz, x.ua]);
  sheet_("Logins").appendRow([new Date(), phone, name, "signup", x.type, x.os, x.osv, x.br, x.model, x.screen, x.lang, x.tz, x.ua]);
  notify_("🆕 حساب جديد على موقع Max's\nالاسم: " + name + "\nالموبايل: " + phone + "\nالجهاز: " + [x.type, x.os, x.model, x.br].join(" / "));
  return { ok: true, name: name };
}

function login_(d) {
  var phone = clean_(d.phone, 20), pw = String(d.password || ""), x = dev_(d.device);
  var u = validPhone_(phone) ? findUser_(phone) : null;
  var good = u && hash_(String(u.row[4]), pw) === String(u.row[3]);
  sheet_("Logins").appendRow([new Date(), phone, good ? String(u.row[1]) : "", good ? "success" : "failed", x.type, x.os, x.osv, x.br, x.model, x.screen, x.lang, x.tz, x.ua]);
  if (!good) return { ok: false, error: "invalid" };
  notify_("🔐 تسجيل دخول على موقع Max's\nالاسم: " + u.row[1] + "\nالموبايل: " + phone + "\nالجهاز: " + [x.type, x.os, x.model, x.br].join(" / "));
  return { ok: true, name: String(u.row[1]) };
}

function order_(d) {
  var items = (d.items || []).slice(0, 60);
  if (!items.length) return { ok: false, error: "empty" };
  var phone = clean_(d.phone, 20);
  if (!validPhone_(phone)) return { ok: false, error: "invalid" };
  var x = dev_(d.device);
  var lines = items.map(function (it) {
    return clean_(it.q, 4) + " x " + clean_(it.name, 80) + (it.size ? " (" + clean_(it.size, 20) + ")" : "") + " = " + clean_(it.lineTotal, 10);
  }).join("\n");
  var orderId = clean_(d.id, 30);
  sheet_("Orders").appendRow([new Date(), orderId, clean_(d.name, 80), phone, clean_(d.userPhone, 20),
    d.type === "delivery" ? "Delivery" : "Pickup", clean_(d.branch, 80), clean_(d.address, 300), lines, Number(d.total) || 0, clean_(d.notes, 300),
    "New", x.type, x.os, x.br, x.model, x.screen, x.ua]);
  notify_("🍗 طلب جديد " + orderId + "\n" + clean_(d.name, 80) + " — " + phone + "\n" + (d.type === "delivery" ? "توصيل: " + clean_(d.address, 300) : "استلام من الفرع") +
    "\nالفرع: " + clean_(d.branch, 80) + "\n" + lines + "\nالإجمالي: " + (Number(d.total) || 0) + " ج.م");
  return { ok: true, orderId: orderId };
}

function notify_(text) {
  try {
    if (SETTINGS.NOTIFY_EMAIL) MailApp.sendEmail(SETTINGS.NOTIFY_EMAIL, "Max's website", text);
  } catch (e) {}
  try {
    if (SETTINGS.CALLMEBOT_PHONE && SETTINGS.CALLMEBOT_KEY) {
      UrlFetchApp.fetch("https://api.callmebot.com/whatsapp.php?phone=" + encodeURIComponent(SETTINGS.CALLMEBOT_PHONE) +
        "&text=" + encodeURIComponent(text) + "&apikey=" + encodeURIComponent(SETTINGS.CALLMEBOT_KEY), { muteHttpExceptions: true });
    }
  } catch (e) {}
}
