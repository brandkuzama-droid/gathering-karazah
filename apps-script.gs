/* =========================================================
   كود Google Sheet لطلبات سفر الجاذرينج
   الصقه في: الشيت ← الإضافات ← Apps Script
   ========================================================= */

// كلمة سر شاشة الكاشير — غيّرها لكلمة خاصة فيك، ونفسها تكتبها في شاشة الكاشير
const SECRET = "CHANGE-ME-1234";

// إيميل تنبيه لكل طلب جديد: يوصل إشعار للجوال حتى لو شاشة الكاشير مسكرة
// تقدر تحط أكثر من إيميل بينها فاصلة، مثل: "a@gmail.com, b@gmail.com" (فاضي = بدون إيميل)
const NOTIFY_EMAILS = "";

// تنبيه واتساب (WhatsApp Cloud API) لكل طلب جديد
// التوكن ما ينكتب هنا: يتحط في إعدادات المشروع ← Script properties باسم WA_TOKEN
const WA_PHONE_ID = "1325738073949167";        // رقم مطعم كرزة 0551330156 المرسل
const WA_TO = "";                               // أرقام الاستلام بينها فاصلة، مثل: "966500000000, 966511111111"
const WA_TEMPLATE = "gathering_new_order";
const PAY_TEMPLATE = "order_payment_options";  // رسالة الدفع للعميل بعد قبول الطلب

const SHEET_NAME = "الطلبات";
const HEADERS = ["رقم الطلب", "وقت الطلب", "الحالة", "السفرة", "الأصناف", "الإجمالي",
                 "الاسم", "الجوال", "طريقة التواصل", "تاريخ الجاذرينج", "ملاحظات", "لغة العميل", "الحي", "العنوان الوطني", "رابط الموقع"];
const STATUSES = ["جديد", "مؤكد", "جاهز", "تم التسليم", "ملغي"];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    sh.setRightToLeft(true);
  }
  if (sh.getLastColumn() < HEADERS.length) {   // يضيف الأعمدة الجديدة لشيت قديم
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  return String(v == null ? "" : v).slice(0, max || 500).replace(/^[=+\-@]/, "'$&"); // يمنع تنفيذ معادلات
}

// استقبال طلب جديد، أو تغيير حالة طلب من الكاشير
function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: "bad_json" }); }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (d.action === "avail") {   // الكاشير يحدّث الأصناف الغير متوفرة
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      const off = (Array.isArray(d.off) ? d.off : []).map(x => String(x).slice(0, 100)).slice(0, 300);
      PropertiesService.getScriptProperties().setProperty("off", JSON.stringify(off));
      return json_({ ok: true, off: off });
    }

    const sh = sheet_();

    if (d.action === "pay") {   // الكاشير يرسل للعميل رسالة الدفع (تحويل + رابط أون لاين)
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      const link = String(d.paylink || "").trim();
      if (!/^https:\/\/\S+$/i.test(link) || link.length > 500) return json_({ ok: false, error: "link" });
      const last = sh.getLastRow();
      if (last < 2) return json_({ ok: false, error: "not_found" });
      const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(d.id));
      if (i < 0) return json_({ ok: false, error: "not_found" });
      const r = sh.getRange(i + 2, 1, 1, HEADERS.length).getValues()[0];
      const day = r[9] instanceof Date ? Utilities.formatDate(r[9], "Asia/Riyadh", "yyyy-MM-dd") : String(r[9]);
      const res = waSend_(r[7], PAY_TEMPLATE, [r[6], r[0], r[5], waDate_(day), link]);
      return json_(res);
    }

    if (d.action === "status") {
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      if (STATUSES.indexOf(d.status) < 0) return json_({ ok: false, error: "status" });
      const last = sh.getLastRow();
      if (last < 2) return json_({ ok: false, error: "not_found" });
      const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(d.id));
      if (i < 0) return json_({ ok: false, error: "not_found" });
      sh.getRange(i + 2, 3).setValue(d.status);
      return json_({ ok: true });
    }

    const o = d.order || {};
    if (!o.name || !o.phone || !o.sufra) return json_({ ok: false, error: "missing" });
    sh.appendRow([
      clean_(o.id, 20), new Date(), "جديد",
      clean_(o.sufra), clean_(o.items, 3000), clean_(o.total, 200),
      clean_(o.name, 120), "'" + String(o.phone).replace(/[^0-9+\s]/g, "").slice(0, 20), clean_(o.contact, 20),
      clean_(o.date, 40), clean_(o.notes, 1000), clean_(o.lang, 20), clean_(o.district, 100),
      clean_(o.naddr, 40), /^https:\/\/\S+$/i.test(String(o.maplink || "")) ? String(o.maplink).slice(0, 500) : ""
    ]);
    try { notify_(o); } catch (x) {}   // فشل التنبيه ما يوقف حفظ الطلب
    try { waNotify_(o); } catch (x) {}
    return json_({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function notify_(o) {
  if (!NOTIFY_EMAILS) return;
  const rows = [
    ["رقم الطلب", "#" + o.id], ["تاريخ الجاذرينج", o.date], ["السفرة", o.sufra],
    ["الأصناف", String(o.items || "").replace(/\n/g, "<br>")], ["الإجمالي", o.total],
    ["الاسم", o.name], ["الجوال", o.phone], ["الحي", o.district || "-"], ["العنوان الوطني", o.naddr || "-"], ["رابط الموقع", o.maplink || "-"], ["طريقة التواصل", o.contact],
    ["ملاحظات", o.notes || "-"], ["لغة العميل", o.lang || "-"]
  ];
  const esc = t => String(t == null ? "" : t).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const html = '<div dir="rtl" style="font-family:Tahoma,Arial;font-size:15px">' +
    '<h2 style="color:#801919;margin:0 0 12px">طلب جاذرينج جديد #' + esc(o.id) + '</h2>' +
    '<table cellpadding="8" style="border-collapse:collapse">' +
    rows.map(r => '<tr><td style="color:#7A6666;border-bottom:1px solid #eee;white-space:nowrap">' + r[0] +
      '</td><td style="border-bottom:1px solid #eee">' + (r[0] === "الأصناف" ? esc(r[1]).replace(/&lt;br&gt;/g, "<br>") : esc(r[1])) + '</td></tr>').join("") +
    '</table></div>';
  MailApp.sendEmail({
    to: NOTIFY_EMAILS,
    subject: "🔔 طلب جاذرينج جديد #" + o.id + " - " + o.name,
    htmlBody: html, name: "طلبات الجاذرينج"
  });
}

function waDate_(d) {
  const m = String(d || "").match(/^(\d{4})-(\d{2})-(\d{2})(.*)$/);
  if (!m) return String(d || "-");
  const dt = new Date(+m[1], +m[2] - 1, +m[3]);
  const days = ["الأحد", "الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت"];
  const months = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"];
  return days[dt.getDay()] + " " + (+m[3]) + " " + months[+m[2] - 1] + m[4];
}

function waPhone_(p) {
  let n = String(p || "").replace(/\D/g, "");
  if (n.startsWith("00")) n = n.slice(2);
  if (n.startsWith("05") && n.length === 10) n = "966" + n.slice(1);
  else if (n.startsWith("5") && n.length === 9) n = "966" + n;
  return n;
}

// يرسل قالب واتساب لرقم واحد ويرجع { ok, error }
function waSend_(to, template, values) {
  const token = PropertiesService.getScriptProperties().getProperty("WA_TOKEN");
  if (!token) return { ok: false, error: "no_token" };
  const num = waPhone_(to);
  if (num.length < 11) return { ok: false, error: "phone" };
  const params = values.map(v => ({ type: "text", text: String(v == null || v === "" ? "-" : v).replace(/[\n\t]+/g, " ").replace(/ {4,}/g, "   ").slice(0, 900) }));
  const r = UrlFetchApp.fetch("https://graph.facebook.com/v21.0/" + WA_PHONE_ID + "/messages", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify({ messaging_product: "whatsapp", to: num, type: "template",
      template: { name: template, language: { code: "ar" }, components: [{ type: "body", parameters: params }] } })
  });
  if (r.getResponseCode() >= 300) { console.log("WA " + num + ": " + r.getContentText()); return { ok: false, error: "wa" }; }
  return { ok: true };
}

function waNotify_(o) {
  if (!WA_TO) return;
  const vals = [o.id, o.sufra, o.total, [o.name, o.district, o.phone].filter(Boolean).join(" - "), waDate_(o.date)];
  WA_TO.split(",").map(x => x.trim()).filter(Boolean).forEach(to => waSend_(to, WA_TEMPLATE, vals));
}

// تجربة: شغّلها من المحرر عشان توصل رسالة تجريبية
function testWhatsApp() {
  waNotify_({ id: "000000", sufra: "سفرة 2 (تكفي 8 - 10 أشخاص)", total: "891.65 ريال", name: "تجربة", district: "الرمال", phone: "0500000000", date: "2026-11-30 الساعة 4:00 م" });
}

// شاشة الكاشير تقرأ آخر الطلبات (تحتاج كلمة السر)
function off_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("off") || "[]"); } catch (x) { return []; }
}

function doGet(e) {
  // صفحة الطلب تقرأ الأصناف الغير متوفرة (بدون كلمة سر، ما فيها بيانات عملاء)
  if (e.parameter.action === "menu") return json_({ ok: true, off: off_() });
  if ((e.parameter.key || "") !== SECRET) return json_({ ok: false, error: "key" });
  const v = sheet_().getDataRange().getValues();
  v.shift();
  const tz = "Asia/Riyadh";
  const fmtDate = x => x instanceof Date ? Utilities.formatDate(x, tz, "yyyy-MM-dd") : String(x);
  const orders = v.slice(-300).map(r => ({
    id: String(r[0]),
    time: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
    status: r[2], sufra: r[3], items: r[4], total: r[5],
    name: r[6], phone: String(r[7]), contact: r[8],
    date: fmtDate(r[9]), notes: r[10], lang: r[11], district: r[12] || "", naddr: r[13] || "", maplink: r[14] || ""
  })).reverse();
  return json_({ ok: true, orders: orders, off: off_() });
}
