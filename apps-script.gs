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
const PAY_TRANSFER_TEMPLATE = "order_payment_transfer";   // تحويل بنكي فقط
const PAY_ONLINE_TEMPLATE = "order_payment_online";       // رابط دفع فقط
const PAY_DEFAULT = { transfer: true, online: false };      // طرق الدفع تتغير من شاشة الكاشير ← الإعدادات
const PAY_REMIND_H = 2;

// رسائل العملاء (إيصالات الدفع وغيرها) توصل للموظفين على أرقام WA_TO
const WA_WABA_ID = "861362143321841";          // حساب واتساب "مطعم كرزة"
const FWD_IMAGE_TEMPLATE = "customer_msg_image";
const FWD_DOC_TEMPLATE = "customer_msg_doc";
const FWD_TEXT_TEMPLATE = "customer_msg_text";                        // تذكير الدفع يتكرر كل كم ساعة لين يندفع الطلب
// رسائل حالة الطلب للعميل
const ST_TEMPLATES = { "مدفوع": "order_paid_confirm", "مجدول": "order_scheduled" };   // تم التسليم: بدون رسالة

// ملخص الطلبات للموظفين (على أرقام WA_TO) كل كم ساعة
const SUMMARY_TEMPLATE = "orders_summary";
const SUMMARY_EVERY_H = 5;
const SUMMARY_QUIET = [0, 9];                  // ما يرسل من 12 الليل لين 9 الصبح

// ربط C4D (طلب مندوب تلقائي). التوكن ما ينكتب هنا: Script properties باسم C4D_TOKEN
const C4D_BASE = "https://prod-api.callme4d.com";   // التشغيل الفعلي (التجربة: https://api.callme4d.com)
const C4D_STORE = 3642;
const C4D_BRANCH = 2700;
const C4D_BEFORE_MIN = 60;                     // المندوب قبل موعد العميل بكذا دقيقة

const SHEET_NAME = "الطلبات";
const HEADERS = ["رقم الطلب", "وقت الطلب", "الحالة", "السفرة", "الأصناف", "الإجمالي",
                 "الاسم", "الجوال", "طريقة التواصل", "تاريخ الجاذرينج", "ملاحظات", "لغة العميل", "الحي", "العنوان الوطني", "رابط الموقع",
                 "خط العرض", "خط الطول", "C4D رقم", "C4D الحالة", "C4D المندوب", "C4D التكلفة", "C4D موعد المندوب",
                 "رابط الدفع", "آخر رسالة دفع", "آخر رسالة من العميل"];
const STATUSES = ["جديد", "بانتظار الدفع", "مدفوع", "مجدول", "تم التسليم", "ملغي", "مؤكد", "جاهز"];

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

  // واتساب: بدون قفل، عشان ميتا ياخذ الرد بسرعة وما يتعطل استقبال رسائل العملاء
  if (d.object === "whatsapp_business_account") {
    const hasMsg = (d.entry || []).some(en => (en.changes || []).some(ch => ch.value && ch.value.messages));
    try {   // سجل مختصر لآخر الويب هوكات (للتشخيص من شاشة الكاشير)
      const c = CacheService.getScriptCache();
      const sum = (d.entry || []).map(en => (en.changes || []).map(ch => { const v = ch.value || {};
        return { f: ch.field, pid: v.metadata && v.metadata.phone_number_id, m: (v.messages || []).map(m => m.type), s: (v.statuses || []).length }; })).flat();
      const log = JSON.parse(c.get("hookLog") || "[]"); log.unshift({ t: new Date().toISOString(), sum: sum }); c.put("hookLog", JSON.stringify(log.slice(0, 30)), 21600);
    } catch (x) {}
    if (hasMsg) { try { waIncoming_(d); } catch (x) { console.log("waIncoming: " + x); } }
    return json_({ ok: true });   // تحديثات الحالة (وصلت/انقرت) ما نحتاجها
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ ok: false, error: "busy" });
  try {
    if (d.secret_key != null && d.partner_order_id != null) return json_(c4dWebhook_(d));   // تحديث حالة من C4D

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
      if (link && (!/^https:\/\/\S+$/i.test(link) || link.length > 500)) return json_({ ok: false, error: "link" });
      const last = sh.getLastRow();
      if (last < 2) return json_({ ok: false, error: "not_found" });
      const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(d.id));
      if (i < 0) return json_({ ok: false, error: "not_found" });
      const r = sh.getRange(i + 2, 1, 1, HEADERS.length).getValues()[0];
      const res = payMsg_(r, link);
      if (res.ok) sh.getRange(i + 2, 23, 1, 2).setValues([[link || "تحويل", new Date()]]);   // للتذكير كل ساعتين
      return json_(res);
    }

    if (d.action === "contact") {   // بدء محادثة مع عميل الطلب بقالب
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      const row = findRow_(sh, d.id);
      if (!row) return json_({ ok: false, error: "not_found" });
      const r = sh.getRange(row, 1, 1, 8).getValues()[0];
      const res = waSend_(r[7], CONTACT_TEMPLATE, [r[6], r[0]]);
      if (res.ok) { try { const rows = chatSheet_(); const lr = rows.getLastRow(); rows.getRange(lr, 3).setValue(clean_(r[6], 80)); rows.getRange(lr, 8).setValue(String(r[0])); } catch (x) {} }
      return json_(res);
    }

    if (d.action === "reply") {
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      return json_(chatReply_(d.phone, d.text));
    }

    if (d.action === "paycfg") {   // الكاشير يغيّر طرق الدفع المتاحة
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      const c = { transfer: !!d.transfer, online: !!d.online };
      PropertiesService.getScriptProperties().setProperty("payCfg", JSON.stringify(c));
      return json_({ ok: true, pay: c });
    }

    if (d.action === "c4d" || d.action === "c4dcancel" || d.action === "c4dsync") {
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      const row = findRow_(sh, d.id);
      if (!row) return json_({ ok: false, error: "not_found" });
      if (d.action === "c4d") return json_(c4dCreate_(sh, row, d));
      if (d.action === "c4dcancel") return json_(c4dCancel_(sh, row));
      return json_(c4dSync_(sh, row));
    }

    if (d.action === "status") {
      if (d.key !== SECRET) return json_({ ok: false, error: "key" });
      if (STATUSES.indexOf(d.status) < 0) return json_({ ok: false, error: "status" });
      const last = sh.getLastRow();
      if (last < 2) return json_({ ok: false, error: "not_found" });
      const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(d.id));
      if (i < 0) return json_({ ok: false, error: "not_found" });
      const prev = sh.getRange(i + 2, 3).getValue();
      sh.getRange(i + 2, 3).setValue(d.status);
      let wa = null, c4d = null;
      if (prev !== d.status) { try { wa = customerStatus_(sh, i + 2, d.status); } catch (x) {} }
      if (d.status === "مدفوع" && prev !== "مدفوع" && prev !== "مجدول") {   // بعد الدفع: جدولة المندوب تلقائي قبل موعد العميل بساعة
        try { c4d = c4dCreate_(sh, i + 2, {}); } catch (x) { c4d = { ok: false, error: String(x).slice(0, 100) }; }
      }
      return json_({ ok: true, wa: wa, c4d: c4d });
    }

    const o = d.order || {};
    if (!o.name || !o.phone || !o.sufra) return json_({ ok: false, error: "missing" });
    sh.appendRow([
      clean_(o.id, 20), new Date(), "بانتظار الدفع",   // القبول تلقائي
      clean_(o.sufra), clean_(o.items, 3000), clean_(o.total, 200),
      clean_(o.name, 120), "'" + String(o.phone).replace(/[^0-9+\s]/g, "").slice(0, 20), clean_(o.contact, 20),
      clean_(o.date, 40), clean_(o.notes, 1000), clean_(o.lang, 20), clean_(o.district, 100),
      clean_(o.naddr, 40), /^https:\/\/\S+$/i.test(String(o.maplink || "")) ? String(o.maplink).slice(0, 500) : "",
      coord_(o.lat, 15, 33), coord_(o.lng, 34, 56)
    ]);
    try { notify_(o); } catch (x) {}   // فشل التنبيه ما يوقف حفظ الطلب
    try { waNotify_(o); } catch (x) {}
    try {   // قبول تلقائي: رسالة الدفع توصل العميل على طول (والتذكير كل ساعتين)
      const row = sh.getLastRow();
      const r = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      const res = payMsg_(r, "");
      if (res.ok) sh.getRange(row, 23, 1, 2).setValues([["تحويل", new Date()]]);
    } catch (x) { console.log("autoPay: " + x); }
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
function waSend_(to, template, values, header) {
  const token = PropertiesService.getScriptProperties().getProperty("WA_TOKEN");
  if (!token) return { ok: false, error: "no_token" };
  const num = waPhone_(to);
  if (num.length < 11) return { ok: false, error: "phone" };
  const params = values.map(v => ({ type: "text", text: String(v == null || v === "" ? "-" : v).replace(/[\n\t]+/g, " ").replace(/ {4,}/g, "   ").slice(0, 900) }));
  const r = UrlFetchApp.fetch("https://graph.facebook.com/v21.0/" + WA_PHONE_ID + "/messages", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify({ messaging_product: "whatsapp", to: num, type: "template",
      template: { name: template, language: { code: "ar" }, components: (header ? [{ type: "header", parameters: [header] }] : []).concat([{ type: "body", parameters: params }]) } })
  });
  if (r.getResponseCode() >= 300) { console.log("WA " + num + ": " + r.getContentText()); return { ok: false, error: "wa" }; }
  if (!staffNums_().includes(num)) { try { chatLog_(num, "", "out", "template", (TPL_LABELS[template] || template) + "\n" + values.join(" · "), "", ""); } catch (x) {} }
  return { ok: true };
}

function staffNums_() { return WA_TO.split(",").map(x => waPhone_(x.trim())).filter(Boolean); }

function waNotify_(o) {
  if (!WA_TO) return;
  const vals = [o.id, o.sufra, o.total, [o.name, o.district, o.phone].filter(Boolean).join(" - "), waDate_(o.date)];
  WA_TO.split(",").map(x => x.trim()).filter(Boolean).forEach(to => waSend_(to, WA_TEMPLATE, vals));
}

// تجربة: شغّلها من المحرر عشان توصل رسالة تجريبية
function testWhatsApp() {
  waNotify_({ id: "000000", sufra: "سفرة 2 (تكفي 8 - 10 أشخاص)", total: "891.65 ريال", name: "تجربة", district: "الرمال", phone: "0500000000", date: "2026-11-30 الساعة 4:00 م" });
}

// رسالة واتساب للعميل لما تتغير حالة طلبه (مدفوع / مجدول / تم التسليم)
function customerStatus_(sh, row, status) {
  const tpl = ST_TEMPLATES[status];
  if (!tpl) return null;
  const r = sh.getRange(row, 1, 1, 10).getValues()[0];
  const day = r[9] instanceof Date ? Utilities.formatDate(r[9], "Asia/Riyadh", "yyyy-MM-dd") : String(r[9]);
  if (status === "مدفوع") {   // شكر + تفاصيل الطلب للتأكيد
    const ordered = r[1] instanceof Date ? waDate_(Utilities.formatDate(r[1], "Asia/Riyadh", "yyyy-MM-dd")) : String(r[1] || "-");
    const items = String(r[4] || "-").split(/\n+/).map(x => x.trim()).filter(Boolean).join("، ");
    const res = waSend_(r[7], tpl, [r[6], r[0], r[3], items, r[5], ordered, waDate_(day)]);
    if (res.ok) return res;
    return waSend_(r[7], "order_paid", [r[6], r[0], waDate_(day)]);   // احتياط لو القالب الجديد ما اعتمد
  }
  const vals = status === "تم التسليم" ? [r[6], r[0]] : [r[6], r[0], waDate_(day)];
  return waSend_(r[7], tpl, vals);
}

// ===================== ملخص الطلبات للموظفين =====================
function summaryText_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return null;
  const v = sh.getRange(2, 1, last - 1, 10).getValues();
  const map = { "مؤكد": "بانتظار الدفع", "جاهز": "مدفوع" };
  const counts = { "جديد": 0, "بانتظار الدفع": 0, "مدفوع": 0, "مجدول": 0 };
  const list = [];
  v.forEach(r => {
    const st = map[r[2]] || r[2];
    if (!(st in counts)) return;
    counts[st]++;
    const day = r[9] instanceof Date ? Utilities.formatDate(r[9], "Asia/Riyadh", "yyyy-MM-dd") : String(r[9]);
    list.push({ day: day, txt: "#" + r[0] + " " + String(r[6]).split(" ")[0] + " · " + waDate_(day) + " · " + st });
  });
  if (!list.length) return null;
  list.sort((a, b) => a.day < b.day ? -1 : 1);
  let items = list.map(x => x.txt).join(" | ");
  if (items.length > 850) items = items.slice(0, 840) + " …";
  const now = Utilities.formatDate(new Date(), "Asia/Riyadh", "yyyy-MM-dd") + " الساعة " + Utilities.formatDate(new Date(), "Asia/Riyadh", "h:mm") + (+Utilities.formatDate(new Date(), "Asia/Riyadh", "H") >= 12 ? " م" : " ص");
  return [waDate_(now), counts["جديد"], counts["بانتظار الدفع"], counts["مدفوع"], counts["مجدول"], items];
}

// يشتغل كل ساعة (عامل تفعيل)، ويرسل إذا مر 5 ساعات من آخر ملخص وبرا ساعات الهدوء
function ordersSummary() {
  const h = +Utilities.formatDate(new Date(), "Asia/Riyadh", "H");
  if (h >= SUMMARY_QUIET[0] && h < SUMMARY_QUIET[1]) return;
  try { payReminders_(); } catch (x) { console.log("payReminders: " + x); }
  const p = PropertiesService.getScriptProperties();
  const lastAt = +(p.getProperty("summaryAt") || 0);
  if (Date.now() - lastAt < (SUMMARY_EVERY_H * 60 - 5) * 60000) return;
  const vals = summaryText_();
  p.setProperty("summaryAt", String(Date.now()));
  if (!vals || !WA_TO) return;
  WA_TO.split(",").map(x => x.trim()).filter(Boolean).forEach(to => waSend_(to, SUMMARY_TEMPLATE, vals));
}

function payCfg_() {
  try { const c = JSON.parse(PropertiesService.getScriptProperties().getProperty("payCfg") || "null"); if (c) return c; } catch (x) {}
  return PAY_DEFAULT;
}

// رسالة الدفع للعميل حسب طرق الدفع المفعّلة في الإعدادات
function payMsg_(r, link) {
  const c = payCfg_();
  const day = r[9] instanceof Date ? Utilities.formatDate(r[9], "Asia/Riyadh", "yyyy-MM-dd") : String(r[9]);
  const base = [r[6], r[0], r[5], waDate_(day)];
  const useLink = c.online && /^https:\/\/\S+$/i.test(link || "");
  if (useLink && c.transfer) return waSend_(r[7], PAY_TEMPLATE, base.concat([link]));
  if (useLink) {
    const res = waSend_(r[7], PAY_ONLINE_TEMPLATE, base.concat([link]));
    return res.ok ? res : waSend_(r[7], PAY_TEMPLATE, base.concat([link]));   // احتياط لين يعتمد القالب
  }
  if (!c.transfer) return { ok: false, error: "no_method" };
  const res = waSend_(r[7], PAY_TRANSFER_TEMPLATE, base);
  return res.ok ? res : waSend_(r[7], PAY_TEMPLATE, base.concat(["غير متوفر حالياً، الدفع بالتحويل البنكي"]));   // احتياط لين يعتمد القالب
}

// تذكير الدفع: يعيد رسالة الدفع للعميل كل ساعتين ما دام الطلب "بانتظار الدفع"
// ويوقف لما يندفع الطلب أو يتغير حالته أو يفوت موعد التوصيل
function payReminders_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const v = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const now = Date.now();
  v.forEach((r, i) => {
    if (r[2] !== "بانتظار الدفع" && r[2] !== "مؤكد") return;
    const link = String(r[22] || "");
    const sentAt = r[23] instanceof Date ? r[23].getTime() : 0;
    if (!link || !sentAt) return;   // "تحويل" = انرسلت بدون رابط                                  // ما انرسلت رسالة دفع أصلاً
    if (now - sentAt < (PAY_REMIND_H * 60 - 5) * 60000) return;
    const when = customerTime_(r[9]);
    if (when && when.getTime() <= now) return;                     // فات موعد التوصيل
    const res = payMsg_(r, /^https:/i.test(link) ? link : "");
    if (res.ok) sh.getRange(i + 2, 24).setValue(new Date());
  });
}

// شغّلها مرة وحدة من المحرر: تشغّل الملخص كل ساعة (والإرسال كل 5 ساعات)
function setupSummaryTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "ordersSummary").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("ordersSummary").timeBased().everyHours(1).create();
  PropertiesService.getScriptProperties().deleteProperty("summaryAt");   // أول ملخص مع أول تشغيل خلال ساعة
}

// ===================== دردشة واتساب في شاشة الكاشير =====================
const CHAT_SHEET = "المحادثات";
const CONTACT_TEMPLATE = "order_contact";   // يفتح محادثة مع العميل لما تكون مقفلة (بعد 24 ساعة)
const TPL_LABELS = { order_payment_options: "💳 رسالة الدفع", order_payment_transfer: "💳 رسالة الدفع (تحويل)", order_payment_online: "💳 رسالة الدفع (رابط)",
  order_paid_confirm: "✅ تأكيد الدفع", order_contact: "📨 طلب تواصل", order_paid: "✅ تأكيد الدفع", order_scheduled: "🚚 تمت الجدولة" };

function chatSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CHAT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CHAT_SHEET);
    sh.appendRow(["الوقت", "الجوال", "الاسم", "الاتجاه", "النوع", "النص", "ملف", "رقم الطلب", "اسم الملف"]);
    sh.setFrozenRows(1); sh.setRightToLeft(true);
  }
  return sh;
}

function chatLog_(phone, name, dir, type, text, mediaId, orderId, fileName) {
  chatSheet_().appendRow([new Date(), "'" + phone, clean_(name, 80), dir, type, clean_(text, 2000), mediaId || "", orderId || "", clean_(fileName || "", 120)]);
  CacheService.getScriptCache().put("chatVer", String(Date.now()), 21600);   // الكاشير يعرف إن فيه جديد بدون ما يقرأ الشيت
}

function chatVer_() { return CacheService.getScriptCache().get("chatVer") || "0"; }

// قائمة المحادثات من الكاش لين تتغير (تخفف الضغط على Apps Script)
function chatListCached_() {
  const c = CacheService.getScriptCache(), ver = chatVer_();
  const hit = c.get("chatList_" + ver);
  if (hit) return JSON.parse(hit);
  const list = chatList_();
  try { c.put("chatList_" + ver, JSON.stringify(list), 21600); } catch (x) {}
  return list;
}

function chatRows_(max) {
  const sh = chatSheet_(); const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(max, last - 1);
  return sh.getRange(last - n + 1, 1, n, 9).getValues().map(r => ({
    t: r[0] instanceof Date ? r[0].getTime() : 0, phone: String(r[1]).replace(/^'/, ""), name: r[2], dir: r[3], type: r[4], text: r[5], media: r[6], order: r[7], file: r[8] }));
}

// قائمة المحادثات (آخر رسالة لكل رقم)
function chatList_() {
  const rows = chatRows_(3000); const by = {};
  rows.forEach(m => {
    const c = by[m.phone] || (by[m.phone] = { phone: m.phone, name: "", order: "", last: null, lastIn: 0, lastOut: 0 });
    if (m.name && m.dir === "in") c.name = m.name;
    if (m.order) c.order = m.order;
    c.last = m;
    if (m.dir === "in") c.lastIn = m.t; else c.lastOut = m.t;
  });
  return Object.values(by).sort((a, b) => b.last.t - a.last.t).slice(0, 100).map(c => ({
    phone: c.phone, name: c.name, order: c.order, t: c.last.t, dir: c.last.dir, text: String(c.last.text || c.last.type).slice(0, 80),
    needsReply: c.lastIn > c.lastOut, open: Date.now() - c.lastIn < 24 * 3600000 }));
}

function chatMsgs_(phone) {
  const ph = waPhone_(phone);
  return chatRows_(3000).filter(m => m.phone === ph).slice(-150);
}

// رد من شاشة الكاشير (نص حر، مسموح خلال 24 ساعة من آخر رسالة من العميل)
function chatReply_(phone, text) {
  const ph = waPhone_(phone); text = String(text || "").trim().slice(0, 4000);
  if (!text || ph.length < 11) return { ok: false, error: "empty" };
  const lastIn = chatRows_(3000).filter(m => m.phone === ph && m.dir === "in").pop();
  if (!lastIn || Date.now() - lastIn.t > 24 * 3600000) return { ok: false, error: "window" };
  const r = waGraph_(WA_PHONE_ID + "/messages", { method: "post", contentType: "application/json",
    payload: JSON.stringify({ messaging_product: "whatsapp", to: ph, type: "text", text: { body: text } }) });
  if (r.getResponseCode() >= 300) { console.log("reply " + r.getContentText()); return { ok: false, error: "wa" }; }
  chatLog_(ph, "", "out", "text", text, "", lastIn.order);
  return { ok: true };
}

// ملف من المحادثة (صورة/PDF) للكاشير
function chatMedia_(id) {
  const info = JSON.parse(waGraph_(id).getContentText());
  if (!info.url) return { ok: false, error: "gone" };
  const blob = waGraph_(info.url).getBlob();
  if (blob.getBytes().length > 8 * 1024 * 1024) return { ok: false, error: "big" };
  return { ok: true, mime: info.mime_type, data: Utilities.base64Encode(blob.getBytes()) };
}

// ===================== رسائل العملاء ← الموظفين =====================
function waVerifyToken_() {
  const p = PropertiesService.getScriptProperties();
  let t = p.getProperty("WA_VERIFY");
  if (!t) { t = "kz-" + Utilities.getUuid().replace(/-/g, "").slice(0, 20); p.setProperty("WA_VERIFY", t); }
  return t;
}

// شغّلها مرة من المحرر: تطبع رابط الويب هوك ورمز التحقق اللي ينحطون في إعدادات تطبيق ميتا
function waWebhookInfo() {
  console.log("Callback URL: " + ScriptApp.getService().getUrl().replace(/\/dev$/, "/exec"));
  console.log("Verify token: " + waVerifyToken_());
}

// شغّلها مرة من المحرر: تربط التطبيق بحساب واتساب عشان توصل رسائل العملاء
function waSubscribeApp() {
  const token = PropertiesService.getScriptProperties().getProperty("WA_TOKEN");
  const r = UrlFetchApp.fetch("https://graph.facebook.com/v21.0/" + WA_WABA_ID + "/subscribed_apps", {
    method: "post", muteHttpExceptions: true, headers: { Authorization: "Bearer " + token } });
  console.log(r.getResponseCode() + " " + r.getContentText());
}

function waGraph_(path, opt) {
  const token = PropertiesService.getScriptProperties().getProperty("WA_TOKEN");
  opt = opt || {}; opt.muteHttpExceptions = true; opt.headers = Object.assign({ Authorization: "Bearer " + token }, opt.headers || {});
  return UrlFetchApp.fetch(path.indexOf("http") === 0 ? path : "https://graph.facebook.com/v21.0/" + path, opt);
}

// ينزّل ملف العميل من واتساب ويرفعه من جديد عشان ينرسل للموظفين، ويرجع id الجديد
function waReupload_(mediaId) {
  const info = JSON.parse(waGraph_(mediaId).getContentText());
  if (!info.url) return null;
  const blob = waGraph_(info.url).getBlob().setContentType(info.mime_type || "application/octet-stream");
  const up = JSON.parse(waGraph_(WA_PHONE_ID + "/media", { method: "post", payload: { messaging_product: "whatsapp", type: info.mime_type, file: blob } }).getContentText());
  return up.id || null;
}

// يلقى آخر طلب للعميل من رقم جواله (يفضّل اللي بانتظار الدفع)
function orderByPhone_(sh, from) {
  const last = sh.getLastRow();
  if (last < 2) return null;
  const v = sh.getRange(2, 1, last - 1, 3).getValues().concat();
  const ph = sh.getRange(2, 8, last - 1, 1).getValues();
  let any = null;
  for (let i = v.length - 1; i >= Math.max(0, v.length - 400); i--) {
    if (waPhone_(ph[i][0]) !== from) continue;
    const st = v[i][2];
    if (st === "بانتظار الدفع" || st === "مؤكد") return { row: i + 2, id: String(v[i][0]) };
    if (!any && st !== "ملغي") any = { row: i + 2, id: String(v[i][0]) };
  }
  return any;
}

function waIncoming_(d) {
  const cache = CacheService.getScriptCache();
  (d.entry || []).forEach(en => (en.changes || []).forEach(ch => {
    const v = ch.value || {};
    if (!v.messages || (v.metadata && v.metadata.phone_number_id !== WA_PHONE_ID)) return;
    const name = (v.contacts && v.contacts[0] && v.contacts[0].profile && v.contacts[0].profile.name) || "";
    v.messages.forEach(m => {
      if (cache.get("wam_" + m.id)) return;          // ميتا يعيد الإرسال أحياناً
      cache.put("wam_" + m.id, "1", 21600);
      waForward_(m, name);
    });
  }));
}

function waForward_(m, profileName) {
  const sh = sheet_();
  const from = String(m.from || "");
  const ord = orderByPhone_(sh, from);
  const cust = ord ? sh.getRange(ord.row, 7).getValue() : profileName;
  const phone = from.replace(/^966/, "0");
  const orderTxt = ord ? "#" + ord.id : "ما لقينا له طلب";
  const types = { image: "📷 صورة", document: "📄 ملف", audio: "🎤 رسالة صوتية", video: "🎬 فيديو", sticker: "ملصق", location: "📍 موقع", contacts: "جهة اتصال" };
  let text = "", tpl = FWD_TEXT_TEMPLATE, header = null;
  if (m.type === "text") text = m.text.body;
  else if (m.type === "button") text = m.button.text;
  else if (m.type === "interactive") text = JSON.stringify(m.interactive).slice(0, 200);
  else if (m.type === "image" || m.type === "document") {
    const id = waReupload_(m[m.type].id);
    text = m[m.type].caption || (m.type === "image" ? "صورة (غالباً إيصال الدفع)" : "ملف: " + (m.document.filename || ""));
    if (id) {
      tpl = m.type === "image" ? FWD_IMAGE_TEMPLATE : FWD_DOC_TEMPLATE;
      header = m.type === "image" ? { type: "image", image: { id: id } } : { type: "document", document: { id: id, filename: m.document.filename || "receipt.pdf" } };
    }
  } else text = (types[m.type] || m.type) + "، افتح المحادثة مع العميل";
  const label = (m.type === "image" ? "📷 صورة" : m.type === "document" ? "📄 ملف" : "📩 رسالة") + " " + Utilities.formatDate(new Date(), "Asia/Riyadh", "h:mm") + (+Utilities.formatDate(new Date(), "Asia/Riyadh", "H") >= 12 ? " م" : " ص");
  const receipt = m.type === "image" || m.type === "document";   // الإيصالات بس تنرسل للموظفين، والباقي في دردشة الكاشير
  if (ord && receipt) sh.getRange(ord.row, 25).setValue(label);
  const media = (m.type === "image" || m.type === "document" || m.type === "audio" || m.type === "video") ? m[m.type].id : "";
  const inText = m.type === "text" ? m.text.body : m.type === "button" ? m.button.text : ((m[m.type] && m[m.type].caption) || (m.type === "location" ? "📍 " + m.location.latitude + "," + m.location.longitude : ""));
  try { chatLog_(from, profileName || cust, "in", m.type, inText, media, ord ? ord.id : "", m.type === "document" ? m.document.filename : ""); } catch (x) { console.log("chatLog " + x); }
  const vals = [cust || "-", phone, orderTxt, text || "-"];
  if (receipt) WA_TO.split(",").map(x => x.trim()).filter(Boolean).forEach(to => {
    const r = waSend_(to, tpl, vals, header);
    if (!r.ok && header) waSend_(to, FWD_TEXT_TEMPLATE, [vals[0], vals[1], vals[2], vals[3] + " (افتحها من واتساب كرزة)"]);
  });
  // رد تلقائي للعميل (مرة كل 30 دقيقة) — داخل نافذة الـ 24 ساعة ما يحتاج قالب
  const cache = CacheService.getScriptCache();
  if (!cache.get("ack_" + from)) {
    cache.put("ack_" + from, "1", 1800);
    const ack = receipt ? "وصلنا الإيصال ✅ بنراجعه ونأكد لك الدفع قريب. شكراً لاختيارك كرزة 🍒" : "وصلتنا رسالتك ✅ بيتواصل معك فريق كرزة قريب 🍒";
    waGraph_(WA_PHONE_ID + "/messages", { method: "post", contentType: "application/json",
      payload: JSON.stringify({ messaging_product: "whatsapp", to: from, type: "text", text: { body: ack } }) });
    try { chatLog_(from, "", "out", "auto", "🤖 " + ack, "", ord ? ord.id : ""); } catch (x) {}
  }
}

// ===================== C4D =====================
function coord_(v, lo, hi) { const n = parseFloat(v); return isFinite(n) && n >= lo && n <= hi ? Math.round(n * 1e6) / 1e6 : ""; }

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const i = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])).indexOf(String(id));
  return i < 0 ? 0 : i + 2;
}

function rowObj_(sh, row) {
  if (sh.getLastColumn() < HEADERS.length) sheet_();
  const r = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  return { r: r, id: String(r[0]), sufra: r[3], items: r[4], total: r[5], name: r[6], phone: r[7], date: r[9], notes: r[10],
           district: r[12], naddr: r[13], maplink: r[14], lat: r[15], lng: r[16], c4dId: r[17], c4dStatus: r[18] };
}

function c4dToken_() { return PropertiesService.getScriptProperties().getProperty("C4D_TOKEN") || ""; }

function c4dCall_(method, path, body) {
  const token = c4dToken_();
  if (!token) return { code: 0, data: { error: "no_token" } };
  const opt = { method: method, muteHttpExceptions: true, headers: { Authorization: "Bearer " + token, Accept: "application/json" } };
  if (body) { opt.contentType = "application/json"; opt.payload = JSON.stringify(body); }
  const res = UrlFetchApp.fetch(C4D_BASE + path, opt);
  let data = {}; try { data = JSON.parse(res.getContentText() || "{}"); } catch (x) { data = { error: "bad_response" }; }
  return { code: res.getResponseCode(), data: data };
}

// إحداثيات من رابط قوقل ماب (يفك الروابط المختصرة)
function coordsFromLink_(url) {
  const pick = u => {
    const m = String(u).match(/@(-?\d+\.\d+),(-?\d+\.\d+)/) || String(u).match(/[?&](?:q|query|ll|destination)=(-?\d+\.\d+)(?:,|%2C)\s*(-?\d+\.\d+)/i)
      || String(u).match(/!3d(-?\d+\.\d+)!4d(-?\d+\.\d+)/);
    return m ? { lat: coord_(m[1], 15, 33), lng: coord_(m[2], 34, 56) } : null;
  };
  let u = String(url || ""), c = pick(u);
  for (let i = 0; !c && i < 4 && /^https:\/\//i.test(u); i++) {
    try {
      const res = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true });
      const loc = res.getAllHeaders()["Location"] || res.getAllHeaders()["location"];
      if (!loc) { c = pick(res.getContentText().slice(0, 200000)); break; }
      u = loc; c = pick(u);
    } catch (x) { break; }
  }
  return c && c.lat !== "" && c.lng !== "" ? c : null;
}

// "2026-12-01 الساعة 8:00 م" بتوقيت الرياض → Date
function customerTime_(d) {
  if (d instanceof Date) return null;
  const m = String(d || "").match(/^(\d{4})-(\d{2})-(\d{2})\s+الساعة\s+(\d{1,2}):(\d{2})\s*([صم])/);
  if (!m) return null;
  let h = +m[4] % 12; if (m[6] === "م") h += 12;
  return Utilities.parseDate(m[1] + "-" + m[2] + "-" + m[3] + " " + ("0" + h).slice(-2) + ":" + m[5], "Asia/Riyadh", "yyyy-MM-dd HH:mm");
}

function c4dCreate_(sh, row, d) {
  const o = rowObj_(sh, row);
  if (o.c4dId && o.c4dStatus !== "cancelled") return { ok: false, error: "already", c4dId: o.c4dId };
  let lat = coord_(d.lat, 15, 33), lng = coord_(d.lng, 34, 56);
  if (lat === "" || lng === "") { lat = coord_(o.lat, 15, 33); lng = coord_(o.lng, 34, 56); }
  if ((lat === "" || lng === "") && /^https:\/\//i.test(String(d.link || ""))) {
    const c = coordsFromLink_(d.link);
    if (c) { lat = c.lat; lng = c.lng; }
  }
  if (lat === "" || lng === "") {
    const c = coordsFromLink_(o.maplink);
    if (c) { lat = c.lat; lng = c.lng; sh.getRange(row, 16, 1, 2).setValues([[lat, lng]]); }
  }
  if (lat === "" || lng === "") return { ok: false, error: "no_location" };
  let when = d.when ? new Date(d.when) : null;
  if (!when || isNaN(when)) { const ct = customerTime_(o.date); if (ct) when = new Date(ct.getTime() - C4D_BEFORE_MIN * 60000); }
  if (!when || isNaN(when)) return { ok: false, error: "no_time" };
  if (when.getTime() < Date.now()) return { ok: false, error: "past_time" };
  const phone = waPhone_(o.phone);
  if (!/^9665\d{8}$/.test(phone)) return { ok: false, error: "phone" };
  const custNotes = String(o.notes || "").replace(/^📍 الحي: [^\n]*\n?/, "").trim();
  const note = [
    "طلب كرزة #" + o.id + " · " + o.sufra,
    "موعد العميل: " + waDate_(o.date),
    "الحي: " + (o.district || "-") + (o.naddr ? " · العنوان الوطني: " + o.naddr : ""),
    String(o.items || "").replace(/\n/g, " | "),
    custNotes ? "ملاحظات العميل: " + custNotes : ""
  ].filter(Boolean).join("\n").slice(0, 1000);
  const body = {
    store: C4D_STORE, branch: C4D_BRANCH, note: note,
    payment: "card", orderCost: 0,                 // مدفوع مسبقاً: يظهر في C4D «مدفوع» والمندوب ما يحصّل شي
    recipientName: String(o.name || "عميل").slice(0, 100), recipientPhone: phone,
    recipientLat: lat, recipientLng: lng,
    deliveryDate: when.toISOString(), partner_order_id: o.id
  };
  const res = c4dCall_("post", "/v1/api-order/orders", body);
  if (res.code !== 200 || !res.data.id) { console.log("C4D create " + o.id + ": " + JSON.stringify(res)); return { ok: false, error: res.data.error || ("http_" + res.code) }; }
  const cost = res.data.deliveryCostPaidByStore ? res.data.deliveryCostPaidByStore.total : "";
  const whenTxt = Utilities.formatDate(when, "Asia/Riyadh", "yyyy-MM-dd HH:mm");
  sh.getRange(row, 18, 1, 5).setValues([[res.data.id, res.data.status || "pending", "", cost, whenTxt]]);
  const prevSt = sh.getRange(row, 3).getValue();
  sh.getRange(row, 3).setValue("مجدول");
  if (prevSt !== "مجدول") { try { customerStatus_(sh, row, "مجدول"); } catch (x) {} }
  return { ok: true, c4dId: res.data.id, c4dStatus: res.data.status || "pending", c4dCost: cost, c4dWhen: whenTxt, distance: res.data.storeBranchToClientDistance };
}

function c4dCancel_(sh, row) {
  const o = rowObj_(sh, row);
  if (!o.c4dId) return { ok: false, error: "no_c4d" };
  const res = c4dCall_("delete", "/v1/api-order/orders/" + encodeURIComponent(o.c4dId), { id: Number(o.c4dId) });
  if (res.code !== 200) { console.log("C4D cancel " + o.id + ": " + JSON.stringify(res)); return { ok: false, error: res.data.error || ("http_" + res.code) }; }
  sh.getRange(row, 19).setValue("cancelled");
  if (sh.getRange(row, 3).getValue() === "مجدول") sh.getRange(row, 3).setValue("مدفوع");
  return { ok: true, c4dStatus: "cancelled" };
}

function c4dSync_(sh, row) {
  const o = rowObj_(sh, row);
  const res = c4dCall_("get", "/v1/api-order/order?partnerOrderId=" + encodeURIComponent(o.id));
  if (res.code !== 200 || !res.data.id) return { ok: false, error: res.data.error || ("http_" + res.code) };
  const ci = res.data.courier_info;
  const courier = ci ? (ci.name || "") + (ci.phone ? " · " + ci.phone : "") : "";
  const cost = res.data.deliveryCostPaidByStore ? res.data.deliveryCostPaidByStore.total : sh.getRange(row, 21).getValue();
  sh.getRange(row, 18, 1, 4).setValues([[res.data.id, res.data.status || "", courier, cost]]);
  const cur = sh.getRange(row, 3).getValue();
  if (res.data.status === "delivered" && cur !== "ملغي" && cur !== "تم التسليم") {
    sh.getRange(row, 3).setValue("تم التسليم");
    try { customerStatus_(sh, row, "تم التسليم"); } catch (x) {}
  }
  return { ok: true, c4dId: res.data.id, c4dStatus: res.data.status, c4dCourier: courier, c4dCost: cost };
}

function c4dWebhook_(d) {
  const secret = PropertiesService.getScriptProperties().getProperty("C4D_HOOK_SECRET") || "";
  if (!secret || String(d.secret_key) !== secret) return { ok: false, error: "secret" };
  const sh = sheet_();
  const row = findRow_(sh, d.partner_order_id);
  if (!row) return { ok: false, error: "not_found" };
  sh.getRange(row, 18, 1, 2).setValues([[d.id || "", clean_(d.status, 40)]]);
  const cur = sh.getRange(row, 3).getValue();
  if (d.status === "delivered" && cur !== "ملغي" && cur !== "تم التسليم") {
    sh.getRange(row, 3).setValue("تم التسليم");
    try { customerStatus_(sh, row, "تم التسليم"); } catch (x) {}
  }
  try { c4dSync_(sh, row); } catch (x) {}           // اسم وجوال المندوب
  return { ok: true };
}

// شغّلها مرة وحدة من المحرر: تسوي مفتاح الـ Webhook وتطبع اللي ترسله لـ C4D
function c4dSetupWebhook() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty("C4D_HOOK_SECRET");
  if (!s) { s = Utilities.getUuid().replace(/-/g, ""); p.setProperty("C4D_HOOK_SECRET", s); }
  console.log("Webhook URL: " + ScriptApp.getService().getUrl());
  console.log("secret_key: " + s);
}

// تجربة الاتصال بـ C4D بدون إنشاء طلب
function c4dTestConnection() {
  const res = c4dCall_("get", "/v1/api/store-branch/branches/" + C4D_STORE);
  console.log(res.code + " " + JSON.stringify(res.data).slice(0, 800));
}

// شاشة الكاشير تقرأ آخر الطلبات (تحتاج كلمة السر)
function off_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("off") || "[]"); } catch (x) { return []; }
}

function doGet(e) {
  if (e.parameter["hub.mode"] === "subscribe") {   // تحقق ميتا من رابط الويب هوك
    const ok = e.parameter["hub.verify_token"] === waVerifyToken_();
    return ContentService.createTextOutput(ok ? String(e.parameter["hub.challenge"] || "") : "forbidden");
  }
  // صفحة الطلب تقرأ الأصناف الغير متوفرة (بدون كلمة سر، ما فيها بيانات عملاء)
  if (e.parameter.action === "menu") return json_({ ok: true, off: off_() });
  if ((e.parameter.key || "") !== SECRET) return json_({ ok: false, error: "key" });
  if (e.parameter.action === "hooks") return json_({ ok: true, log: JSON.parse(CacheService.getScriptCache().get("hookLog") || "[]") });
  if (e.parameter.action === "ver") { const l = chatListCached_(); return json_({ ok: true, ver: chatVer_(), need: l.filter(c => c.needsReply).length }); }
  if (e.parameter.action === "chats") return json_({ ok: true, ver: chatVer_(), chats: chatListCached_() });
  if (e.parameter.action === "chat") return json_({ ok: true, msgs: chatMsgs_(e.parameter.phone) });
  if (e.parameter.action === "media") return json_(chatMedia_(String(e.parameter.id || "").replace(/\D/g, "")));
  const v = sheet_().getDataRange().getValues();
  v.shift();
  const tz = "Asia/Riyadh";
  const fmtDate = x => x instanceof Date ? Utilities.formatDate(x, tz, "yyyy-MM-dd") : String(x);
  const orders = v.slice(-300).map(r => ({
    id: String(r[0]),
    time: r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
    status: r[2], sufra: r[3], items: r[4], total: r[5],
    name: r[6], phone: String(r[7]), contact: r[8],
    date: fmtDate(r[9]), notes: r[10], lang: r[11], district: r[12] || "", naddr: r[13] || "", maplink: r[14] || "",
    lat: r[15] || "", lng: r[16] || "", c4dId: r[17] || "", c4dStatus: r[18] || "", c4dCourier: r[19] || "", c4dCost: r[20] || "", c4dWhen: r[21] || "", custMsg: r[24] || ""
  })).reverse();
  let chatsNeed = 0; try { chatsNeed = chatListCached_().filter(c => c.needsReply).length; } catch (x) {}
  return json_({ ok: true, orders: orders, off: off_(), pay: payCfg_(), chatsNeed: chatsNeed });
}
