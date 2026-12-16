// ===================================================================
//  متجر التوامان — الخادم (Google Apps Script + Google Sheets)
//  حسابات، أدوار، نقاط، مخزون، عروض، بائعين شركاء بعمولة، نسخ احتياطي
// ===================================================================
/* ---------- إعدادات ---------- */
// لو أنشأت Apps Script من script.google.com (مش من جوه الشيت) الصق هنا ID الشيت:
// الـ ID هو الجزء بين /d/ و /edit في رابط الشيت. لو فتحته من الإضافات > Apps Script سيبه فاضي.
const SHEET_ID = "";
const OWNER_EMAIL = "moamenaltwam@gmail.com";          // صاحب النظام (الوحيد اللي بياخد صلاحية الإدارة)
const GOOGLE_CLIENT_ID = "PASTE_GOOGLE_CLIENT_ID_HERE"; // من Google Cloud Console
const POINTS_BLOCK = 100;      // كل 100 نقطة
const EGP_PER_BLOCK = 50;      // = 50 جنيه خصم
const REFERRAL_POINTS = 1;     // نقطة لكل طلب يتم تسليمه لشخص دخل عن طريقك
const COMMISSION_RATE = 0.10;  // عمولة المنصة على منتجات البائعين الشركاء (10%)
const SESSION_DAYS = 30;
const PAYMENT_METHODS = ["الدفع عند الاستلام"];   // أضف طرق دفع هنا لما تتربط
const STATUSES = ["جديد", "تم التأكيد", "تم الشحن", "تم التسليم", "ملغي"];
const GIFT_REQ_STATUSES = ["جديد", "تم التسليم", "مرفوض"];
const OFFER_TYPES = ["عرض", "خصم", "إعلان"];
const SERVICE_TYPES = ["فتح رسمي للجهاز (تسجيل وسداد ضريبة الجهاز)", "سوفتوير وفلاش عن بعد", "إنشاء حساب جوجل", "استرجاع حساب جوجل (للمالك)", "حماية وتأمين الجهاز", "أخرى"];
const SERVICE_STATUSES = ["جديد", "جاري التنفيذ", "تم", "مرفوض"];
const DEFAULT_CATS = ["إكسسوارات", "أجهزة", "شاشات LCD", "بطاريات", "تاتشات", "فلات شحن", "كاميرات", "بصمات", "هاوس وظهر", "ميدل", "فريم شاشة", "أدوات صيانة", "عدسات", "صيانة", "سوفتوير"];
const SHIPPING_COMPANIES = ["Bosta", "Mylerz", "Aramex", "ShipBlu", "توصيل خاص"];
const SHIPPING_API_ENABLED = false; // true بعد ما تكتب createShipment_ بمفاتيح شركة الشحن
/* ---------- هيكل الجداول ---------- */
const SCHEMA = {
  users:    ["id","email","phone","name","role","approved","passHash","salt","refCode","referredBy","points","createdAt","storeName","storeDesc","username"],
  products: ["id","name","category","icon","price","wholesale","stock","active","sellerId","image"],
  orders:   ["id","createdAt","userId","name","phone","city","address","items","subtotal","discount","pointsUsed","total","payment","status","shipCompany","tracking","notes","pointsAwarded","collected"],
  offers:   ["id","title","text","type","active","createdAt"],
  gifts:    ["id","name","points","stock","active"],
  giftReq:  ["id","createdAt","userId","name","phone","giftId","giftName","points","status"],
  payouts:  ["id","createdAt","sellerId","amount","note"],
  services: ["id","createdAt","userId","name","phone","type","device","imei","details","status"],
  posts:    ["id","title","body","category","active","createdAt"],
  settings: ["key","value"],
  sessions: ["token","userId","expires"]
};
const NUM  = { users:["points"], products:["price","wholesale","stock"], orders:["subtotal","discount","pointsUsed","total"], gifts:["points","stock"], giftReq:["points"], payouts:["amount"], sessions:["expires"] };
const BOOL = { users:["approved"], products:["active"], orders:["pointsAwarded","collected"], offers:["active"], gifts:["active"], posts:["active"] };
const PHONE_KEYS = ["phone"];
const EDITABLE = {
  products: ["name","category","icon","price","wholesale","stock","active","image"],
  offers:   ["title","text","type","active"],
  gifts:    ["name","points","stock","active"],
  posts:    ["title","body","category","active"]
};
/* ---------- أدوات قاعدة البيانات (Sheets) ---------- */
function ss_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (!ss && SHEET_ID) ss = SpreadsheetApp.openById(SHEET_ID);
  if (!ss) throw new Error("الكود غير مربوط بالشيت: افتح Apps Script من داخل الشيت (الإضافات)، أو الصق SHEET_ID في أول الكود");
  return ss;
}
function db_(name) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SCHEMA[name]);
    sh.setFrozenRows(1);
    SCHEMA[name].forEach(function (k, i) {          // أرقام الموبايل والتتبع تفضل نص (عشان الصفر)
      if (k === "phone" || k === "tracking") sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat("@");
    });
  }
  return sh;
}
function normPhone_(v) {
  let s = String(v == null ? "" : v).replace(/\D/g, "");
  if (s.length === 10 && s[0] === "1") s = "0" + s;
  return s;
}
function isTrue_(v) { return v === true || String(v).toUpperCase() === "TRUE"; }
function all_(name) {
  const v = db_(name).getDataRange().getValues();
  const keys = SCHEMA[name], num = NUM[name] || [], bool = BOOL[name] || [];
  const out = [];
  for (let i = 1; i < v.length; i++) {
    const o = { _row: i + 1 };
    keys.forEach(function (k, j) {
      let x = v[i][j];
      if (x instanceof Date) x = x.toISOString();
      if (num.indexOf(k) >= 0) x = Number(x) || 0;
      else if (bool.indexOf(k) >= 0) x = isTrue_(x);
      else if (PHONE_KEYS.indexOf(k) >= 0) x = normPhone_(x);
      else x = String(x == null ? "" : x);
      o[k] = x;
    });
    out.push(o);
  }
  return out;
}
function cell_(v) {
  if (typeof v === "string" && /^[=+\-@\t\r]/.test(v)) return "'" + v;   // منع حقن المعادلات
  if (v !== null && typeof v === "object" && !(v instanceof Date)) return JSON.stringify(v);
  return v;
}
function row_(name, o) { return SCHEMA[name].map(function (k) { return cell_(o[k] === undefined ? "" : o[k]); }); }
function add_(name, o) { db_(name).appendRow(row_(name, o)); }
function save_(name, o) { const h = SCHEMA[name]; db_(name).getRange(o._row, 1, 1, h.length).setValues([row_(name, o)]); }
function del_(name, o) { db_(name).deleteRow(o._row); }
/* ---------- الإعدادات (تتعدل من لوحة الإدارة) ---------- */
function getSetting_(k, def) {
  const r = all_("settings").find(function (x) { return x.key === k; });
  return r && r.value !== "" ? r.value : def;
}
function setSetting_(k, v) {
  const r = all_("settings").find(function (x) { return x.key === k; });
  if (r) { r.value = v; save_("settings", r); } else add_("settings", { key: k, value: v });
}
function catsList_() {
  const v = String(getSetting_("cats", DEFAULT_CATS.join("|"))).split("|").map(function (x) { return x.trim(); }).filter(Boolean);
  return v.length ? v : DEFAULT_CATS;
}
function paymentMethods_() {
  const v = String(getSetting_("payments", PAYMENT_METHODS.join("|"))).split("|").map(function (x) { return x.trim(); }).filter(Boolean);
  return v.length ? v : PAYMENT_METHODS;
}
/* ---------- أدوات عامة ---------- */
function fail_(msg, auth) { const e = new Error(msg); e.user = true; e.auth = !!auth; throw e; }
function clip_(s, n) { return String(s == null ? "" : s).trim().slice(0, n); }
function id_() { return "i" + Utilities.getUuid().replace(/-/g, "").slice(0, 8); }
function now_() { return new Date().toISOString(); }
function esc_(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }
function locked_(fn) {
  const l = LockService.getScriptLock();
  l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}
function mail_(subject, html, attachments) {
  try {
    const o = { to: OWNER_EMAIL, subject: subject, htmlBody: html };
    if (attachments) o.attachments = attachments;
    MailApp.sendEmail(o);
  } catch (e) { console.error("mail: " + e); }
}
function isOwnerEmail_(email) { return String(email || "").toLowerCase() === OWNER_EMAIL.toLowerCase(); }
function bytesToHex_(b) { return b.map(function (x) { return ((x < 0 ? x + 256 : x)).toString(16).padStart(2, "0"); }).join(""); }
function hash_(pw, salt) {
  let h = salt + pw;
  for (let i = 0; i < 1000; i++) h = bytesToHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8));
  return "h" + h;
}
function pub_(u) {
  return { id: u.id, name: u.name, email: u.email, phone: u.phone, role: u.role, approved: u.approved, refCode: u.refCode, points: u.points, storeName: u.storeName, storeDesc: u.storeDesc, username: u.username };
}
function genRef_(users) {
  const A = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  for (;;) {
    let c = ""; for (let i = 0; i < 6; i++) c += A[Math.floor(Math.random() * A.length)];
    if (!users.some(function (u) { return u.refCode === c; })) return c;
  }
}
/* ---------- الجلسات ---------- */
function newSession_(userId) {
  const t = Utilities.getUuid() + Utilities.getUuid();
  add_("sessions", { token: t, userId: userId, expires: Date.now() + SESSION_DAYS * 864e5 });
  CacheService.getScriptCache().put("s_" + t, userId, 21600);
  return t;
}
function auth_(d) {
  const t = String(d.token || "");
  if (!t) fail_("سجّل الدخول أولاً", true);
  const cache = CacheService.getScriptCache();
  let uid = cache.get("s_" + t);
  if (!uid) {
    const s = all_("sessions").find(function (x) { return x.token === t; });
    if (!s || s.expires < Date.now()) fail_("انتهت الجلسة، سجّل الدخول مرة أخرى", true);
    uid = s.userId; cache.put("s_" + t, uid, 21600);
  }
  const u = all_("users").find(function (x) { return x.id === uid; });
  if (!u) fail_("الحساب غير موجود", true);
  return u;
}
function owner_(d) {
  const u = auth_(d);
  if (u.role !== "owner" || !isOwnerEmail_(u.email)) fail_("غير مسموح");
  return u;
}
function logout(d) {
  const t = String(d.token || "");
  const s = all_("sessions").find(function (x) { return x.token === t; });
  if (s) del_("sessions", s);
  CacheService.getScriptCache().remove("s_" + t);
  return { ok: true };
}
/* ---------- التسجيل والدخول ---------- */
const SELF_ROLES = ["customer", "shop", "seller"];
function createUser_(f) {
  const users = all_("users");
  const ref = f.ref ? users.find(function (u) { return u.refCode === String(f.ref).trim().toUpperCase(); }) : null;
  const u = {
    id: id_(), email: f.email || "", phone: f.phone || "", name: f.name, role: f.role,
    approved: f.role === "customer" || f.role === "owner",
    passHash: f.passHash || "", salt: f.salt || "", refCode: genRef_(users),
    referredBy: ref ? ref.id : "", points: 0, createdAt: now_(),
    storeName: f.storeName || "", storeDesc: f.storeDesc || "", username: f.username || ""
  };
  add_("users", u);
  return u;
}
function checkProfile_(d, needPassword) {
  const name = clip_(d.name, 80), phone = normPhone_(d.phone);
  if (name.length < 2) fail_("اكتب الاسم");
  if (!/^01[0-9]{9}$/.test(phone)) fail_("رقم الموبايل لازم يكون 11 رقم يبدأ بـ 01");
  if (needPassword && String(d.password || "").length < 6) fail_("كلمة السر 6 أحرف على الأقل");
  if (SELF_ROLES.indexOf(d.role) < 0) fail_("نوع الحساب غير صحيح");
  const storeName = clip_(d.storeName, 60);
  if (d.role === "seller" && storeName.length < 2) fail_("اكتب اسم متجرك");
  return { name: name, phone: phone, storeName: d.role === "seller" ? storeName : "", storeDesc: d.role === "seller" ? clip_(d.storeDesc, 200) : "" };
}
function registerPhone(d) {
  return locked_(function () {
    const p = checkProfile_(d, true);
    if (all_("users").some(function (u) { return u.phone === p.phone; })) fail_("الرقم ده مسجل قبل كده، سجّل دخول");
    const salt = "s" + Utilities.getUuid().replace(/-/g, "").slice(0, 16);
    const u = createUser_({ name: p.name, phone: p.phone, role: d.role, ref: d.ref, storeName: p.storeName, storeDesc: p.storeDesc, passHash: hash_(String(d.password), salt), salt: salt });
    mail_("حساب جديد: " + u.name, "<div dir='rtl'>حساب جديد (" + esc_(u.role) + ") — " + esc_(u.name) + " — " + esc_(u.phone) + "</div>");
    return { ok: true, token: newSession_(u.id), user: pub_(u) };
  });
}
function loginPhone(d) {
  const idf = String(d.phone || "").trim().toLowerCase();
  const phone = normPhone_(idf);
  const cache = CacheService.getScriptCache(), key = "fail_" + Utilities.base64EncodeWebSafe(idf).slice(0, 40);
  if (Number(cache.get(key) || 0) >= 5) fail_("محاولات كتير غلط، جرّب بعد 15 دقيقة");
  const u = all_("users").find(function (x) { return x.passHash && ((phone && x.phone === phone) || (x.username && x.username.toLowerCase() === idf)); });
  if (!u || hash_(String(d.password || ""), u.salt) !== u.passHash) {
    cache.put(key, String(Number(cache.get(key) || 0) + 1), 900);
    fail_("بيانات الدخول غلط");
  }
  cache.remove(key);
  return { ok: true, token: newSession_(u.id), user: pub_(u) };
}
function changePassword(d) {
  return locked_(function () {
    const u = auth_(d);
    if (!u.passHash) fail_("حسابك بدخول جوجل");
    if (hash_(String(d.oldPassword || ""), u.salt) !== u.passHash) fail_("كلمة السر الحالية غلط");
    if (String(d.newPassword || "").length < 8) fail_("كلمة السر الجديدة 8 أحرف على الأقل");
    u.salt = "s" + Utilities.getUuid().replace(/-/g, "").slice(0, 16);
    u.passHash = hash_(String(d.newPassword), u.salt);
    save_("users", u);
    return { ok: true };
  });
}
function verifyGoogle_(cred) {
  if (GOOGLE_CLIENT_ID.indexOf("PASTE_") === 0) fail_("دخول جوجل لسه متفعلش");
  const r = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(String(cred || "")), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) fail_("فشل التحقق من حساب جوجل");
  const i = JSON.parse(r.getContentText());
  if (i.aud !== GOOGLE_CLIENT_ID || !(i.email_verified === true || i.email_verified === "true") || !i.email) fail_("حساب جوجل غير صالح");
  return i;
}
function loginGoogle(d) {
  const info = verifyGoogle_(d.credential);
  const email = String(info.email).toLowerCase();
  const u = all_("users").find(function (x) { return x.email.toLowerCase() === email; });
  if (u) return { ok: true, token: newSession_(u.id), user: pub_(u) };
  return { ok: true, needSignup: true, email: email, name: info.name || "" };
}
function signupGoogle(d) {
  return locked_(function () {
    const info = verifyGoogle_(d.credential);
    const email = String(info.email).toLowerCase();
    if (all_("users").some(function (x) { return x.email.toLowerCase() === email; })) fail_("الحساب موجود، سجّل دخول");
    const isOwner = isOwnerEmail_(email);
    let name, phone, role;
    if (isOwner) { name = clip_(d.name || info.name || "صاحب النظام", 80); phone = normPhone_(d.phone); role = "owner"; }
    else { const p = checkProfile_(d, false); name = p.name; phone = p.phone; role = d.role; }
    if (phone && all_("users").some(function (x) { return x.phone === phone; })) fail_("الرقم ده مسجل بحساب تاني");
    const sp = isOwner ? { storeName: "", storeDesc: "" } : checkProfile_(d, false);
    const u = createUser_({ email: email, name: name, phone: phone, role: role, ref: d.ref, storeName: sp.storeName, storeDesc: sp.storeDesc });
    mail_("حساب جديد: " + u.name, "<div dir='rtl'>حساب جديد (" + esc_(u.role) + ") — " + esc_(u.name) + " — " + esc_(email) + "</div>");
    return { ok: true, token: newSession_(u.id), user: pub_(u) };
  });
}
/* ---------- المتجر ---------- */
function catalog(d) {
  const u = auth_(d);
  const wholesale = u.role === "shop" && u.approved;
  const users = all_("users");
  const products = all_("products").filter(function (p) { return p.active; }).map(function (p) {
    const s = p.sellerId ? users.find(function (x) { return x.id === p.sellerId; }) : null;
    const useW = wholesale && p.wholesale > 0;
    return { id: p.id, name: p.name, category: p.category, icon: p.icon, price: useW ? p.wholesale : p.price, isWholesale: useW, stock: p.stock, image: p.image, sellerId: s ? s.id : "", seller: s ? (s.storeName || s.name) : "" };
  });
  const offers = all_("offers").filter(function (o) { return o.active; })
    .sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); })
    .map(function (o) { return { id: o.id, title: o.title, text: o.text, type: o.type }; });
  const gifts = all_("gifts").filter(function (g) { return g.active; })
    .map(function (g) { return { id: g.id, name: g.name, points: g.points, stock: g.stock }; });
  const posts = all_("posts").filter(function (p) { return p.active; })
    .sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); })
    .map(function (p) { return { id: p.id, title: p.title, body: p.body, category: p.category, createdAt: p.createdAt }; });
  const seen = {}; products.forEach(function (p) { if (p.sellerId) seen[p.sellerId] = 1; });
  const stores = users.filter(function (x) { return x.role === "seller" && x.approved && seen[x.id]; })
    .map(function (x) { return { id: x.id, name: x.storeName || x.name, desc: x.storeDesc }; });
  return { ok: true, user: pub_(u), products: products, posts: posts, stores: stores, cats: catsList_(), serviceTypes: SERVICE_TYPES, offers: offers, gifts: gifts, payments: paymentMethods_(), payInfo: getSetting_("payInfo", ""), rule: { points: POINTS_BLOCK, egp: EGP_PER_BLOCK } };
}
function placeOrder(d) {
  return locked_(function () {
    const u = auth_(d);
    const name = clip_(d.name, 80), phone = normPhone_(d.phone), city = clip_(d.city, 40), address = clip_(d.address, 250), notes = clip_(d.notes, 300);
    if (name.length < 2 || !/^01[0-9]{9}$/.test(phone) || !city || address.length < 5) fail_("راجع بيانات الطلب");
    if (paymentMethods_().indexOf(d.payment) < 0) fail_("طريقة الدفع غير متاحة");
    const req = Array.isArray(d.items) ? d.items.slice(0, 40) : [];
    const merged = {};
    req.forEach(function (i) {
      const q = Math.floor(Number(i.qty));
      if (q >= 1) merged[String(i.id)] = (merged[String(i.id)] || 0) + Math.min(q, 999);
    });
    const ids = Object.keys(merged);
    if (!ids.length) fail_("السلة فاضية");
    const prods = all_("products");
    const wholesale = u.role === "shop" && u.approved;
    const lines = []; let subtotal = 0;
    ids.forEach(function (id) {
      const p = prods.find(function (x) { return x.id === id && x.active; });
      if (!p) fail_("منتج في السلة لم يعد متاحاً");
      const q = merged[id];
      if (q > p.stock) fail_("المتاح من " + p.name + " هو " + p.stock + " فقط");
      const price = (wholesale && p.wholesale > 0) ? p.wholesale : p.price;
      const gross = price * q;
      lines.push({ p: p, id: id, name: p.name, qty: q, price: price, sellerId: p.sellerId, commission: p.sellerId ? Math.round(gross * COMMISSION_RATE * 100) / 100 : 0 });
      subtotal += gross;
    });
    let use = Math.floor(Math.min(Math.max(Number(d.usePoints) || 0, 0), u.points) / POINTS_BLOCK) * POINTS_BLOCK;
    use = Math.min(use, Math.floor(subtotal / EGP_PER_BLOCK) * POINTS_BLOCK);
    const discount = use / POINTS_BLOCK * EGP_PER_BLOCK;
    const total = subtotal - discount;
    lines.forEach(function (l) { l.p.stock -= l.qty; save_("products", l.p); });
    if (use > 0) { u.points -= use; save_("users", u); }
    const orderId = "TW-" + Utilities.formatDate(new Date(), "Africa/Cairo", "yyMMdd-HHmmss") + "-" + Math.floor(Math.random() * 90 + 10);
    const items = lines.map(function (l) { return { id: l.id, name: l.name, qty: l.qty, price: l.price, sellerId: l.sellerId, commission: l.commission }; });
    add_("orders", {
      id: orderId, createdAt: now_(), userId: u.id, name: name, phone: phone, city: city, address: address,
      items: JSON.stringify(items), subtotal: subtotal, discount: discount, pointsUsed: use, total: total,
      payment: d.payment, status: "جديد", shipCompany: "", tracking: "", notes: notes, pointsAwarded: false, collected: false
    });
    const rows = items.map(function (i) { return "<tr><td>" + esc_(i.name) + "</td><td>" + i.qty + "</td><td>" + (i.price * i.qty) + " ج</td></tr>"; }).join("");
    mail_("طلب جديد " + orderId + " - " + name,
      "<div dir='rtl' style='font-family:Tahoma,Arial'><h2>طلب جديد " + orderId + "</h2><p><b>الاسم:</b> " + esc_(name) + "<br><b>الموبايل:</b> " + esc_(phone) +
      "<br><b>المحافظة:</b> " + esc_(city) + "<br><b>العنوان:</b> " + esc_(address) + "<br><b>الدفع:</b> " + esc_(d.payment) + "<br><b>ملاحظات:</b> " + esc_(notes) +
      "</p><table border='1' cellpadding='6' style='border-collapse:collapse'><tr><th>المنتج</th><th>الكمية</th><th>السعر</th></tr>" + rows +
      "</table><p>الإجمالي قبل الخصم: " + subtotal + " ج<br>خصم النقاط: " + discount + " ج<br><b>المطلوب تحصيله (بدون الشحن): " + total + " ج</b></p></div>");
    return { ok: true, orderId: orderId, total: total, discount: discount, points: u.points };
  });
}
function parseItems_(o) { try { return JSON.parse(o.items); } catch (e) { return []; } }
function myOrders(d) {
  const u = auth_(d);
  const list = all_("orders").filter(function (o) { return o.userId === u.id; })
    .sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); })
    .map(function (o) { return { id: o.id, createdAt: o.createdAt, items: parseItems_(o), subtotal: o.subtotal, discount: o.discount, total: o.total, status: o.status, shipCompany: o.shipCompany, tracking: o.tracking, payment: o.payment }; });
  return { ok: true, orders: list, user: pub_(u) };
}
function redeemGift(d) {
  return locked_(function () {
    const u = auth_(d);
    const g = all_("gifts").find(function (x) { return x.id === String(d.giftId) && x.active; });
    if (!g) fail_("الهدية غير متاحة");
    if (g.stock < 1) fail_("نفدت الهدية");
    if (u.points < g.points) fail_("نقاطك غير كافية");
    if (!u.phone) fail_("أضف رقم موبايل لحسابك أولاً");
    u.points -= g.points; save_("users", u);
    g.stock -= 1; save_("gifts", g);
    add_("giftReq", { id: id_(), createdAt: now_(), userId: u.id, name: u.name, phone: u.phone, giftId: g.id, giftName: g.name, points: g.points, status: "جديد" });
    mail_("طلب استبدال هدية: " + g.name, "<div dir='rtl'>" + esc_(u.name) + " (" + esc_(u.phone) + ") استبدل " + g.points + " نقطة بهدية: " + esc_(g.name) + "</div>");
    return { ok: true, points: u.points };
  });
}
/* ---------- لوحة البائع الشريك ---------- */
function sellerStats_(sellerId, orders, payouts) {
  let gross = 0, commission = 0, earned = 0, pending = 0;
  const lines = [];
  orders.forEach(function (o) {
    if (o.status === "ملغي") return;
    parseItems_(o).forEach(function (i) {
      if (i.sellerId !== sellerId) return;
      const g = i.price * i.qty, net = g - i.commission;
      gross += g; commission += i.commission;
      if (o.status === "تم التسليم") earned += net; else pending += net;
      lines.push({ orderId: o.id, createdAt: o.createdAt, status: o.status, name: i.name, qty: i.qty, gross: g, commission: i.commission, net: net });
    });
  });
  const paid = payouts.filter(function (p) { return p.sellerId === sellerId; }).reduce(function (s, p) { return s + p.amount; }, 0);
  return { gross: gross, commission: commission, earned: earned, pending: pending, paid: paid, balance: earned - paid, lines: lines };
}
function seller_(d) {
  const u = auth_(d);
  if (u.role !== "seller") fail_("هذه الصفحة للبائعين فقط");
  return u;
}
function sellerData(d) {
  const u = seller_(d);
  const st = sellerStats_(u.id, all_("orders"), all_("payouts"));
  st.lines.sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); });
  const products = all_("products").filter(function (p) { return p.sellerId === u.id; });
  return { ok: true, approved: u.approved, store: { name: u.storeName, desc: u.storeDesc }, rate: COMMISSION_RATE, stats: st, products: products.map(function (p) { return { id: p.id, name: p.name, category: p.category, icon: p.icon, image: p.image, price: p.price, wholesale: p.wholesale, stock: p.stock, active: p.active }; }) };
}
function uploadImage(d) {
  const u = auth_(d);
  if (!(u.role === "owner" || (u.role === "seller" && u.approved))) fail_("غير مسموح برفع الصور");
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(String(d.data || ""));
  if (!m || m[1].length > 400000) fail_("صورة غير صالحة أو كبيرة");
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length < 100 || bytes[0] !== -1 || bytes[1] !== -40) fail_("الصورة لازم تكون JPEG");
  const blob = Utilities.newBlob(bytes, "image/jpeg", "p_" + Date.now() + ".jpg");
  const it = DriveApp.getFoldersByName("TwinsStoreImages");
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder("TwinsStoreImages");
  const f = folder.createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, id: f.getId() };
}
/* ---------- طلبات الخدمات عن بعد ---------- */
function requestService(d) {
  return locked_(function () {
    const u = auth_(d);
    const name = clip_(d.name, 80), phone = normPhone_(d.phone), device = clip_(d.device, 80), imei = String(d.imei || "").replace(/\D/g, "");
    if (name.length < 2 || !/^01[0-9]{9}$/.test(phone)) fail_("راجع الاسم ورقم الموبايل");
    if (SERVICE_TYPES.indexOf(d.type) < 0) fail_("نوع الخدمة غير صحيح");
    if (device.length < 2) fail_("اكتب موديل الجهاز");
    if (imei && !/^[0-9]{14,17}$/.test(imei)) fail_("رقم IMEI لازم 14 إلى 17 رقم");
    if (d.own !== true) fail_("لازم تقر بملكية الجهاز");
    const open = all_("services").filter(function (x) { return x.userId === u.id && x.status === "جديد"; }).length;
    if (open >= 5) fail_("عندك طلبات خدمة كتير قيد المراجعة، استنى الرد عليها");
    const id = "SV-" + Utilities.formatDate(new Date(), "Africa/Cairo", "yyMMdd-HHmmss") + "-" + Math.floor(Math.random() * 90 + 10);
    add_("services", { id: id, createdAt: now_(), userId: u.id, name: name, phone: phone, type: d.type, device: device, imei: imei, details: clip_(d.details, 400), status: "جديد" });
    mail_("طلب خدمة " + id + " - " + name, "<div dir='rtl' style='font-family:Tahoma,Arial'><h2>طلب خدمة جديد " + id + "</h2><p><b>الخدمة:</b> " + esc_(d.type) + "<br><b>الاسم:</b> " + esc_(name) + "<br><b>الموبايل:</b> " + esc_(phone) + "<br><b>الجهاز:</b> " + esc_(device) + "<br><b>IMEI:</b> " + esc_(imei) + "<br><b>التفاصيل:</b> " + esc_(d.details) + "<br>أقرّ العميل بملكية الجهاز.</p></div>");
    return { ok: true, id: id };
  });
}
function myServices(d) {
  const u = auth_(d);
  return { ok: true, list: all_("services").filter(function (x) { return x.userId === u.id; }).sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); })
    .map(function (x) { return { id: x.id, createdAt: x.createdAt, type: x.type, device: x.device, status: x.status }; }) };
}
function adminUpdateService(d) {
  return locked_(function () {
    owner_(d);
    const x = all_("services").find(function (y) { return y.id === String(d.id); });
    if (!x) fail_("الطلب غير موجود");
    if (SERVICE_STATUSES.indexOf(d.status) < 0) fail_("حالة غير صحيحة");
    x.status = d.status; save_("services", x);
    return { ok: true };
  });
}
function sellerUpdateStore(d) {
  return locked_(function () {
    const u = seller_(d);
    const n = clip_(d.name, 60);
    if (n.length < 2) fail_("اكتب اسم المتجر");
    u.storeName = n; u.storeDesc = clip_(d.desc, 200); save_("users", u);
    return { ok: true };
  });
}
function sellerUpsertProduct(d) {
  return locked_(function () {
    const u = seller_(d);
    if (!u.approved) fail_("حسابك كبائع لسه قيد المراجعة");
    const rec = d.record || {};
    const name = clip_(rec.name, 80), price = Number(rec.price), stock = Math.floor(Number(rec.stock));
    if (name.length < 2 || !(price > 0) || !(stock >= 0)) fail_("راجع بيانات المنتج (الاسم، السعر، الكمية)");
    let p;
    if (rec.id) {
      p = all_("products").find(function (x) { return x.id === String(rec.id) && x.sellerId === u.id; });
      if (!p) fail_("المنتج غير موجود");
    } else {
      p = { id: id_(), active: false, sellerId: u.id, wholesale: 0 };   // المنتج الجديد ينتظر موافقة الإدارة
      p._new = true;
    }
    p.name = name; p.category = clip_(rec.category, 40) || "عام"; p.icon = clip_(rec.icon, 4) || "📦";
    p.price = price; p.stock = stock;
    p.wholesale = Math.max(0, Number(rec.wholesale) || 0);
    if (rec.image !== undefined) p.image = /^[\w-]{10,100}$/.test(String(rec.image)) ? String(rec.image) : "";
    if (p._new) { delete p._new; add_("products", p); mail_("منتج جديد من بائع: " + name, "<div dir='rtl'>" + esc_(u.name) + " أضاف منتجاً جديداً (" + esc_(name) + ") بانتظار موافقتك من لوحة الإدارة.</div>"); }
    else save_("products", p);
    return { ok: true };
  });
}
function sellerDeleteProduct(d) {
  return locked_(function () {
    const u = seller_(d);
    const p = all_("products").find(function (x) { return x.id === String(d.id) && x.sellerId === u.id; });
    if (!p) fail_("المنتج غير موجود");
    p.active = false; p.stock = 0; save_("products", p);   // إخفاء بدل الحذف (علشان الطلبات القديمة)
    return { ok: true };
  });
}
/* ---------- الإدارة (صاحب النظام فقط) ---------- */
function adminData(d) {
  owner_(d);
  const users = all_("users"), orders = all_("orders"), payouts = all_("payouts");
  const byId = {}; users.forEach(function (u) { byId[u.id] = u; });
  let platformCommission = 0, pendingCommission = 0, collectedCommission = 0;
  orders.forEach(function (o) {
    if (o.status === "ملغي") return;
    const c = parseItems_(o).reduce(function (s, i) { return s + (i.commission || 0); }, 0);
    if (o.status === "تم التسليم") { platformCommission += c; if (o.collected) collectedCommission += c; } else pendingCommission += c;
  });
  const sellers = users.filter(function (u) { return u.role === "seller"; }).map(function (u) {
    const s = sellerStats_(u.id, orders, payouts);
    return { id: u.id, name: u.storeName || u.name, phone: u.phone, email: u.email, approved: u.approved, gross: s.gross, commission: s.commission, earned: s.earned, pending: s.pending, paid: s.paid, balance: s.balance };
  });
  return {
    ok: true, statuses: STATUSES, companies: SHIPPING_COMPANIES, giftStatuses: GIFT_REQ_STATUSES, offerTypes: OFFER_TYPES, rate: COMMISSION_RATE,
    orders: orders.sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); }).map(function (o) { o.items = parseItems_(o); delete o._row; return o; }),
    users: users.map(function (u) { return { id: u.id, storeName: u.storeName, name: u.name, email: u.email, phone: u.phone, role: u.role, approved: u.approved, points: u.points, refCode: u.refCode, referredBy: u.referredBy ? (byId[u.referredBy] ? byId[u.referredBy].name : "") : "", createdAt: u.createdAt }; }),
    products: all_("products").map(function (p) { delete p._row; p.sellerName = p.sellerId && byId[p.sellerId] ? (byId[p.sellerId].storeName || byId[p.sellerId].name) : ""; return p; }),
    offers: all_("offers").map(function (o) { delete o._row; return o; }),
    gifts: all_("gifts").map(function (o) { delete o._row; return o; }),
    posts: all_("posts").map(function (o) { delete o._row; return o; }),
    services: all_("services").sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); }).map(function (o) { delete o._row; return o; }),
    serviceStatuses: SERVICE_STATUSES,
    giftReq: all_("giftReq").sort(function (a, b) { return b.createdAt.localeCompare(a.createdAt); }).map(function (o) { delete o._row; return o; }),
    sellers: sellers,
    settings: { payments: paymentMethods_(), payInfo: getSetting_("payInfo", ""), shipUrl: getSetting_("shipUrl", ""), shipKey: getSetting_("shipKey", "") ? "********" : "", shipAuto: getSetting_("shipAuto", "0") === "1", cats: catsList_(),
      sheetUrl: getSetting_("sheetUrl", ""), scriptUrl: getSetting_("scriptUrl", "https://script.google.com"), cfUrl: getSetting_("cfUrl", "https://dash.cloudflare.com"), claudeUrl: getSetting_("claudeUrl", "https://claude.ai") },
    totals: { platformCommission: platformCommission, pendingCommission: pendingCommission, collectedCommission: collectedCommission }
  };
}
function adminUpdateOrder(d) {
  return locked_(function () {
    owner_(d);
    const o = all_("orders").find(function (x) { return x.id === String(d.id); });
    if (!o) fail_("الطلب غير موجود");
    const prev = o.status;
    if (prev === "ملغي") fail_("الطلب ملغي ولا يمكن تعديله");
    const st = d.status || prev;
    if (STATUSES.indexOf(st) < 0) fail_("حالة غير صحيحة");
    if (st === "ملغي" && prev === "تم التسليم") fail_("لا يمكن إلغاء طلب تم تسليمه");
    o.shipCompany = clip_(d.shipCompany, 40);
    o.tracking = clip_(d.tracking, 60);
    if (d.collected !== undefined) o.collected = (d.collected === true);
    const users = all_("users");
    const cust = users.find(function (x) { return x.id === o.userId; });
    if (st === "ملغي") {
      if (cust && o.pointsUsed > 0) { cust.points += o.pointsUsed; save_("users", cust); }
      const prods = all_("products");
      parseItems_(o).forEach(function (it) {
        const p = prods.find(function (x) { return x.id === it.id; });
        if (p) { p.stock += it.qty; save_("products", p); }
      });
    }
    if (st === "تم التسليم" && !o.pointsAwarded) {
      if (cust && cust.referredBy) {
        const ref = users.find(function (x) { return x.id === cust.referredBy; });
        if (ref) { ref.points += REFERRAL_POINTS; save_("users", ref); }
      }
      o.pointsAwarded = true;
    }
    o.status = st;
    save_("orders", o);
    if (getSetting_("shipAuto", "0") === "1" && getSetting_("shipUrl", "") && st === "تم الشحن" && !o.tracking) {
      try { const s = createShipment_(o); if (s && s.tracking) { o.tracking = s.tracking; save_("orders", o); } } catch (e) { console.error(e); }
    }
    return { ok: true };
  });
}
// مكان ربط شركة الشحن: اكتب هنا نداء API الخاص بالشركة (محتاج مفاتيح حسابك عندهم)
// لازم ترجع { tracking: "رقم التتبع" } — وبعدها فعّل SHIPPING_API_ENABLED
function createShipment_(order) {
  const url = getSetting_("shipUrl", ""), key = getSetting_("shipKey", "");
  if (url.indexOf("https://") !== 0) return null;
  const res = UrlFetchApp.fetch(url, {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: key ? { Authorization: "Bearer " + key } : {},
    payload: JSON.stringify({ orderId: order.id, name: order.name, phone: order.phone, city: order.city, address: order.address,
      codAmount: order.payment === "الدفع عند الاستلام" ? order.total : 0, notes: order.notes })
  });
  if (res.getResponseCode() >= 300) return null;
  const j = JSON.parse(res.getContentText());
  return { tracking: String(j.tracking || j.trackingNumber || j.tracking_number || "") };
}
function adminUpsert(d) {
  return locked_(function () {
    owner_(d);
    const sheet = String(d.sheet);
    if (!EDITABLE[sheet]) fail_("غير مسموح");
    const rec = d.record || {};
    let o;
    if (rec.id) {
      o = all_(sheet).find(function (x) { return x.id === String(rec.id); });
      if (!o) fail_("غير موجود");
    } else {
      o = { id: id_(), _new: true };
      if (sheet === "offers" || sheet === "posts") o.createdAt = now_();
      if (sheet === "products") { o.sellerId = ""; o.wholesale = 0; }
      if ((BOOL[sheet] || []).indexOf("active") >= 0) o.active = true;
    }
    EDITABLE[sheet].forEach(function (k) {
      if (rec[k] === undefined) return;
      let v = rec[k];
      if ((NUM[sheet] || []).indexOf(k) >= 0) v = Math.max(0, Number(v) || 0);
      else if ((BOOL[sheet] || []).indexOf(k) >= 0) v = (v === true || v === "true");
      else v = clip_(v, k === "body" ? 4000 : 500);
      if (k === "image") v = /^[\w-]{10,100}$/.test(String(v)) ? String(v) : "";
      o[k] = v;
    });
    if (sheet === "offers" && OFFER_TYPES.indexOf(o.type) < 0) o.type = "عرض";
    if (o._new) { delete o._new; add_(sheet, o); } else save_(sheet, o);
    return { ok: true, id: o.id };
  });
}
function adminDelete(d) {
  return locked_(function () {
    owner_(d);
    const sheet = String(d.sheet);
    if (!EDITABLE[sheet]) fail_("غير مسموح");
    const o = all_(sheet).find(function (x) { return x.id === String(d.id); });
    if (o) del_(sheet, o);
    return { ok: true };
  });
}
function adminSetUser(d) {
  return locked_(function () {
    owner_(d);
    const u = all_("users").find(function (x) { return x.id === String(d.id); });
    if (!u) fail_("المستخدم غير موجود");
    if (d.approved !== undefined && u.role !== "owner") u.approved = (d.approved === true);
    if (d.pointsDelta !== undefined) u.points = Math.max(0, u.points + Math.trunc(Number(d.pointsDelta) || 0));
    save_("users", u);
    return { ok: true };
  });
}
function adminUpdateGiftReq(d) {
  return locked_(function () {
    owner_(d);
    const r = all_("giftReq").find(function (x) { return x.id === String(d.id); });
    if (!r) fail_("الطلب غير موجود");
    const st = String(d.status);
    if (GIFT_REQ_STATUSES.indexOf(st) < 0) fail_("حالة غير صحيحة");
    if (r.status === "مرفوض") fail_("الطلب مرفوض ولا يمكن تعديله");
    if (st === "مرفوض") {
      const u = all_("users").find(function (x) { return x.id === r.userId; });
      if (u) { u.points += r.points; save_("users", u); }
      const g = all_("gifts").find(function (x) { return x.id === r.giftId; });
      if (g) { g.stock += 1; save_("gifts", g); }
    }
    r.status = st; save_("giftReq", r);
    return { ok: true };
  });
}
function adminPayout(d) {
  return locked_(function () {
    owner_(d);
    const s = all_("users").find(function (x) { return x.id === String(d.sellerId) && x.role === "seller"; });
    const amount = Number(d.amount);
    if (!s || !(amount > 0)) fail_("بيانات غير صحيحة");
    add_("payouts", { id: id_(), createdAt: now_(), sellerId: s.id, amount: amount, note: clip_(d.note, 200) });
    return { ok: true };
  });
}
function adminSaveSettings(d) {
  return locked_(function () {
    owner_(d);
    if (Array.isArray(d.payments)) {
      const pm = d.payments.map(function (x) { return clip_(x, 40).replace(/\|/g, ""); }).filter(Boolean).slice(0, 8);
      setSetting_("payments", (pm.length ? pm : PAYMENT_METHODS).join("|"));
    }
    if (Array.isArray(d.cats)) {
      const cs = d.cats.map(function (x) { return clip_(x, 40).replace(/\|/g, ""); }).filter(Boolean).slice(0, 40);
      setSetting_("cats", (cs.length ? cs : DEFAULT_CATS).join("|"));
    }
    if (typeof d.payInfo === "string") setSetting_("payInfo", clip_(d.payInfo, 400));
    if (typeof d.shipUrl === "string") setSetting_("shipUrl", clip_(d.shipUrl, 300));
    if (typeof d.shipKey === "string") setSetting_("shipKey", clip_(d.shipKey, 200));
    if (d.shipAuto !== undefined) setSetting_("shipAuto", d.shipAuto === true ? "1" : "0");
    ["sheetUrl", "scriptUrl", "cfUrl", "claudeUrl"].forEach(function (k) {
      if (typeof d[k] !== "string") return;
      const v = clip_(d[k], 300);
      setSetting_(k, v === "" || /^https:\/\//.test(v) ? v : "");
    });
    return { ok: true };
  });
}
function adminBackup(d) { owner_(d); dailyBackup(); return { ok: true }; }
/* ---------- النسخة الاحتياطية على الإيميل (مؤقتاً لحد ما تتربط قاعدة بيانات) ---------- */
function csvCell_(c) {
  let s = String(c == null ? "" : c);
  if (/^[=+\-@]/.test(s)) s = "'" + s;
  return '"' + s.replace(/"/g, '""') + '"';
}
function dailyBackup() {
  const atts = [];
  ["users", "products", "orders", "offers", "gifts", "giftReq", "payouts", "posts", "services"].forEach(function (n) {
    const v = db_(n).getDataRange().getValues();
    const csv = v.map(function (r) { return r.map(csvCell_).join(","); }).join("\n");
    atts.push(Utilities.newBlob("\ufeff" + csv, "text/csv", n + ".csv"));
  });
  const day = Utilities.formatDate(new Date(), "Africa/Cairo", "yyyy-MM-dd HH:mm");
  mail_("نسخة احتياطية - متجر التوامان - " + day,
    "<div dir='rtl'>مرفق نسخة احتياطية من كل جداول المتجر (CSV). احتفظ بها في مكان آمن — تحتوي على بيانات العملاء.</div>", atts);
  // تنظيف الجلسات المنتهية
  const sh = db_("sessions"), v = sh.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (Number(v[i][2]) < Date.now()) sh.deleteRow(i + 1);
  // نسخة كاملة من الشيت على Google Drive (آخر 30 نسخة) — محفوظة على سحابة جوجل تلقائياً
  try {
    const it = DriveApp.getFoldersByName("TwinsBackups");
    const folder = it.hasNext() ? it.next() : DriveApp.createFolder("TwinsBackups");
    DriveApp.getFileById(ss_().getId()).makeCopy("نسخة احتياطية " + day, folder);
    const files = [], fi = folder.getFiles();
    while (fi.hasNext()) files.push(fi.next());
    files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
    files.slice(30).forEach(function (f) { f.setTrashed(true); });
  } catch (e) { console.error("drive backup: " + e); mail_("تنبيه: فشلت النسخة على Drive", "<div dir='rtl'>" + esc_(String(e)) + "</div>"); }
}
/* ---------- تشغيل مرة واحدة من المحرر ---------- */
function setup() {
  Object.keys(SCHEMA).forEach(function (n) { db_(n); });
  if (all_("products").length === 0) {
    [["شاحن سريع 25W","إكسسوارات","🔌",250,230,50],["كابل شحن Type-C","إكسسوارات","🔗",80,65,120],["سماعة بلوتوث","إكسسوارات","🎧",350,310,30],
     ["جراب حماية","إكسسوارات","📱",100,80,200],["اسكرينة حماية","إكسسوارات","🛡️",50,35,300],["بطارية موبايل","قطع غيار","🔋",300,260,40],
     ["شاشة موبايل","قطع غيار","🖥️",900,820,15],["فلاتة شحن","قطع غيار","⚡",150,120,60],["كشف وصيانة بورد","صيانة","🛠️",200,0,99],["سوفتوير وفورمات","صيانة","💾",150,0,99]
    ].forEach(function (p) { add_("products", { id: id_(), name: p[0], category: p[1], icon: p[2], price: p[3], wholesale: p[4], stock: p[5], active: true, sellerId: "" }); });
  }
  if (all_("offers").length === 0) add_("offers", { id: id_(), title: "مرحباً بك في التوامان", text: "سجّل واشتري، وادعُ أصحابك لتكسب نقاط تتحول لخصومات وهدايا!", type: "إعلان", active: true, createdAt: now_() });
  if (all_("gifts").length === 0) add_("gifts", { id: id_(), name: "كفر موبايل هدية", points: 150, stock: 20, active: true });
  if (all_("posts").length === 0) {
    [["سياسة الضمان","الضمان","ضمان قطع الغيار (الشاشات والبطاريات والفلاتات): 14 يوم من تاريخ الاستلام ضد عيوب الصناعة.\nالضمان لا يشمل: الكسر، السوائل، سوء الاستخدام، أو فتح القطعة/تركيبها عند جهة غير معتمدة.\nالإكسسوارات: استبدال خلال 3 أيام لو فيها عيب مصنعي وبحالتها الأصلية.\nلتفعيل الضمان تواصل معنا على واتساب برقم الطلب."],
     ["سياسة الاستبدال والاسترجاع","السياسات","يمكن الاستبدال أو الاسترجاع خلال 3 أيام من الاستلام لو المنتج بحالته الأصلية وبعبوته.\nالمنتجات المستخدمة أو المفتوحة (عدا العيوب المصنعية) لا تُسترجع.\nتكلفة الشحن في حالة الاسترجاع بدون عيب على العميل."],
     ["الشحن والدفع","السياسات","الشحن لكل المحافظات، وتكلفته بتتحدد حسب المنطقة وبتتأكد معاك قبل الشحن.\nالدفع حالياً عند الاستلام.\nبنتواصل معاك لتأكيد كل طلب قبل شحنه."],
     ["نظام النقاط والهدايا","نقاط","كل طلب يتم تسليمه لشخص دخل عن طريق كود الدعوة بتاعك = نقطة ليك.\nكل 100 نقطة = 50 جنيه خصم على طلباتك، أو استبدلها بهدايا من قسم الهدايا.\nكود الدعوة موجود في صفحة حسابك."],
     ["البيع معنا (للبائعين)","بائعين","سجّل كبائع واعرض منتجاتك في متجر باسمك مع لوحة تحكم خاصة بيك.\nعمولة المنصة 10% من المبيعات.\nشركة الشحن بتحصّل من العميل وتورّد المبلغ، وبنحوّلك مستحقاتك بعد خصم العمولة.\nالمنتجات الجديدة بتتراجع وتتفعّل من الإدارة."]
    ].forEach(function (p) { add_("posts", { id: id_(), title: p[0], category: p[1], body: p[2], active: true, createdAt: now_() }); });
  }
  if (!all_("users").some(function (u) { return u.role === "owner"; })) {
    const salt = "s" + Utilities.getUuid().replace(/-/g, "").slice(0, 16);
    createUser_({ name: "صاحب النظام", email: OWNER_EMAIL, username: "moamen", role: "owner", passHash: hash_("moamen1997", salt), salt: salt });
  }
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "dailyBackup") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("dailyBackup").timeBased().everyDays(1).atHour(3).create();
}
/* ---------- نقطة الدخول ---------- */
const ACTIONS = {
  registerPhone: registerPhone, loginPhone: loginPhone, loginGoogle: loginGoogle, signupGoogle: signupGoogle, logout: logout, changePassword: changePassword, adminSaveSettings: adminSaveSettings,
  catalog: catalog, placeOrder: placeOrder, myOrders: myOrders, redeemGift: redeemGift,
  sellerData: sellerData, sellerUpsertProduct: sellerUpsertProduct, sellerDeleteProduct: sellerDeleteProduct, sellerUpdateStore: sellerUpdateStore, uploadImage: uploadImage, requestService: requestService, myServices: myServices, adminUpdateService: adminUpdateService,
  adminData: adminData, adminUpdateOrder: adminUpdateOrder, adminUpsert: adminUpsert, adminDelete: adminDelete,
  adminSetUser: adminSetUser, adminUpdateGiftReq: adminUpdateGiftReq, adminPayout: adminPayout, adminBackup: adminBackup
};
function doPost(e) {
  let res;
  try {
    const raw = (e && e.postData && e.postData.contents) || "";
    if (raw.length > 300000) fail_("الطلب كبير جداً");
    const d = JSON.parse(raw);
    if (raw.length > 30000 && d.action !== "uploadImage") fail_("الطلب كبير جداً");
    const fn = Object.prototype.hasOwnProperty.call(ACTIONS, d.action) ? ACTIONS[d.action] : null;
    if (!fn) fail_("إجراء غير معروف");
    res = fn(d);
  } catch (err) {
    if (err && err.user) res = { ok: false, error: err.message, auth: err.auth };
    else { console.error(err); res = { ok: false, error: "حصل خطأ في الخادم: " + String(err && err.message || err).slice(0, 200) }; }
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, msg: "متجر التوامان - الخدمة شغالة" })).setMimeType(ContentService.MimeType.JSON);
}
