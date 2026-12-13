/* فِرُّوا إِلَى اللَّه (کانون نخبگان، بدون ربات) — Code.gs (Google Apps Script، متصل به همین شیت) */
var SH = { S: "تنظیمات", R: "ثبت‌نام‌ها", V: "رزروها", D: "خلاصه", M: "اعضا", C: "کارت‌ها" };
var HEAD = {
  R: [
    "کد پیگیری",
    "زمان ثبت",
    "کد ملی",
    "نام",
    "نام خانوادگی",
    "پایه",
    "مدرسه",
    "معدل سال قبل",
    "موبایل ولی",
    "موبایل دانش‌آموز",
    "ایمیل",
    "آدرس",
    "نکتهٔ پزشکی",
    "مبلغ مورد انتظار (ریال)",
    "کد تخفیف",
    "شمارهٔ مرجع فیش",
    "رضایت‌نامه",
    "فیش",
    "وضعیت",
    "عضویت",
    "یادداشت",
    "زمان رزرو",
  ],
  V: ["شناسه", "کد ملی", "تا", "زمان رزرو", "ثبت‌شده"],
};
var OKST = { پرداخت‌شده: 1, "تأیید دستی": 1 };
/* ---------- توابع خالص (قابل تست) ---------- */
function fixFa_(s) {
  return String(s == null ? "" : s)
    .replace(/[۰-۹]/g, function (d) {
      return "۰۱۲۳۴۵۶۷۸۹".indexOf(d);
    })
    .replace(/[٠-٩]/g, function (d) {
      return "٠١٢٣٤٥٦٧٨٩".indexOf(d);
    });
}
function normName_(s) {
  return String(s || "")
    .replace(/ي/g, "ی")
    .replace(/ك/g, "ک")
    .replace(/\u200c/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}
function nidOk_(c) {
  return /^\d{10}$/.test(fixFa_(c).trim());
}
function pctLeft_(cap, used) {
  return Math.max(0, Math.min(100, Math.ceil(((cap - used) / cap) * 100)));
}
/* ---------- ابزارها ---------- */
function ss_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}
function sh_(n) {
  return ss_().getSheetByName(n);
}
function J_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
function set_() {
  var v = sh_(SH.S).getDataRange().getValues(),
    o = {};
  v.forEach(function (r) {
    if (r[0]) o[r[0]] = r[1];
  });
  return o;
}
function usedCount_() {
  var n = 0,
    now = Date.now(),
    R = sh_(SH.R).getDataRange().getValues(),
    V = sh_(SH.V).getDataRange().getValues(),
    i;
  for (i = 1; i < R.length; i++) if (R[i][18] !== "لغو" && R[i][18] !== "رد") n++;
  return n;
}
function cfg_() {
  var s = set_(),
    cap = +s.CAPACITY,
    used = usedCount_(),
    pct = pctLeft_(cap, used),
    now = Date.now(),
    close = new Date(s.CLOSE).getTime(),
    ext = (+s.EXTEND_DAYS || 0) * 864e5,
    text = s.CLOSE_TEXT;
  if (!(+s.PRICE_TOMAN > 0) || !s.CARD) return { ok: 0, error: "setup" };
  if (now > close && pct > 0 && now < close + ext) {
    close += ext;
    text = s.CLOSE_TEXT_EXT || text;
  }
  return {
    ok: 1,
    price: +s.PRICE_TOMAN,
    pct: pct,
    closed: s.CLOSED === "بله",
    open: new Date(s.OPEN).getTime(),
    close: close,
    closeText: text,
    card: s.CARD,
    cardName: s.CARD_NAME,
    support: s.SUPPORT,
    mosque: s.MOSQUE,
    mapUrl: s.MAP_URL || "",
    channels: JSON.parse(s.CHANNELS || "[]"),
    cards: cards_(),
  };
}
function isOpen_(c) {
  var n = Date.now();
  return c.ok && n >= c.open && n < c.close && c.pct > 0 && !c.closed;
}
function codeOff_(s, code) {
  var m = {};
  try {
    m = JSON.parse(s.CODES || "{}");
  } catch (e) {}
  var k = String(code || "")
    .trim()
    .toUpperCase();
  return m[k] ? +m[k] : 0;
}
function mail_(key, subj, body, gap) {
  var p = PropertiesService.getScriptProperties(),
    l = +p.getProperty("al_" + key) || 0;
  if (Date.now() - l < gap) return;
  p.setProperty("al_" + key, String(Date.now()));
  try {
    MailApp.sendEmail(set_().ADMIN_EMAIL, subj, body);
  } catch (e) {}
}
function folder_() {
  var fid = set_().FOLDER_ID;
  if (fid)
    try {
      return DriveApp.getFolderById(String(fid).trim());
    } catch (e) {}
  var p = PropertiesService.getScriptProperties(),
    id = p.getProperty("folder");
  if (id)
    try {
      return DriveApp.getFolderById(id);
    } catch (e) {}
  var f = DriveApp.createFolder("اعتکاف فِرُّوا إِلَى اللَّه — فایل‌ها");
  p.setProperty("folder", f.getId());
  return f;
}
function stFolder_(n) {
  return folder_().createFolder(n);
}
function img_(d, name, fo) {
  var m = /^data:(image\/[a-z+]+);base64,(.+)$/.exec(d || "");
  if (!m || m[2].length > 3e6) throw new Error("bad image");
  return fo
    .createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + ".jpg"))
    .getUrl();
}
/* ---------- نقطهٔ ورود ---------- */
function doGet(e) {
  try {
    var ca = CacheService.getScriptCache(),
      h = ca.get("cfg");
    if (!h) {
      h = JSON.stringify(cfg_());
      ca.put("cfg", h, 15);
    }
    return ContentService.createTextOutput(h).setMimeType(ContentService.MimeType.JSON);
  } catch (x) {
    mail_("err", "خطا در سامانهٔ اعتکاف", String(x.stack || x), 3e5);
    return J_({ ok: 0 });
  }
}
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var d = JSON.parse(e.postData.contents);
    lock.waitLock(25000);
    var r;
    switch (d.action) {
      case "reserve":
        r = reserve_(d);
        break;
      case "code":
        r = { ok: 1, off: codeOff_(set_(), d.code) };
        r.ok = r.off > 0 ? 1 : 0;
        break;
      case "submit":
        r = submit_(d);
        break;
      case "status":
        r = status_(d);
        break;
      case "member":
        r = member_(d);
        break;
      default:
        r = { ok: 0 };
    }
    return J_(r);
  } catch (x) {
    mail_("err", "خطا در سامانهٔ اعتکاف", String(x.stack || x), 3e5);
    return J_({ ok: 0, error: "server" });
  } finally {
    try {
      lock.releaseLock();
    } catch (y) {}
  }
}
/* ---------- عملیات ---------- */
function reserve_(d) {
  var s = set_(),
    c = cfg_(),
    nid = fixFa_(d.nid).trim();
  if (!isOpen_(c)) return { ok: 0, error: c.pct <= 0 ? "full" : "closed" };
  if (!nidOk_(nid)) return { ok: 0, error: "nid" };
  var R = sh_(SH.R).getDataRange().getValues(),
    V = sh_(SH.V),
    vv = V.getDataRange().getValues(),
    now = Date.now(),
    i;
  for (i = 1; i < R.length; i++)
    if (String(R[i][2]) === nid && R[i][18] !== "لغو" && R[i][18] !== "رد")
      return { ok: 0, error: "dup" };
  for (i = 1; i < vv.length; i++)
    if (String(vv[i][1]) === nid && !vv[i][4] && +vv[i][2] > now)
      return { ok: 1, rid: vv[i][0], until: +vv[i][2] };
  var until = now + 7 * 864e5,
    rid = Utilities.getUuid().slice(0, 8);
  V.appendRow([rid, "'" + nid, until, now, ""]);
  CacheService.getScriptCache().remove("cfg");
  return { ok: 1, rid: rid, until: until };
}
function submit_(d) {
  var s = set_(),
    V = sh_(SH.V),
    vv = V.getDataRange().getValues(),
    R = sh_(SH.R),
    rr = R.getDataRange().getValues(),
    now = Date.now(),
    nid = fixFa_(d.nid).trim(),
    ref = fixFa_(d.ref).trim(),
    i,
    vi = -1;
  for (i = 1; i < vv.length; i++)
    if (vv[i][0] === d.rid && String(vv[i][1]) === nid && !vv[i][4]) vi = i;
  if (vi < 0 || +vv[vi][2] < now) return { ok: 0, error: "expired" };
  if (d.mem) {
    var mm = memberRow_(nid);
    if (!mm) return { ok: 0, error: "member" };
    d.fn = mm.fn;
    d.ln = mm.ln;
  }
  if (
    !nidOk_(nid) ||
    !normName_(d.fn) ||
    !normName_(d.ln) ||
    !/^09\d{9}$/.test(fixFa_(d.p1)) ||
    !d.consent ||
    !d.receipt
  )
    return { ok: 0, error: "invalid" };
  for (i = 1; i < rr.length; i++) {
    if (String(rr[i][2]) === nid && rr[i][18] !== "لغو" && rr[i][18] !== "رد")
      return { ok: 0, error: "dup" };
  }
  var off = codeOff_(s, d.code),
    exp = Math.max(0, +s.PRICE_TOMAN - off) * 10,
    code,
    ex = {};
  rr.forEach(function (r) {
    ex[r[0]] = 1;
  });
  do {
    code = String(100000 + Math.floor(Math.random() * 9e5));
  } while (ex[code]);
  var fo = stFolder_(normName_(d.fn) + " " + normName_(d.ln) + " - " + code),
    cu = img_(d.consent, "رضایت‌نامه", fo),
    ru = img_(d.receipt, "فیش واریزی", fo);
  CacheService.getScriptCache().remove("cfg");
  R.appendRow([
    code,
    new Date(),
    "'" + nid,
    normName_(d.fn),
    normName_(d.ln),
    d.gr,
    normName_(d.sc),
    normName_(d.gpa),
    "'" + fixFa_(d.p1),
    "'" + fixFa_(d.p2 || ""),
    d.em || "",
    normName_(d.ad),
    normName_(d.md || ""),
    exp,
    off ? String(d.code).toUpperCase() : "",
    "",
    cu,
    ru,
    "پرداخت‌شده",
    d.mem ? "عضو" : "غیرعضو",
    fo.getUrl(),
    +vv[vi][3],
  ]);
  V.getRange(vi + 1, 5).setValue(1);
  var em = String(d.em || "").trim();
  if (/^\S+@\S+\.\S+$/.test(em))
    try {
      var lk = "";
      (cfg_().channels || []).forEach(function (c) {
        if (c.u && !lk) lk = c.u;
      });
      MailApp.sendEmail(
        em,
        "ثبت‌نام اعتکاف با موفقیت انجام شد",
        "سلام " +
          normName_(d.fn) +
          " عزیز،\n\nثبت‌نام شما در اعتکاف «فِرُّوا إِلَى اللَّه» (مسجد الرسول) با موفقیت انجام شد. کد پیگیری: " +
          code +
          "\n\nبرای ادامهٔ فرآیند و دریافت اطلاعیه‌ها، لطفاً در کانال ایتا عضو شوید:\n" +
          lk,
      );
    } catch (x) {}
  return { ok: 1, code: code };
}
function status_(d) {
  var R = sh_(SH.R).getDataRange().getValues(),
    i;
  for (i = 1; i < R.length; i++)
    if (String(R[i][0]) === String(d.code))
      return {
        ok: 1,
        status: OKST[R[i][18]] ? "paid" : R[i][18] === "رد" ? "rejected" : "pending",
      };
  return { ok: 0 };
}
/* ---------- زمان‌بندها و هشدار ---------- */
function setupTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("tick5_").timeBased().everyMinutes(5).create();
}
/* ---------- نصب اولیه: یک‌بار اجرا کنید ---------- */
function memberRow_(nid) {
  var sh = sh_(SH.M);
  if (!sh) return null;
  var v = sh.getDataRange().getValues(),
    i,
    k;
  for (i = 1; i < v.length; i++) {
    k = ("0000000000" + fixFa_(v[i][2]).replace(/\D/g, "")).slice(-10);
    if (k === nid) return { fn: normName_(v[i][0]), ln: normName_(v[i][1]) };
  }
  return null;
}
function member_(d) {
  var nid = fixFa_(d.nid).trim();
  if (!nidOk_(nid)) return { ok: 0, error: "nid" };
  var m = memberRow_(nid);
  return m ? { ok: 1, fn: m.fn } : { ok: 0, error: "nf" };
}
function cards_() {
  var sh = sh_(SH.C),
    o = {};
  if (!sh) return o;
  sh.getDataRange()
    .getValues()
    .forEach(function (r, i) {
      if (i && r[0] && r[1]) o[normName_(r[0])] = { card: String(r[1]), name: String(r[2] || "") };
    });
  return o;
}
/* ---------- نصب اولیه: یک‌بار اجرا کنید ---------- */
function setup() {
  var b = ss_(),
    mk = function (n, h) {
      var s = b.getSheetByName(n) || b.insertSheet(n);
      if (h && s.getLastRow() == 0) {
        s.appendRow(h);
        s.setFrozenRows(1);
      }
      return s;
    };
  var S = mk(SH.S);
  if (S.getLastRow() == 0)
    S.getRange(1, 1, 18, 2).setValues([
      ["PRICE_TOMAN", 2400000],
      ["CAPACITY", 110],
      ["OPEN", "2026-12-10T00:00:00+03:30"],
      ["CLOSE", "2026-12-19T23:59:59+03:30"],
      ["EXTEND_DAYS", 0],
      ["CLOSE_TEXT", "شنبه ۲۸ آذر، ساعت ۲۴"],
      ["CLOSE_TEXT_EXT", ""],
      ["RESERVE_MIN", 20],
      ["CARD", ""],
      ["CARD_NAME", ""],
      ["SUPPORT", ""],
      ["MOSQUE", "مسجد الرسول"],
      ["MAP_URL", "https://nshn.ir/7arbvZgipxpe7H"],
      ["CHANNELS", '[{"n":"ایتا","u":"https://eitaa.com/etekaf_kanoonn"}]'],
      ["CODES", "{}"],
      ["ADMIN_EMAIL", ""],
      ["CLOSED", "خیر"],
      ["FOLDER_ID", ""],
    ]);
  mk(SH.R, HEAD.R);
  mk(SH.V, HEAD.V);
  var M = mk(SH.M, ["نام", "نام خانوادگی", "کد ملی"]);
  M.getRange("C:C").setNumberFormat("@");
  var C = mk(SH.C, ["پایه", "شماره کارت", "به نام"]);
  C.getRange("B:B").setNumberFormat("@");
  if (C.getLastRow() == 1)
    C.getRange(2, 1, 4, 3).setValues([
      ["ششم", "", ""],
      ["هفتم", "", ""],
      ["هشتم", "", ""],
      ["نهم", "", ""],
    ]);
  var D = mk(SH.D);
  D.clear();
  D.getRange(1, 1, 5, 2).setFormulas([
    [
      "ثبت‌نام قطعی",
      "=COUNTIF('ثبت‌نام‌ها'!S:S,\"پرداخت‌شده\")+COUNTIF('ثبت‌نام‌ها'!S:S,\"تأیید دستی\")",
    ],
    ["عضو", "=COUNTIF('ثبت‌نام‌ها'!T:T,\"عضو\")"],
    ["غیرعضو", "=COUNTIF('ثبت‌نام‌ها'!T:T,\"غیرعضو\")"],
    ["کل ثبت‌شده", "=COUNTA('ثبت‌نام‌ها'!A:A)-1"],
    ["ظرفیت", "=INDEX('تنظیمات'!B:B,MATCH(\"CAPACITY\",'تنظیمات'!A:A,0))"],
  ]);
  var R = b.getSheetByName(SH.R);
  R.getRange("S2:S").setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["پرداخت‌شده", "تأیید دستی", "رد", "لغو"], true)
      .build(),
  );
}
function tick5_() {
  try {
    var p = PropertiesService.getScriptProperties(),
      R = sh_(SH.R).getDataRange().getValues(),
      now = Date.now(),
      fresh = 0,
      last = +p.getProperty("digest") || now,
      i,
      em = set_().ADMIN_EMAIL;
    for (i = 1; i < R.length; i++) if (new Date(R[i][1]).getTime() > last) fresh++;
    if (now - last >= 72e5) {
      if (fresh && em)
        MailApp.sendEmail(em, "گزارش اعتکاف", "ثبت‌نام جدید در ۲ ساعت گذشته: " + fresh);
      p.setProperty("digest", String(now));
    } else if (!p.getProperty("digest")) p.setProperty("digest", String(now));
  } catch (x) {
    mail_("err", "خطا در سامانهٔ اعتکاف", String(x.stack || x), 3e5);
  }
}
