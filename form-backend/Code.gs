/**
 * আহবান — যোগদান ফর্মের ডেটা Google Sheet-এ জমা রাখার স্ক্রিপ্ট
 *
 * সেটআপ (একবার):
 * 1. নতুন একটি Google Sheet খুলুন (যেমন "আহবান — আবেদন")
 * 2. Extensions → Apps Script → এই পুরো ফাইলটি পেস্ট করে Save করুন
 * 3. Deploy → New deployment → টাইপ: Web app
 *      Execute as:     Me
 *      Who has access: Anyone
 *    → Deploy → Authorize access (নিজের অ্যাকাউন্ট বাছাই → Advanced → Go to … → Allow)
 * 4. যে "Web app URL" (https://script.google.com/macros/s/…/exec) পাবেন,
 *    সেটি index.html-এর CONFIG.contact.sheetUrl-এ বসান।
 *
 * কোড বদলালে: Deploy → Manage deployments → ✏️ → Version: New version → Deploy
 * (নতুন deployment বানালে URL বদলে যাবে।)
 */

const SHEET_NAME = "আবেদন";
const FIELDS  = ["name", "phone", "institution", "upazila", "type", "interests", "message", "page"];
const HEADERS = ["সময়", "নাম", "মোবাইল", "শিক্ষা প্রতিষ্ঠান", "উপজেলা", "সদস্যপদ", "আগ্রহ", "মতামত", "পেজ"];

/* ঐচ্ছিক: নতুন আবেদন এলে ইমেইল পেতে চাইলে এখানে ইমেইল দিন, নইলে "" রাখুন */
const NOTIFY_EMAIL = "";

/* মতামত ফর্ম — একই Sheet-এর আলাদা "মতামত" ট্যাবে জমা হয় (নাম ও যোগাযোগ ঐচ্ছিক) */
const OP_SHEET   = "মতামত";
const OP_FIELDS  = ["name", "contact", "topic", "message", "page"];
const OP_HEADERS = ["সময়", "নাম", "যোগাযোগ", "বিষয়", "মতামত", "পেজ"];

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return json({ ok: true });                       // honeypot — bot হলে নীরবে বাদ
  if (p.form === "opinion") return saveOpinion(p);
  if (!p.name || !p.phone) return json({ ok: false, error: "missing fields" });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(HEADERS);
      sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold").setBackground("#e8141c").setFontColor("#ffffff");
      sh.setFrozenRows(1);
    }
    const row = FIELDS.map(k => clean(p[k], k === "phone"));
    sh.appendRow([new Date(), ...row]);

    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, "আহবান — নতুন আবেদন: " + p.name,
        HEADERS.slice(1).map((h, i) => h + ": " + (row[i] || "-").replace(/^'/, "")).join("\n") + "\n\n" + ss.getUrl());
    }
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function saveOpinion(p) {
  if (!String(p.message || "").trim()) return json({ ok: false, error: "empty message" });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(OP_SHEET) || ss.insertSheet(OP_SHEET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(OP_HEADERS);
      sh.getRange(1, 1, 1, OP_HEADERS.length).setFontWeight("bold").setBackground("#1db07a").setFontColor("#ffffff");
      sh.setFrozenRows(1);
    }
    const row = OP_FIELDS.map(k => clean(p[k], k === "contact"));
    sh.appendRow([new Date(), ...row]);
    if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, "আহবান — নতুন মতামত" + (p.topic ? " (" + p.topic + ")" : ""),
        OP_HEADERS.slice(1).map((h, i) => h + ": " + (row[i] || "-").replace(/^'/, "")).join("\n") + "\n\n" + ss.getUrl());
    }
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, info: "Ahban join + opinion endpoint v2" });
}

/* লম্বা ইনপুট কেটে ছোট করা, আর ফর্মুলা-ইনজেকশন (=, +, -, @) ঠেকানো।
   মোবাইল নম্বর সবসময় টেক্সট — নইলে Sheet শুরুর 0 মুছে দেয়। */
function clean(v, asText) {
  let s = String(v == null ? "" : v).trim().slice(0, 1500);
  if (asText || /^[=+\-@]/.test(s)) s = "'" + s;
  return s;
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
