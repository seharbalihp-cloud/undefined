// SIZE: UNDEFINED orders backend. Paste into Extensions > Apps Script of your Google Sheet.
// Before using the admin screen: Project Settings > Script properties > add ADMIN_PASS with a long passcode.
const SHEET = "Orders";
const PRICES = { ah1: 1399, ah2: 1399, ah3: 1499, bh: 1199, un: 1499, dd1: 1299, dd2: 1299, dd3: 1299, xh: 1499, xt: 1289 };
const NAMES = { ah1: "Lemon Theory", ah2: "Tequila Problems", ah3: "Jamun After Dark", bh: "Black Hood", un: "UNDEFINED", dd1: "Dooms Day - Brush", dd2: "Dooms Day - Red", dd3: "Dooms Day - Green", xh: "Christmas Hoodie", xt: "Christmas Tee" };
const SIZES = ["S", "M", "L", "XL"];
const STATUS = ["Approved", "In production", "Shipped", "Delivered", "Cancelled"];
const PAY = ["Awaiting payment", "Paid"];
const HEAD = ["Order ID", "Placed at", "Status", "Payment", "Items", "Total (INR)", "Name", "Phone", "Email", "Address", "City", "State", "Pincode", "Manufacturer notes", "Shiprocket tracking"];

// Run once from the editor (select "setup", press Run).
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(HEAD);
  sh.setFrozenRows(1);
  const rule = (l) => SpreadsheetApp.newDataValidation().requireValueInList(l, true).build();
  sh.getRange("C2:C1000").setDataValidation(rule(STATUS));
  sh.getRange("D2:D1000").setDataValidation(rule(PAY));
}

const sheet = () => SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET);
const json = (o) => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const clean = (s) => { s = String(s == null ? "" : s).slice(0, 300); return /^[=+\-@]/.test(s) ? "'" + s : s; };
const unq = (s) => String(s == null ? "" : s).replace(/^'/, "");

function auth(pass) {
  const c = CacheService.getScriptCache();
  const fails = Number(c.get("fails") || 0);
  if (fails >= 10) return false; // locked for 15 minutes after 10 wrong tries
  const real = PropertiesService.getScriptProperties().getProperty("ADMIN_PASS");
  const ok = !!real && real.length >= 8 && pass === real;
  if (ok) c.remove("fails"); else c.put("fails", String(fails + 1), 900);
  return ok;
}

function doPost(e) {
  try {
    const o = JSON.parse(e.postData.contents);
    if (o.action === "list" || o.action === "update") return admin(o);
    return placeOrder(o);
  } catch (err) { return json({ ok: false }); }
}

function placeOrder(o) {
  if (!o.id || !Array.isArray(o.items) || !o.items.length || o.items.length > 20) return json({ ok: false });
  let total = 0; const lines = [];
  for (const i of o.items) {
    const q = Math.floor(Number(i.q));
    if (!PRICES[i.id] || SIZES.indexOf(i.s) < 0 || !(q >= 1 && q <= 10)) return json({ ok: false });
    total += PRICES[i.id] * q;
    lines.push(NAMES[i.id] + " (" + i.s + ") x" + q);
  }
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  sheet().appendRow([clean(o.id), new Date(), "Approved", "Awaiting payment", lines.join("; "), total,
    clean(o.name), "'" + clean(o.phone), clean(o.email), clean(o.address), clean(o.city), clean(o.state), "'" + clean(o.pin), "", ""]);
  lock.releaseLock();
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), "New order " + o.id + " (Rs. " + total + ")",
    lines.join("\n") + "\n\n" + clean(o.name) + "\n" + clean(o.phone) + "\n" + clean(o.address) + ", " + clean(o.city) + ", " + clean(o.state) + " " + clean(o.pin) + "\n\nStatus: Approved. Payment: Awaiting payment.");
  return json({ ok: true });
}

function admin(o) {
  if (!auth(o.pass)) return json({ ok: false, error: "auth" });
  const sh = sheet(), v = sh.getDataRange().getValues();
  if (o.action === "list") {
    return json({ ok: true, rows: v.slice(1).map((r) => ({ id: unq(r[0]), at: r[1], status: r[2], pay: r[3], items: r[4], total: r[5], name: unq(r[6]), phone: unq(r[7]), email: unq(r[8]), addr: unq(r[9]), city: unq(r[10]), state: unq(r[11]), pin: unq(r[12]), notes: unq(r[13]), track: unq(r[14]) })).reverse() });
  }
  if (STATUS.indexOf(o.status) < 0 || PAY.indexOf(o.pay) < 0) return json({ ok: false, error: "bad" });
  for (let i = 1; i < v.length; i++) {
    if (unq(v[i][0]) === String(o.id)) {
      sh.getRange(i + 1, 3, 1, 2).setValues([[o.status, o.pay]]);
      sh.getRange(i + 1, 14, 1, 2).setValues([[clean(o.notes), clean(o.track)]]);
      return json({ ok: true });
    }
  }
  return json({ ok: false, error: "notfound" });
}
