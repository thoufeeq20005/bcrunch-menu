/**
 * B-Crunch online orders: Google Apps Script backend
 * ---------------------------------------------------
 * - Gives every order a counter number (starts again from 1 every day, India time)
 * - Emails the order to ADMIN_EMAIL from your own Gmail (no password or API key needed)
 * - Logs every order in the "Orders" tab of this Google Sheet
 * - Re-checks every price here, so nobody can change prices from their phone
 *
 * Setup: see SETUP.md. After editing this file, use Deploy > Manage deployments > Edit > New version.
 */

const ADMIN_EMAIL = "";   // where orders are sent (the cook). Empty = the Google account that owns this script
const SHOP_NAME   = "B-Crunch Fried Chicken";
const SHEET_ID    = "1Guya0a2y7cbAPNHDeHS8NXsCmAxRB3vZBIYGWjbSfCc";   // the "B-Crunch Orders" Google Sheet
const MAX_QTY     = 20;     // max of one item per order
const MAX_LINES   = 30;     // max different items per order

// Prices must match the menu website. "Name|Roll" / "Name|Plate" for shawarma.
const MENU = {
  "Crunchy Popcorn": 80,
  "Golden Lollipops (3 pcs)": 100,
  "Classic Crunch": 100,
  "Peri Peri Crunch": 120,
  "Inferno Crunch": 120,
  "Loaded Fries": 150,
  "Classic Shawarma|Roll": 80,
  "Classic Shawarma|Plate": 120,
  "Devil's Shawarma|Roll": 100,
  "Devil's Shawarma|Plate": 140,
  "Cheese Burst Shawarma|Roll": 100,
  "Cheese Burst Shawarma|Plate": 140,
  "Lays Shawarma|Roll": 120,
  "Lays Shawarma|Plate": 120,
  "Fried Chicken Wrap": 90,
  "Classic Burger": 90,
  "Nashville Burger": 100,
  "Shawarma Burger": 100,
  "Crispy Fried Chicken Sandwich": 90,
  "Shawarma Sandwich": 90,
  "French Fries": 50,
  "Peri Peri Fries": 70,
  "Momos (Veg / Non-Veg)": 60,
  "Bread Omelette": 50,
  "Cheese Bread Omelette": 60,
  "Chicken Bread Omelette": 80,
  "Cheese Slice": 20,
  "Extra Mayo": 20,
  "Mojito": 50,
  "Brownie": 40
};

function doPost(e) {
  try {
    const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");

    // ---- validate customer
    const name  = String(d.name || "").replace(/\s+/g, " ").trim().slice(0, 40);
    const phone = String(d.phone || "").replace(/\D/g, "").slice(-10);
    const note  = String(d.note || "").trim().slice(0, 140);
    if (name.length < 2) return reply({ ok: false, error: "Please enter your name." });
    if (!/^[6-9]\d{9}$/.test(phone)) return reply({ ok: false, error: "Please enter a valid 10-digit mobile number." });

    // ---- validate items and recompute prices on the server
    const raw = Array.isArray(d.items) ? d.items.slice(0, MAX_LINES) : [];
    const items = [];
    for (const i of raw) {
      const n = String(i.n || ""), l = String(i.l || "");
      const key = l ? n + "|" + l : n;
      const price = MENU[key];
      const q = Math.floor(Number(i.q));
      if (price === undefined) return reply({ ok: false, error: "\"" + key + "\" is not on the menu any more. Please refresh the page." });
      if (!(q >= 1 && q <= MAX_QTY)) return reply({ ok: false, error: "Please keep each item between 1 and " + MAX_QTY + "." });
      items.push({ n: n, l: l, q: q, p: price });
    }
    if (!items.length) return reply({ ok: false, error: "Your order is empty." });
    const total = items.reduce((s, i) => s + i.p * i.q, 0);

    // ---- same order sent twice (double tap / retry)? give back the same number
    const cache = CacheService.getScriptCache();
    const oid = String(d.id || "").replace(/[^a-z0-9]/gi, "").slice(0, 40);
    if (oid) {
      const prev = cache.get("o_" + oid);
      if (prev) return reply({ ok: true, token: Number(prev), total: total });
    }

    // ---- next counter number (locked so two phones never get the same number)
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    let token;
    try {
      const props = PropertiesService.getScriptProperties();
      const today = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
      if (props.getProperty("day") !== today) { props.setProperty("day", today); props.setProperty("n", "0"); }
      token = Number(props.getProperty("n") || 0) + 1;
      props.setProperty("n", String(token));
      if (oid) cache.put("o_" + oid, String(token), 1800);
    } finally {
      lock.releaseLock();
    }

    const when = Utilities.formatDate(new Date(), "Asia/Kolkata", "dd MMM yyyy, h:mm a");
    const itemText = items.map(i => i.q + " x " + i.n + (i.l ? " (" + i.l + ")" : "")).join("\n");

    // ---- log in the sheet (the order counts even if email fails)
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName("Orders") || ss.insertSheet("Orders");
    if (sh.getLastRow() === 0) {
      sh.appendRow(["Order #", "Time", "Name", "Phone", "Items", "Total (₹)", "Note", "Status"]);
      sh.setFrozenRows(1);
    }
    // the leading ' stops Sheets treating names/notes that start with = + - @ as formulas
    const safe = s => /^[=+\-@]/.test(s) ? "'" + s : s;
    sh.appendRow([token, when, safe(name), "'" + phone, safe(itemText), total, safe(note), "New"]);

    // ---- email the cook
    try {
      MailApp.sendEmail({
        to: adminEmail(),
        subject: "New order #" + token + " - " + name + " - Rs " + total,
        body: "Order #" + token + "\n" + when + "\n\n" + name + "  +91 " + phone + "\n\n" + itemText +
              "\n\nTotal: Rs " + total + (note ? "\nNote: " + note : "") + "\n\nPay at counter.",
        htmlBody: emailHtml(token, when, name, phone, items, total, note),
        name: SHOP_NAME + " Orders"
      });
    } catch (mailErr) {
      console.error("Email failed for order " + token + ": " + mailErr);
    }

    return reply({ ok: true, token: token, total: total });
  } catch (err) {
    console.error(err);
    return reply({ ok: false, error: "Something went wrong at the shop. Please order at the counter." });
  }
}

// Opening the web app link in a browser shows this (handy to check it's live).
function doGet() {
  return reply({ ok: true, shop: SHOP_NAME, ordersToday: todayCount() });
}

function todayCount() {
  const props = PropertiesService.getScriptProperties();
  const today = Utilities.formatDate(new Date(), "Asia/Kolkata", "yyyy-MM-dd");
  return props.getProperty("day") === today ? Number(props.getProperty("n") || 0) : 0;
}

function adminEmail() {
  return ADMIN_EMAIL || Session.getEffectiveUser().getEmail();
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function esc(s) {
  return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}

function emailHtml(token, when, name, phone, items, total, note) {
  const rows = items.map(i =>
    '<tr><td style="padding:10px 0;border-bottom:1px solid #eee;font-size:17px"><b>' + i.q + ' ×</b> ' + esc(i.n) +
    (i.l ? ' <span style="color:#777">(' + esc(i.l) + ')</span>' : '') +
    '</td><td style="padding:10px 0;border-bottom:1px solid #eee;text-align:right;white-space:nowrap">₹' + (i.p * i.q) + '</td></tr>'
  ).join("");
  return '<div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;color:#111">' +
    '<div style="background:#111;color:#f2b233;padding:18px 20px;border-radius:12px 12px 0 0">' +
      '<div style="font-size:14px;color:#ccc">' + esc(SHOP_NAME) + ' · new order</div>' +
      '<div style="font-size:44px;font-weight:bold;line-height:1.1">#' + token + '</div>' +
      '<div style="font-size:13px;color:#ccc">' + esc(when) + '</div></div>' +
    '<div style="border:1px solid #eee;border-top:0;padding:16px 20px;border-radius:0 0 12px 12px">' +
      '<p style="margin:0 0 4px;font-size:18px"><b>' + esc(name) + '</b></p>' +
      '<p style="margin:0 0 14px"><a href="tel:+91' + phone + '" style="color:#0a58ca">+91 ' + phone + '</a></p>' +
      '<table style="width:100%;border-collapse:collapse">' + rows +
        '<tr><td style="padding:12px 0;font-size:18px"><b>Total</b></td><td style="padding:12px 0;text-align:right;font-size:18px"><b>₹' + total + '</b></td></tr></table>' +
      (note ? '<p style="background:#fff7e0;padding:10px 12px;border-radius:8px;margin:8px 0 0"><b>Note:</b> ' + esc(note) + '</p>' : '') +
      '<p style="color:#777;font-size:13px;margin:14px 0 0">Customer pays at the counter.</p>' +
    '</div></div>';
}

// Run this once from the editor (select testEmail ▸ Run) to approve permissions and get a sample email.
function testEmail() {
  SpreadsheetApp.openById(SHEET_ID).getName();   // also checks the Sheet can be opened
  MailApp.sendEmail({
    to: adminEmail(),
    subject: "B-Crunch order test #0",
    htmlBody: emailHtml(0, "test", "Test Customer", "9876543210", [{ n: "Classic Crunch", l: "", q: 2, p: 100 }, { n: "Classic Shawarma", l: "Plate", q: 1, p: 120 }], 320, "This is a test"),
    name: SHOP_NAME + " Orders"
  });
}
