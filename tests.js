/**
 * Test Suite for Receipt Extractor.
 * Run with: node tests.js
 *
 * Loads the REAL production files (every .js file in this folder except this one —
 * the same set clasp pushes) into Node with mocked Apps Script services, then
 * exercises the actual entry points: doGet, checkAndNotify, getGeminiCategory and
 * the maintenance tools. Nothing here re-implements production logic.
 *
 * NOTE: This file must stay excluded from `clasp push` (see .claspignore) —
 * Apps Script runs top-level code of every file on every execution.
 */
var fs = require("fs");
var path = require("path");
var vm = require("vm");

// =====================================================================
// Mock Apps Script environment
// =====================================================================

var RATES = { USD: 3.7, EUR: 4.0, CZK: 0.16, GBP: 4.7 };
var TX_HEADER = ["Date", "Merchant", "Amount", "Category", "Raw Text"];
var env; // Per-test state, rebuilt by setupEnv()

function FakeSheet(name, rows, id) {
  this.name = name;
  this.rows = rows.map(function (r) { return r.slice(); });
  this.id = id;
  this.appendError = null;
}
FakeSheet.prototype.getLastRow = function () { return this.rows.length; };
FakeSheet.prototype.getSheetId = function () { return this.id; };
FakeSheet.prototype.appendRow = function (values) {
  if (this.appendError) throw this.appendError;
  this.rows.push(values.slice());
};
FakeSheet.prototype.deleteRow = function (n) { this.rows.splice(n - 1, 1); };
FakeSheet.prototype.getRange = function (row, col, numRows, numCols) {
  numRows = numRows === undefined ? 1 : numRows;
  numCols = numCols === undefined ? 1 : numCols;
  // Mirrors the real Apps Script error
  if (numRows < 1) throw new Error("The number of rows in the range must be at least 1.");
  if (numCols < 1) throw new Error("The number of columns in the range must be at least 1.");
  var sheet = this;
  return {
    getValues: function () {
      var out = [];
      for (var r = 0; r < numRows; r++) {
        var src = sheet.rows[row - 1 + r] || [];
        var line = [];
        for (var c = 0; c < numCols; c++) {
          var v = src[col - 1 + c];
          line.push(v === undefined ? "" : v);
        }
        out.push(line);
      }
      return out;
    },
    getValue: function () { return this.getValues()[0][0]; },
    setValue: function (v) { this.setValues([[v]]); },
    setValues: function (values) {
      for (var r = 0; r < numRows; r++) {
        if (!sheet.rows[row - 1 + r]) sheet.rows[row - 1 + r] = [];
        for (var c = 0; c < numCols; c++) sheet.rows[row - 1 + r][col - 1 + c] = values[r][c];
      }
    }
  };
};

function makeSpreadsheet(sheetRows) {
  var map = {};
  var nextId = 0;
  Object.keys(sheetRows).forEach(function (n) { map[n] = new FakeSheet(n, sheetRows[n], nextId++); });
  return {
    sheets: map,
    getSheetByName: function (n) { return map[n] || null; },
    insertSheet: function (n) { map[n] = new FakeSheet(n, [], nextId++); return map[n]; },
    getUrl: function () { return "https://docs.google.com/spreadsheets/d/TEST/edit"; },
    getSpreadsheetTimeZone: function () { return "Asia/Jerusalem"; }
  };
}

function jsonResponse(code, obj) {
  return {
    getResponseCode: function () { return code; },
    getContentText: function () { return JSON.stringify(obj); }
  };
}

function fakeFetch(url, options) {
  env.fetches.push(url);
  if (url.indexOf("exchangerate-api.com") > -1) {
    if (env.rateFail) throw new Error("Exception: Address unavailable");
    var cur = url.split("/").pop();
    return jsonResponse(200, { rates: env.rateMissing ? {} : { ILS: RATES[cur] } });
  }
  if (url.indexOf("frankfurter.app") > -1) {
    var from = /from=(\w+)/.exec(url)[1];
    return jsonResponse(200, { rates: { ILS: RATES[from] } });
  }
  if (url.indexOf("generativelanguage.googleapis.com") > -1) {
    var callIdx = env.geminiCalls.length;
    env.geminiCalls.push({ url: url, lockHeld: env.lockHeld, payload: options && options.payload });
    var status = (env.geminiStatuses && callIdx < env.geminiStatuses.length) ? env.geminiStatuses[callIdx] : 200;
    if (status !== 200) {
      return jsonResponse(status, { error: { code: status, message: "Mock Gemini error " + status } });
    }
    return jsonResponse(200, { candidates: [{ content: { parts: [{ text: env.geminiReply }] } }] });
  }
  if (url.indexOf("api.telegram.org") > -1) {
    env.telegram.push({ url: url, payload: options && options.payload });
    return jsonResponse(200, { ok: true });
  }
  throw new Error("Unexpected fetch in test: " + url);
}

// Chainable stub for the Charts builder API (any property / call returns the stub)
var chartsStub = new Proxy(function () {}, {
  get: function (t, prop) {
    if (prop === "getAs") return function () { return { fakeBlob: true }; };
    return chartsStub;
  },
  apply: function () { return chartsStub; }
});

function setupEnv(opts) {
  opts = opts || {};
  var sheets = {
    Transactions: [TX_HEADER].concat(opts.transactions || []),
    Categories: [["Merchant", "Category"]].concat(opts.categories || []),
    Dashboard: opts.dashboard || [["", "", "", "", "Category", "Budget", "Spent"]]
  };
  if (opts.debug) {
    sheets.Debug = [["Date", "Parameters"]].concat(opts.debug);
  }
  var ss = makeSpreadsheet(sheets);
  env = {
    ss: ss,
    lockHeld: false,
    lockBusy: !!opts.lockBusy,
    rateFail: !!opts.rateFail,
    rateMissing: !!opts.rateMissing,
    geminiReply: opts.geminiReply === undefined ? "Groceries" : opts.geminiReply,
    geminiStatuses: opts.geminiStatuses || null,
    geminiCalls: [],
    telegram: [],
    fetches: [],
    alerts: [],
    scriptProperties: null
  };

  globalThis.SpreadsheetApp = {
    getActiveSpreadsheet: function () { return ss; },
    flush: function () {},
    getUi: function () { return { alert: function (m) { env.alerts.push(String(m)); } }; }
  };
  globalThis.ContentService = {
    createTextOutput: function (t) { return { text: t, getContent: function () { return t; } }; }
  };
  globalThis.LockService = {
    getScriptLock: function () {
      return {
        waitLock: function () {
          if (env.lockBusy) throw new Error("Lock timeout: another process was holding the lock for too long.");
          env.lockHeld = true;
        },
        releaseLock: function () { env.lockHeld = false; },
        hasLock: function () { return env.lockHeld; }
      };
    }
  };
  var scriptProps = Object.assign({
    TELEGRAM_BOT_TOKEN: "TEST_BOT_TOKEN",
    TELEGRAM_CHAT_IDS: "111111111,222222222",
    GEMINI_API_KEY: "TEST_GEMINI_KEY"
  }, opts.scriptProperties || {});
  env.scriptProperties = scriptProps;

  globalThis.PropertiesService = {
    getScriptProperties: function () {
      return {
        getProperty: function (key) { return scriptProps[key] || null; },
        setProperty: function (key, val) { scriptProps[key] = String(val); }
      };
    }
  };
  globalThis.UrlFetchApp = { fetch: fakeFetch };
  globalThis.Utilities = {
    sleep: function () {},
    formatDate: function () { return "October"; }
  };
  globalThis.Charts = chartsStub;
  return env;
}

// =====================================================================
// Load the real production code (same file set clasp pushes)
// =====================================================================

var SOURCE_FILES = fs.readdirSync(__dirname)
  .filter(function (f) { return /\.js$/.test(f) && f !== path.basename(__filename); })
  .sort();
SOURCE_FILES.forEach(function (f) {
  vm.runInThisContext(fs.readFileSync(path.join(__dirname, f), "utf8"), { filename: f });
});

// =====================================================================
// Helpers
// =====================================================================

function send(merchant, text, extraParams) {
  var params = { text: text };
  if (merchant !== undefined) params.merchant = merchant;
  if (extraParams) {
    Object.keys(extraParams).forEach(function (k) { params[k] = extraParams[k]; });
  }
  var out = doGet({ parameter: params });
  return out.text;
}
function txRows() { return env.ss.sheets.Transactions.rows.slice(1); }
function lastTx() {
  var r = txRows()[txRows().length - 1];
  if (!r) return null;
  return { date: r[0], merchant: r[1], amount: r[2], category: r[3], raw: r[4], location: r[5] };
}
function cachedMerchants() {
  return env.ss.sheets.Categories.rows.slice(1).map(function (r) { return String(r[0]); });
}
function hoursAgo(h) { return new Date(Date.now() - h * 3600 * 1000); }
function minutesAgo(m) { return new Date(Date.now() - m * 60 * 1000); }

function AssertionError(msg) { this.message = msg; }
function eq(actual, expected, label) {
  if (JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new AssertionError((label ? label + ": " : "") + "expected " + JSON.stringify(expected) + ", got " + JSON.stringify(actual));
  }
}
function approx(actual, expected, label) {
  if (typeof actual !== "number" || isNaN(actual) || Math.abs(actual - expected) > 0.011) {
    throw new AssertionError((label ? label + ": " : "") + "expected ≈" + expected + ", got " + JSON.stringify(actual) + " (" + typeof actual + ")");
  }
}
function ok(cond, msg) { if (!cond) throw new AssertionError(msg); }

// =====================================================================
// Runner
// =====================================================================

var passed = 0;
var failures = [];
var realLog = console.log;

function section(title) { realLog("\n" + title); }
function test(name, fn) {
  var logs = [];
  console.log = function () { logs.push(Array.prototype.slice.call(arguments).join(" ")); };
  var error = null;
  try { fn(); } catch (e) { error = e; }
  console.log = realLog;
  if (!error) {
    passed++;
    realLog("  ✅ PASS: " + name);
  } else {
    failures.push(name);
    realLog("  ❌ FAIL: " + name);
    realLog("       " + (error instanceof AssertionError ? error.message : "Uncaught " + (error && error.stack || error)));
    if (logs.length) realLog("       (last log: " + logs[logs.length - 1] + ")");
  }
}

realLog("==========================================");
realLog("🧪 Running Receipt Extractor Tests...");
realLog("   Loaded: " + SOURCE_FILES.join(", "));
realLog("==========================================");

// ---------------------------------------------------------------------
section("1. Spam & Ad Filter (regression)");

test("Ad with promo keyword should be rejected", function () {
  setupEnv();
  eq(send("SMS", "מבצע מיוחד 20% הנחה על כל המוצרים!"), "Ignored: Ad");
  eq(txRows().length, 0, "rows written");
});
test("SMS with no transaction keywords should be rejected", function () {
  setupEnv();
  eq(send("SMS", "הודעה כללית ללא מילת מפתח עסקאות ב-100 שח"), "Ignored: SMS Ad");
});
test("Real transaction with 'חוייב' safety word should pass even if ad word is present", function () {
  setupEnv();
  eq(send("SMS", "חשבונך חוייב בסך 150.00 ₪ עבור מבצע הרהיטים"), "Success");
  approx(lastTx().amount, 150);
});
test("Promotional SMS with 'במקום', 'בלבד', 'מועדון', 'כנסו' should be rejected as Ad", function () {
  setupEnv();
  var promo = "דאגנו לכם למכונת ברד וגלידה 3 ב-1 של SAUTER ב-₪599 בלבד במקום ₪1,490 ועוד מוצרים מטורפים במחירי מועדון שווים. כנסו להציץ >>";
  eq(send("SAUTER", promo), "Ignored: Ad");
  eq(send("SMS", promo), "Ignored: Ad");
  eq(send("050-1234567", promo), "Ignored: Ad");
  eq(txRows().length, 0, "rows written");
});
test("Promotional SMS with 'להסרה' opt-out should be rejected as Ad", function () {
  setupEnv();
  eq(send("Castro", "סופר סייל! כל החנות עד 50% הנחה. להסרה השב הסר"), "Ignored: Ad");
  eq(txRows().length, 0, "rows written");
});
test("Credit card promo SMS containing 'בכרטיסי' and 'בסך 10,000 ₪' must be rejected as Ad", function () {
  setupEnv();
  var flyCardAd = "מצטרפים עכשיו ל-FLY CARD PREMIUM של אמריקן אקספרס, נהנים מפטור מדמי כרטיס ומקבלים כרטיס טיסה מתנה...\nרק בכרטיסי אמריקן אקספרס\nלפרטים המלאים: https://example.com למצטרפים חדשים בהתאם לתקנון המבצע, עד 31.12.26. כפוף לרכישות בסך 10,000 ₪ עד 31.03.27. אי־עמידה בפירעון ההלוואה או האשראי עלולה לגרור ריבית פיגורים.\nלהסרה מרשימת התפוצה ב SMS יש לשלוח הסר למספר 0530000000";
  eq(send("Amex", flyCardAd), "Ignored: Ad");
  eq(send("SMS", flyCardAd), "Ignored: Ad");
  eq(txRows().length, 0, "rows written");
});
test("Promo SMS with unsubscribe footer is rejected even if it mentions a transaction safety word", function () {
  setupEnv();
  eq(send("PromoCard", "בצע עסקה בסך 500 ₪ וקבל מתנה! להסרה מרשימת התפוצה יש לשלוח הסר"), "Ignored: Ad");
  eq(txRows().length, 0, "rows written");
});
test("MacroDroid temporary receipt notification should be rejected", function () {
  setupEnv();
  eq(send("Preparing your receipt...", "Processing"), "Ignored: Temporary");
});
test("Isracard monthly billing summary SMS should be rejected and not logged as a transaction", function () {
  setupEnv();
  var sms = "היי, הסכום החודשי לחיוב ב- 02/12, בכרטיס שלך המסתיים ב- 1234, הוא  4321.50 ש\"ח.\n" +
    "פירוט החיובים ופרטים נוספים ממתינים לך באתר או באפליקציה:  https://isracard.onelink.me/bajD/example1/?link=TransactionsDetails\n" +
    "שמחים לעזור,  ישראכרט";
  eq(send("Isracard", sms), "Ignored: Monthly Summary");
  eq(txRows().length, 0, "monthly summary must not write a transaction row");
});
test("Other issuer monthly billing summary phrasings should be rejected", function () {
  setupEnv();
  eq(send("Cal", "סכום החיוב החודשי בכרטיסך 1234 הוא 3,500 ש\"ח"), "Ignored: Monthly Summary");
  eq(send("MAX", "החיוב החודשי שלך יירד מחשבונך בסך 2,100 ₪"), "Ignored: Monthly Summary");
  eq(txRows().length, 0, "no rows should be written");
});

// ---------------------------------------------------------------------
section("2. Merchant Name Parsing (regression)");

test("Clean Isracard format", function () {
  setupEnv();
  send("SMS", "בסך 52.94 ILS בaliexpress - LUXEMBOURG.");
  eq(lastTx().merchant, "aliexpress - LUXEMBOURG");
});
test("Clean Isracard format with transaction date prefix", function () {
  setupEnv();
  send("Isracard", "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-14/10 בסך 500.00 ש\"ח בד\"ר בוקסנבאום בע\"מ.\nלמידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example1.\nלשירותך,  ישראכרט");
  eq(lastTx().merchant, "ד\"ר בוקסנבאום בע\"מ");
  approx(lastTx().amount, 500);
});
test("Clean Isracard format with internal dots in merchant acronym (אי.אם.פי.אם)", function () {
  setupEnv();
  send("Isracard", "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-24/10 בסך 60.71 ש\"ח באי.אם.פי.אם כצנלסון.\nלמידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example1.\nלשירותך,  ישראכרט");
  eq(lastTx().merchant, "אי.אם.פי.אם כצנלסון");
  approx(lastTx().amount, 60.71);
});
test("Clean Isracard format with internal dots in merchant acronym (קיי.אס.פי)", function () {
  setupEnv();
  send("Isracard", "שלום,\nבכרטיסך 1234 אושרה עסקה ב-25/10 בסך 49.00 ש\"ח בקיי.אס.פי מחשבים רמת.\nלמידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example2.\nלשירותך,  ישראכרט");
  eq(lastTx().merchant, "קיי.אס.פי מחשבים רמת");
  approx(lastTx().amount, 49.00);
});
test("Clean Isracard 3DS format with 'בסכום' and 'ב HOLIDAYS LINES בכרטיסך'", function () {
  setupEnv();
  var sms = "חשוב מאוד, לתשומת ליבך-\n" +
    "זיהינו כעת עסקה בסכום 148.14 ILS ב HOLIDAYS LINES בכרטיסך 1234,\n" +
    "חשוב לנו לוודא שפרטי העסקה נכונים ומבוצעים על ידך ובהסכמתך.\n" +
    "להשלמת התשלום באופן סופי מצורף קוד אימות בסוף ההודעה.\n" +
    "הקוד שלך להשלמת העסקה הינו 123456\n" +
    "תמיד לשירותך, ישראכרט\n\n" +
    "Важное уведомление! В данный момент на Вашей кредитной карте которая оканчивается на 1234, проходит сделка на сайте HOLIDAYS LINES на сумму 148.14 ILS.";
  eq(send("Isracard", sms), "Success");
  eq(lastTx().merchant, "HOLIDAYS LINES");
  approx(lastTx().amount, 148.14);
});
test("Clean Cal/Max format", function () {
  setupEnv();
  send("SMS", "עסקה חדשה ב-KSP בסך 499 ש\"ח");
  eq(lastTx().merchant, "KSP");
  approx(lastTx().amount, 499);
});
test("Clean Cal format with 'Cal' sender and 'בכרטיס' (without ך)", function () {
  setupEnv();
  send("Cal", "עסקה ב-שופרסל בסך 120.50 ₪ בכרטיס 1234");
  eq(lastTx().merchant, "שופרסל");
  approx(lastTx().amount, 120.5);
});
test("Clean Cal multiline online/phone format ('המסתיים ב 1234 בGoogle YouTube\\nבסך ...')", function () {
  setupEnv();
  var calSms = "היי, ב 14/11 קיבלנו בקשה לעסקת אינטרנט/טלפון בכרטיס ויזה \nהמסתיים ב 1234 בGoogle YouTube\nבסך 54.90 שח.\nאפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=2018&ts=cal&tm=sms&tc=app304\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms), "Success");
  eq(lastTx().merchant, "Google YouTube");
  approx(lastTx().amount, 54.9);
});
test("Clean Cal foreign transaction SMS ('שמסתיים ב 1234 ... לעסקה בחו\"ל בAIRALO בסך 14.40 $') extracts AIRALO, ignores poisoned Cal cache, and classifies as Vacation", function () {
  var sms = "היי, בכרטיס ויזה  שמסתיים ב 1234 קיבלנו בתאריך 06/12 בקשה לעסקה בחו\"ל בAIRALO בסך 14.40 $.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=2018&ts=cal&tm=sms&tc=app330\nתמיד לשירותך,\nכאל";

  setupEnv({ categories: [["Cal", "Cash Withdraw"]], geminiReply: "Vacation" });
  eq(send("Cal", sms), "Success");
  eq(lastTx().merchant, "AIRALO");
  approx(lastTx().amount, 14.40 * RATES.USD);
  eq(lastTx().category, "Vacation");
  ok(cachedMerchants().indexOf("AIRALO") > -1, "AIRALO should be cached");
  var prompt = JSON.parse(env.geminiCalls[0].payload).contents[0].parts[0].text;
  ok(prompt.indexOf("Airalo") > -1 && prompt.indexOf("eSIM") > -1, "prompt Vacation rule should include Airalo and eSIM");

  setupEnv({ categories: [["Cal", "Cash Withdraw"]], geminiReply: "Uncategorized" });
  eq(send("Cal", sms), "Success");
  eq(lastTx().merchant, "AIRALO");
  eq(lastTx().category, "Vacation");
  eq(env.ss.sheets.Categories.rows.slice(1)[1], ["AIRALO", "Vacation"]);
});
test("Merchant starting with Hebrew Bet ('באג') is not truncated", function () {
  setupEnv();
  send("Isracard", "בכרטיסך 1234 אושרה עסקה ב-14/11 בסך 100.00 ש\"ח בבאג.");
  eq(lastTx().merchant, "באג");
});
test("Clean Cibus format", function () {
  setupEnv();
  send("Cibus", "חויבת ב-45.00 ₪ עבור עסקה במסעדת ג'אפן ג'אפן הסיבוס שלך");
  eq(lastTx().merchant, "ג'אפן ג'אפן");
  approx(lastTx().amount, 45);
});
test("Clean 'Payment to' format", function () {
  setupEnv();
  send("Payment to McDonald's", "Payment to McDonald's ₪45.00");
  eq(lastTx().merchant, "McDonald's");
});
test("Google Wallet Hebrew notification keeps real merchant instead of 'כרטיס Mastercard...'", function () {
  setupEnv();
  eq(send("SUPER PHARM BORUHOV GI", "עסקה בסך 15.00 ₪ בכרטיס Mastercard Corporate Gold ••1234"), "Success");
  eq(lastTx().merchant, "SUPER PHARM BORUHOV GI");
  approx(lastTx().amount, 15);

  setupEnv();
  eq(send("HAVAT NEOMI", "עסקה בסך 14.78 ₪ בכרטיס Mastercard Corporate Gold •• 1234 "), "Success");
  eq(lastTx().merchant, "HAVAT NEOMI");
  approx(lastTx().amount, 14.78);

  setupEnv();
  eq(send("golda", "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234"), "Success");
  eq(lastTx().merchant, "golda");
  approx(lastTx().amount, 16);
});
test("Google Wallet Hebrew card nickname with Hebrew Bet ('בנק הפועלים') still keeps real merchant", function () {
  setupEnv();
  eq(send("golda", "עסקה בסך 16.00 ₪ בכרטיס מאסטרקארד בנק הפועלים ••1234"), "Success");
  eq(lastTx().merchant, "golda");
  approx(lastTx().amount, 16);
});
test("Cal cash withdrawal SMS sets merchant to 'Cal', category to 'Cash Withdraw', and does not cache 'Cal'", function () {
  setupEnv();
  var atmSms = "היי, ב-25/11 בוצעה בכרטיס ויזה המסתיים ב-1234 משיכת מזומן בסך 600 שח.\n" +
    "אפשר לצפות במידע נוסף באפליקצית כאל\n" +
    "https://www.cal-online.co.il/mobile?link=2018&ts=cal&tm=sms&tc=app302\n" +
    "תמיד לשירותך,\nכאל";
  eq(send("Cal", atmSms), "Success");
  eq(lastTx().merchant, "Cal");
  eq(lastTx().category, "Cash Withdraw");
  approx(lastTx().amount, 600);
  eq(env.geminiCalls.length, 0, "Gemini should not be called for cash withdrawal");
  ok(cachedMerchants().indexOf("Cal") === -1, "'Cal' must not be cached");

  var atmSms500 = atmSms.replace("600", "500");
  eq(send("SMS", atmSms500), "Success");
  eq(lastTx().merchant, "Cal");
  eq(lastTx().category, "Cash Withdraw");
  approx(lastTx().amount, 500);
});

// ---------------------------------------------------------------------
section("3. Amount, Currency, Dedup & Cache (regression)");

test("Extract ILS amount from Israeli credit card message", function () {
  setupEnv();
  send("SMS", "עסקה בסך 150.00 ₪ ב-שופרסל");
  approx(lastTx().amount, 150);
});
test("USD is converted to ILS and tagged [Orig:]", function () {
  setupEnv();
  send("Amazon", "Charged $50.25 at Amazon");
  approx(lastTx().amount, 50.25 * RATES.USD);
  ok(lastTx().raw.indexOf("[Orig:") > -1, "raw text should contain [Orig:]");
});
test("Extract amount containing invisible text-direction Unicode marks", function () {
  setupEnv();
  send("SMS", "\u200Fעסקה בסך\u202A 99.90 ₪");
  approx(lastTx().amount, 99.9);
});
test("Reject payload with no valid amount or currency", function () {
  setupEnv();
  eq(send("Google Wallet", "Just a random text message without money"), "Ignored: No Amount");
});
test("Rule A: same amount within 60s is a Rapid Duplicate", function () {
  setupEnv({ categories: [["wolt", "Restaurants"]] });
  eq(send("Wolt", "Payment ₪60"), "Success");
  eq(send("Wolt", "Payment to Wolt ₪60"), "Ignored: Rapid Duplicate");
  eq(txRows().length, 1, "rows written");
});
test("Rule B: identical text + amount within 12h is a Ghost Replay", function () {
  setupEnv({ transactions: [[hoursAgo(5), "Wolt", 60, "Restaurants", "Payment to Wolt ₪60"]] });
  eq(send("Wolt", "Payment to Wolt ₪60"), "Ignored: Ghost Replay");
});
test("Cache hit categorizes without calling Gemini", function () {
  setupEnv({ categories: [["Wolt", "Restaurants"]] });
  send("Wolt", "Payment ₪60");
  eq(lastTx().category, "Restaurants");
  eq(env.geminiCalls.length, 0, "Gemini calls");
});
test("Partial word does not match in cache, calls Gemini and caches full merchant", function () {
  setupEnv({ categories: [["קפה", "Restaurants"]], geminiReply: "Restaurants" });
  send("SMS", "עסקה ב-רד קפה בייקרי בע''מ בסך 50 ₪");
  eq(lastTx().merchant, "רד קפה בייקרי בע''מ");
  eq(lastTx().category, "Restaurants");
  eq(env.geminiCalls.length, 1, "Gemini should be called for full name");
  ok(cachedMerchants().indexOf("רד קפה בייקרי בע''מ") > -1, "full merchant should be cached");
});
test("Cache hit matches nearly identical merchant names (quotes, hyphens, בעמ/בע''מ)", function () {
  setupEnv({ categories: [["רד קפה בייקרי בע\"מ", "Restaurants"]] });
  send("SMS", "עסקה ב-רד קפה בייקרי בע''מ בסך 50 ₪");
  eq(lastTx().category, "Restaurants");
  eq(env.geminiCalls.length, 0, "Gemini should NOT be called — matched nearly identical cached name");
});
test("Cache hit matches drugstore branch prefix and handles abbreviation dot", function () {
  setupEnv({ categories: [["י. דראגסטורס", "Health"]] });
  send("SMS", "עסקה ב-י דראגסטורס - פרישמ בסך 75.90 ₪");
  eq(lastTx().category, "Health");
  eq(env.geminiCalls.length, 0, "Gemini should NOT be called — matched chain prefix with dot");
});
test("Cache hit handles terminal truncation (פרישמ vs פרישמן) and Unicode RLM", function () {
  setupEnv({ categories: [["י דראגסטורס - פרישמן", "Health"]] });
  send("SMS", "עסקה ב-\u200Fי דראגסטורס - פרישמ בסך 50 ₪");
  eq(lastTx().category, "Health");
  eq(env.geminiCalls.length, 0, "Gemini should NOT be called — matched truncated name despite RLM");
});
test("Unknown merchant is categorized by Gemini and cached", function () {
  setupEnv({ geminiReply: "Groceries" });
  send("Shufersal Deal", "Payment ₪80");
  eq(lastTx().category, "Groceries");
  ok(cachedMerchants().indexOf("Shufersal Deal") > -1, "merchant should be cached");
});

// ---------------------------------------------------------------------
section("4. Bug #4 — merchant regexes overriding each other");

test("#4a Cal SMS with trailing date keeps the merchant", function () {
  setupEnv();
  send("SMS", "עסקה חדשה ב-KSP בסך 499 ש\"ח בתאריך 01/10");
  eq(lastTx().merchant, "KSP");
});
test("#4b Cal SMS with trailing card number keeps the merchant", function () {
  setupEnv();
  send("SMS", "עסקה ב-שופרסל בסך 120.50 ₪ בכרטיס 1234");
  eq(lastTx().merchant, "שופרסל");
});
test("#4c (new) 'בסך X ₪ ב-Merchant' has no leading hyphen", function () {
  setupEnv();
  send("SMS", "עסקה בסך 150.00 ₪ ב-שופרסל");
  eq(lastTx().merchant, "שופרסל");
});

// ---------------------------------------------------------------------
section("5. Bug #5 — decimal / thousands separators, GBP");

test("#5a 'Total 1.234,56 EUR' → 1234.56 EUR converted", function () {
  setupEnv();
  send("Booking.com", "Total 1.234,56 EUR");
  approx(lastTx().amount, 1234.56 * RATES.EUR);
});
test("#5b Comma decimal '250,00 Kč' → 250 CZK (not 25000)", function () {
  setupEnv();
  send("Foreign Cafe", "Platba 250,00 Kč");
  approx(lastTx().amount, 250 * RATES.CZK);
});
test("#5c GBP '£20.00' is detected and converted", function () {
  setupEnv();
  eq(send("Tesco", "Charged £20.00 at Tesco"), "Success");
  approx(lastTx().amount, 20 * RATES.GBP);
});
test("#5d (regression) Israeli '1,234.56 ₪' → 1234.56", function () {
  setupEnv();
  send("SMS", "חוייב בסך 1,234.56 ₪");
  approx(lastTx().amount, 1234.56);
});
test("#5e (regression) Thousands-only '1,234 ₪' → 1234", function () {
  setupEnv();
  send("IKEA", "Payment 1,234 ₪");
  approx(lastTx().amount, 1234);
});
test("#5f Cal foreign SMS '166.00 EU.' extracts INDIA CLUB, detects EUR, and does not false-match Euronet/bleu", function () {
  var sms = "היי, בכרטיס ויזה  שמסתיים ב 1234 קיבלנו בתאריך 08/12 בקשה לעסקה בחו\"ל בINDIA CLUB בסך 166.00 EU.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=2018&ts=cal&tm=sms&tc=app330\nתמיד לשירותך,\nכאל";
  setupEnv();
  eq(send("Cal", sms), "Success");
  eq(lastTx().merchant, "INDIA CLUB");
  approx(lastTx().amount, 166 * RATES.EUR);
  ok(lastTx().raw.indexOf("[Orig: 166.00 EU]") > -1, "expected [Orig: 166.00 EU] in: " + lastTx().raw);

  eq(extractAmount("Euronet 50 ₪").currency, "ILS");
  eq(extractAmount("Charged 50 ILS at bleu").currency, "ILS");
});

// ---------------------------------------------------------------------
section("6/7. Bugs #6 & #7 — NaN amounts and failed conversions");

test("#6 Exchange API without an ILS rate must not save NaN", function () {
  setupEnv({ rateMissing: true });
  send("Amazon", "Charged $10 at Amazon");
  ok(lastTx() !== null, "row should still be saved");
  approx(lastTx().amount, 10, "amount");
});
test("#7 Failed conversion is tagged [UNCONVERTED], not [Orig:]", function () {
  setupEnv({ rateFail: true });
  send("Amazon", "Charged $10 at Amazon");
  ok(lastTx().raw.indexOf("[Orig:") === -1, "must not claim it was converted: " + lastTx().raw);
  ok(lastTx().raw.indexOf("[UNCONVERTED") > -1, "should be tagged [UNCONVERTED]: " + lastTx().raw);
});
test("#7b fixUnconvertedForeignTransactions repairs [UNCONVERTED] rows", function () {
  setupEnv({ transactions: [[hoursAgo(30), "Amazon", 10, "Shopping", "Charged $10 at Amazon [UNCONVERTED: $10]"]] });
  fixUnconvertedForeignTransactions();
  var row = lastTx();
  approx(row.amount, 10 * RATES.USD);
  ok(row.raw.indexOf("[Orig: 10 USD]") > -1, "should be tagged [Orig:]: " + row.raw);
  ok(row.raw.indexOf("[UNCONVERTED") === -1, "UNCONVERTED tag should be removed: " + row.raw);
});
test("#7c fixUnconvertedForeignTransactions converts unconverted '166.00 EU.' Cal SMS rows via EUR", function () {
  var sms = "היי, בכרטיס ויזה  שמסתיים ב 1234 קיבלנו בתאריך 08/12 בקשה לעסקה בחו\"ל בINDIA CLUB בסך 166.00 EU.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=2018&ts=cal&tm=sms&tc=app330\nתמיד לשירותך,\nכאל";
  setupEnv({ transactions: [[hoursAgo(48), "INDIA CLUB", 166, "Vacation", sms]] });
  fixUnconvertedForeignTransactions();
  var row = lastTx();
  approx(row.amount, 166 * RATES.EUR);
  ok(row.raw.indexOf("[Orig: 166 EUR]") > -1, "should be tagged [Orig: 166 EUR]: " + row.raw);
});

// ---------------------------------------------------------------------
section("8. Bug #8 — ad keywords matched as substrings / case-sensitive");

test("#8a 'Costco Wholesale' is not rejected as an ad", function () {
  setupEnv();
  eq(send("Costco", "Costco Wholesale ₪300"), "Success");
});
test("#8b Upper-case 'SALE' is rejected as an ad", function () {
  setupEnv();
  eq(send("SuperStore", "BIG SALE today only ₪99"), "Ignored: Ad");
});
test("#8c fixAdTransactions keeps the Costco Wholesale row", function () {
  setupEnv({
    transactions: [
      [hoursAgo(48), "Costco", 300, "Groceries", "Costco Wholesale ₪300"],
      [hoursAgo(24), "SMS", 99, "Uncategorized", "BIG SALE today only ₪99"]
    ]
  });
  fixAdTransactions();
  eq(txRows().map(function (r) { return r[1]; }), ["Costco"], "remaining merchants");
});
test("#8d fixAdTransactions removes SAUTER promotional row even if merchant is not 'SMS'", function () {
  setupEnv({
    transactions: [
      [hoursAgo(48), "Shufersal", 250, "Groceries", "בכרטיסך אושרה עסקה בסך 250 ש\"ח בשופרסל"],
      [hoursAgo(2), "SAUTER", 599, "Home Improvement", "דאגנו לכם למכונת ברד וגלידה 3 ב-1 של SAUTER ב-₪599 בלבד במקום ₪1,490 ועוד מוצרים מטורפים במחירי מועדון שווים. כנסו להציץ >>"]
    ]
  });
  fixAdTransactions();
  eq(txRows().map(function (r) { return r[1]; }), ["Shufersal"], "remaining merchants");
});
test("#8e fixAdTransactions removes FlyCard 10,000 ILS promo row containing 'בכרטיסי'", function () {
  setupEnv({
    transactions: [
      [hoursAgo(48), "Shufersal", 250, "Groceries", "בכרטיסך אושרה עסקה בסך 250 ש\"ח בשופרסל"],
      [hoursAgo(2), "Amex", 10000, "Uncategorized", "רק בכרטיסי אמריקן אקספרס. כפוף לרכישות בסך 10,000 ₪. להסרה מרשימת התפוצה ב SMS יש לשלוח הסר"]
    ]
  });
  fixAdTransactions();
  eq(txRows().map(function (r) { return r[1]; }), ["Shufersal"], "remaining merchants");
});
test("#8f fixAdTransactions removes existing monthly billing summary rows while keeping real transactions", function () {
  var monthlySms = "היי, הסכום החודשי לחיוב ב- 02/12, בכרטיס שלך המסתיים ב- 1234, הוא  4321.50 ש\"ח.\n" +
    "פירוט החיובים ופרטים נוספים ממתינים לך באתר או באפליקציה:  https://isracard.onelink.me/bajD/example1/?link=TransactionsDetails\n" +
    "שמחים לעזור,  ישראכרט";
  setupEnv({
    transactions: [
      [hoursAgo(48), "Shufersal", 250, "Groceries", "בכרטיסך אושרה עסקה בסך 250 ש\"ח בשופרסל"],
      [hoursAgo(2), "Isracard", 4321.50, "Uncategorized", monthlySms]
    ]
  });
  fixAdTransactions();
  eq(txRows().map(function (r) { return r[1]; }), ["Shufersal"], "remaining merchants");
});

// ---------------------------------------------------------------------
section("9. Bug #9 — merchant cache poisoning");

test("#9a Unparsed SMS ('SMS' merchant) is not sent to Gemini or cached", function () {
  setupEnv({ geminiReply: "Groceries" });
  send("SMS", "חויבת 50 ₪ בכרטיסך");
  eq(env.geminiCalls.length, 0, "Gemini calls");
  ok(cachedMerchants().indexOf("SMS") === -1, "'SMS' must not be cached");
  eq(lastTx().category, "Uncategorized");
});
test("#9b Phone-number sender is not cached as a merchant", function () {
  setupEnv({ geminiReply: "Groceries" });
  send("+972-52-1234567", "חויבת 50 ₪");
  ok(cachedMerchants().indexOf("+972-52-1234567") === -1, "phone number must not be cached");
});
test("#9c Unparsed card-issuer sender ('Cal') is not sent to Gemini or cached", function () {
  setupEnv({ geminiReply: "Bills" });
  send("Cal", "חויבת 50 ₪ בכרטיס 1234");
  eq(env.geminiCalls.length, 0, "Gemini calls");
  ok(cachedMerchants().indexOf("Cal") === -1, "'Cal' must not be cached");
  eq(lastTx().category, "Uncategorized");
});
test("#9d Card mask string ('כרטיס Mastercard ... ••1234') is treated as generic and never cached", function () {
  ok(isGenericMerchant("כרטיס Mastercard Corporate Gold ••1234"), "card mask should be generic");
  ok(isGenericMerchant("••1234"), "bullet-masked digits should be generic");
  setupEnv({ geminiReply: "Bills" });
  send("SMS", "עסקה בסך 15.00 ₪ בכרטיס Mastercard Corporate Gold ••1234");
  eq(env.geminiCalls.length, 0, "Gemini calls");
  eq(cachedMerchants().length, 0, "card mask must not be cached");
  eq(lastTx().category, "Uncategorized");
});
test("#9e Generic sender ('Cal') skips Categories cache lookup during doGet even if poisoned", function () {
  setupEnv({ categories: [["Cal", "Cash Withdraw"]], geminiReply: "Bills" });
  send("Cal", "חויבת 50 ₪ בכרטיס 1234");
  eq(env.geminiCalls.length, 0, "Gemini calls");
  eq(lastTx().merchant, "Cal");
  eq(lastTx().category, "Uncategorized");
});

// ---------------------------------------------------------------------
section("10. Bug #10 — unvalidated Gemini output");

test("#10a Off-list answer 'Food' → Uncategorized", function () {
  setupEnv({ geminiReply: "Food" });
  eq(getGeminiCategory("Some Place"), "Uncategorized");
});
test("#10b Trailing punctuation 'Restaurants.' → Restaurants", function () {
  setupEnv({ geminiReply: "Restaurants." });
  eq(getGeminiCategory("Some Place"), "Restaurants");
});
test("#10c JSON + wrong case '{\"category\": \"groceries\"}' → Groceries", function () {
  setupEnv({ geminiReply: "{\"category\": \"groceries\"}" });
  eq(getGeminiCategory("Some Place"), "Groceries");
});
test("#10d doGet does not cache an off-list AI answer", function () {
  setupEnv({ geminiReply: "Food" });
  send("Mystery Place", "Payment ₪40");
  eq(lastTx().category, "Uncategorized");
  eq(cachedMerchants().length, 0, "cache rows");
});
test("#10e getGeminiCategory runs on Free-Tier gemini-3.8-flash without paid google_search tool and covers transliteration (KOKPIT 67)", function () {
  setupEnv({ geminiReply: "Restaurants" });
  eq(getGeminiCategory("KOKPIT 67"), "Restaurants");
  eq(env.geminiCalls.length, 1, "Gemini calls");
  ok(env.geminiCalls[0].url.indexOf("gemini-3.8-flash:") > -1, "should target gemini-3.8-flash");
  var body = JSON.parse(env.geminiCalls[0].payload);
  eq(body.tools, undefined, "google_search tool should be omitted on Free Tier");
  var prompt = body.contents[0].parts[0].text;
  ok(prompt.indexOf("KOKPIT 67") > -1 && prompt.indexOf("קוקפיט 67") > -1, "prompt should include transliteration example");
});
test("#10f normalizeCategory handles singular 'Restaurant', citations 'Restaurants [1]', and multi-line search answers", function () {
  eq(normalizeCategory("Restaurant"), "Restaurants");
  eq(normalizeCategory("Restaurants [1]"), "Restaurants");
  eq(normalizeCategory("KOKPIT 67 is a cocktail bar in Givatayim [1].\nRestaurants"), "Restaurants");
});
test("#10g getGeminiCategory classifies HOLIDAYS LINES as Vacation and prompt includes Vacation travel rules", function () {
  setupEnv({ geminiReply: "Vacation" });
  eq(getGeminiCategory("HOLIDAYS LINES"), "Vacation");
  eq(env.geminiCalls.length, 1, "Gemini calls");
  var body = JSON.parse(env.geminiCalls[0].payload);
  var prompt = body.contents[0].parts[0].text;
  ok(prompt.indexOf("Vacation") > -1, "prompt should include Vacation rule");
  ok(prompt.indexOf("Holidays Lines") > -1, "prompt should include Holidays Lines example");
});

// ---------------------------------------------------------------------
section("11/12. Bugs #11 & #12 — Telegram report");

test("#11 Category names are HTML-escaped for Telegram", function () {
  setupEnv({ dashboard: [["", "", "", "", "Category", "Budget", "Spent"], ["", "", "", "", "Food & Drinks", 1000, 200]] });
  checkAndNotify();
  ok(env.telegram.length > 0, "a message should be sent");
  var text = env.telegram[0].payload.text;
  ok(text.indexOf("Food &amp; Drinks") > -1, "expected escaped '&amp;' in: " + text);
});
test("#12 checkAndNotify does not crash on an empty Dashboard", function () {
  setupEnv();
  checkAndNotify();
  ok(env.telegram.length > 0, "report should still be sent");
});
test("#12b checkAndNotify sends to all configured TELEGRAM_CHAT_IDS", function () {
  setupEnv({ scriptProperties: { TELEGRAM_CHAT_IDS: "111, 222 , 333" } });
  checkAndNotify();
  eq(env.telegram.map(function (m) { return m.payload.chat_id; }), ["111", "222", "333"], "chat IDs");
});
test("#12c Missing Script Properties fail safely without network calls", function () {
  setupEnv({ scriptProperties: { TELEGRAM_BOT_TOKEN: "" } });
  checkAndNotify();
  eq(env.telegram.length, 0, "no telegram calls without token");

  setupEnv({ scriptProperties: { TELEGRAM_CHAT_IDS: "" } });
  checkAndNotify();
  eq(env.telegram.length, 0, "no telegram calls without chat IDs");

  setupEnv({ scriptProperties: { GEMINI_API_KEY: "" } });
  eq(getGeminiCategory("Some Place"), "Uncategorized");
  eq(env.geminiCalls.length, 0, "no Gemini calls without API key");
});
test("#12d checkAndNotify shows Uncategorized and ACTION REQUIRED from Transactions even when Dashboard omits it", function () {
  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Groceries", 1000, 200]
    ],
    transactions: [
      [new Date(Date.now() - 60 * 1000), "Mystery Shop", 120, "Uncategorized", "..."],
      [new Date(Date.now() - 120 * 1000), "Blank Cat Shop", 30, "", "..."],
      [new Date(new Date().getFullYear() - 1, 0, 15), "Old Shop", 999, "Uncategorized", "..."]
    ]
  });
  checkAndNotify();
  var text = env.telegram[0].payload.text;
  ok(text.indexOf("⚠️ <b>ACTION REQUIRED: Uncategorized Items!</b>") > -1, "banner missing: " + text);
  ok(text.indexOf("⚠️ Uncategorized: 150 (2 items) (+150)") > -1, "Uncategorized line missing: " + text);
  ok(text.indexOf("Total Spent: 350") > -1, "expected Total Spent 350 in: " + text);
});
test("#12e checkAndNotify does not duplicate Uncategorized when Dashboard already has it, and uses warning emoji", function () {
  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Uncategorized", 0, 80]
    ],
    transactions: [
      [new Date(Date.now() - 60 * 1000), "Mystery Shop", 80, "Uncategorized", "..."]
    ]
  });
  checkAndNotify();
  var text = env.telegram[0].payload.text;
  ok(text.indexOf("⚠️ <b>ACTION REQUIRED: Uncategorized Items!</b>") > -1, "banner missing: " + text);
  ok(text.indexOf("⚠️ Uncategorized: 80 (1 item) (+80)") > -1, "warning line missing: " + text);
  ok(text.indexOf("🟢 Uncategorized") === -1, "should not show green circle for Uncategorized: " + text);
  eq(text.split("Uncategorized:").length, 2, "Uncategorized should appear exactly once");
  ok(text.indexOf("Total Spent: 80") > -1, "expected Total Spent 80 (not double-counted) in: " + text);
});
test("#12f checkAndNotify omits Uncategorized when there are no uncategorized transactions", function () {
  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Groceries", 1000, 200]
    ],
    transactions: [
      [new Date(Date.now() - 60 * 1000), "Shufersal", 200, "Groceries", "..."]
    ]
  });
  checkAndNotify();
  var text = env.telegram[0].payload.text;
  ok(text.indexOf("Uncategorized") === -1, "should not mention Uncategorized: " + text);
  ok(text.indexOf("ACTION REQUIRED") === -1, "should not show ACTION REQUIRED: " + text);
});
test("#12g checkAndNotify shows Dashboard categories with 0 budget and 0 spent (e.g. Vacation)", function () {
  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Vacation", 0, 0]
    ]
  });
  checkAndNotify();
  var text = env.telegram[0].payload.text;
  ok(text.indexOf("🟢 Vacation: 0 / 0") > -1, "expected Vacation 0/0 row in: " + text);
});
test("#12h checkAndNotify includes current-month Vacation and Cash Withdraw from Transactions even when missing from Dashboard", function () {
  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Groceries", 1000, 200]
    ],
    transactions: [
      [new Date(Date.now() - 60 * 1000), "HOLIDAYS LINES", 148.14, "Vacation", "..."],
      [new Date(Date.now() - 120 * 1000), "Cal", 600, "Cash Withdraw", "..."]
    ]
  });
  checkAndNotify();
  var text = env.telegram[0].payload.text;
  ok(text.indexOf("🟢 Vacation: 148 / 0 (+148)") > -1, "expected Vacation line in: " + text);
  ok(text.indexOf("🟢 Cash Withdraw: 600 / 0 (+600)") > -1, "expected Cash Withdraw line in: " + text);
  ok(text.indexOf("Total Spent: 948") > -1, "expected Total Spent 948 in: " + text);
});
test("#12i checkAndNotify shows current 30-Day Avg and signed delta vs yesterday", function () {
  var now = new Date();
  var day30Ago = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 30, 12, 0, 0);
  var dayToday = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12, 0, 0);

  setupEnv({
    transactions: [
      [day30Ago, "Old Shop", 600, "Groceries", "..."],
      [dayToday, "New Shop", 900, "Groceries", "..."]
    ]
  });
  checkAndNotify();
  var textUp = env.telegram[0].payload.text;
  ok(textUp.indexOf("📈 30-Day Avg: 30 (+10)") > -1, "expected '📈 30-Day Avg: 30 (+10)' in: " + textUp);

  setupEnv({
    transactions: [
      [day30Ago, "Old Shop", 600, "Groceries", "..."]
    ]
  });
  checkAndNotify();
  var textDown = env.telegram[0].payload.text;
  ok(textDown.indexOf("📈 30-Day Avg: 0 (-20)") > -1, "expected '📈 30-Day Avg: 0 (-20)' in: " + textDown);
});
test("#12j checkAndNotify handles zero/fractional-zero 30-Day Avg diff cleanly without -0", function () {
  var now = new Date();
  var day30Ago = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 30, 12, 0, 0);
  var day5Ago = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 5, 12, 0, 0);

  setupEnv({
    transactions: [
      [day30Ago, "Coffee", 6, "Restaurants", "..."],
      [day5Ago, "Supermarket", 300, "Groceries", "..."]
    ]
  });
  checkAndNotify();
  var textSmallDiff = env.telegram[0].payload.text;
  ok(textSmallDiff.indexOf("📈 30-Day Avg: 10 (0)") > -1, "expected '📈 30-Day Avg: 10 (0)' in: " + textSmallDiff);

  setupEnv();
  checkAndNotify();
  var textEmpty = env.telegram[0].payload.text;
  ok(textEmpty.indexOf("📈 30-Day Avg: 0 (0)") > -1, "expected '📈 30-Day Avg: 0 (0)' in: " + textEmpty);
});
test("#12k checkAndNotify carries over previous-month post-report transactions into new month totals across Dec 1 and Dec 2", function () {
  var nov30Early = new Date(2026, 10, 30, 14, 0, 0);
  var nov30Report = new Date(2026, 10, 30, 20, 30, 0);
  var nov30Late = new Date(2026, 10, 30, 22, 15, 0);
  var dec1Spend = new Date(2026, 11, 1, 13, 0, 0);
  var dec1Report = new Date(2026, 11, 1, 20, 30, 0);
  var dec1Rerun = new Date(2026, 11, 1, 21, 45, 0);
  var dec2Spend = new Date(2026, 11, 2, 12, 0, 0);
  var dec2Report = new Date(2026, 11, 2, 20, 30, 0);

  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Restaurants", 1000, 300]
    ],
    transactions: [
      [nov30Early, "Cafe A", 300, "Restaurants", "..."]
    ]
  });

  // 1. Final report of November on Nov 30 at 20:30
  checkAndNotify(nov30Report);

  // 2. Late Nov 30 purchase (110) after final report + Dec 1 purchases (578); Dashboard Col G only sums calendar Dec (578)
  env.ss.sheets.Transactions.rows.push([nov30Late, "Late Burger", 110, "Restaurants", "..."]);
  env.ss.sheets.Transactions.rows.push([dec1Spend, "Lunch Place", 578, "Restaurants", "..."]);
  env.ss.sheets.Dashboard.rows[1][6] = 578;

  env.telegram = [];
  checkAndNotify(dec1Report);
  var textDec1 = env.telegram[0].payload.text;
  ok(textDec1.indexOf("🟢 Restaurants: 688 / 1000 (+688)") > -1, "Dec 1 should include 110 carryover in total & delta: " + textDec1);
  ok(textDec1.indexOf("Total Spent: 688") > -1, "Total Spent should be 688 on Dec 1: " + textDec1);

  // 3. Re-running later on Dec 1 preserves the same totals and (+688) daily delta
  env.telegram = [];
  checkAndNotify(dec1Rerun);
  var textDec1Rerun = env.telegram[0].payload.text;
  ok(textDec1Rerun.indexOf("🟢 Restaurants: 688 / 1000 (+688)") > -1, "Dec 1 re-run should keep 688 (+688): " + textDec1Rerun);

  // 4. Dec 2: carryover (110) remains part of December's cumulative spend while delta is only +50
  env.ss.sheets.Transactions.rows.push([dec2Spend, "Dinner Place", 50, "Restaurants", "..."]);
  env.ss.sheets.Dashboard.rows[1][6] = 628; // 578 + 50 calendar Dec
  env.telegram = [];
  checkAndNotify(dec2Report);
  var textDec2 = env.telegram[0].payload.text;
  ok(textDec2.indexOf("🟢 Restaurants: 738 / 1000 (+50)") > -1, "Dec 2 should keep 110 carryover in total (738) with +50 delta: " + textDec2);
  ok(textDec2.indexOf("Total Spent: 738") > -1, "Total Spent should be 738 on Dec 2: " + textDec2);
});
test("#12l checkAndNotify falls back to 24h carryover on 1st-of-month without prior state and resets cleanly on Jan 1", function () {
  var nov30Late = new Date(2026, 10, 30, 22, 15, 0);
  var dec1Spend = new Date(2026, 11, 1, 13, 0, 0);
  var dec1Report = new Date(2026, 11, 1, 20, 30, 0);
  var dec31Report = new Date(2026, 11, 31, 20, 30, 0);
  var jan1Report = new Date(2027, 0, 1, 20, 30, 0);

  setupEnv({
    dashboard: [
      ["", "", "", "", "Category", "Budget", "Spent"],
      ["", "", "", "", "Restaurants", 1000, 578]
    ],
    transactions: [
      [nov30Late, "Late Burger", 110, "Restaurants", "..."],
      [dec1Spend, "Lunch Place", 578, "Restaurants", "..."]
    ]
  });

  // First run after deploy on Dec 1 (no REPORT_LAST_TIME stored yet)
  checkAndNotify(dec1Report);
  var textDec1 = env.telegram[0].payload.text;
  ok(textDec1.indexOf("🟢 Restaurants: 688 / 1000 (+688)") > -1, "1st-of-month fallback should include 110 within 24h: " + textDec1);

  // Month rollover to Jan 1 resets cleanly and does not leak Nov 30
  env.telegram = [];
  checkAndNotify(dec31Report);
  env.ss.sheets.Dashboard.rows[1][6] = 0;
  env.telegram = [];
  checkAndNotify(jan1Report);
  var textJan1 = env.telegram[0].payload.text;
  ok(textJan1.indexOf("🟢 Restaurants: 0 / 1000") > -1, "Jan 1 should reset cleanly without Nov carryover: " + textJan1);
  ok(textJan1.indexOf("Total Spent: 0") > -1, "Jan 1 Total Spent should be 0: " + textJan1);
});

// ---------------------------------------------------------------------
section("13. Bug #13 — lock handling");

test("#13a Lock timeout → nothing written, error returned", function () {
  setupEnv({ lockBusy: true, categories: [["wolt", "Restaurants"]] });
  var res = send("Wolt", "Payment ₪60");
  eq(txRows().length, 0, "rows written without the lock");
  ok(/^Error/.test(res), "response should be an error, got: " + res);
});
test("#13b Gemini is not called while holding the lock", function () {
  setupEnv({ geminiReply: "Groceries" });
  send("Brand New Store", "Payment ₪70");
  eq(env.geminiCalls.length, 1, "Gemini calls");
  eq(env.geminiCalls[0].lockHeld, false, "lock held during Gemini call");
});
test("#13c Lock is released even if the sheet write throws", function () {
  setupEnv({ categories: [["wolt", "Restaurants"]] });
  env.ss.sheets.Transactions.appendError = new Error("Service Spreadsheets failed");
  try { send("Wolt", "Payment ₪60"); } catch (e) { /* expected */ }
  eq(env.lockHeld, false, "lock still held");
});

// ---------------------------------------------------------------------
section("18. Bug #18 — fixZeroAmounts");

test("#18 fixZeroAmounts picks the real amount (not card digits) as a number", function () {
  setupEnv({ transactions: [[hoursAgo(24), "SMS", 0, "Uncategorized", "בכרטיס 1234 חויבת 50 ₪"]] });
  fixZeroAmounts();
  eq(lastTx().amount, 50);
});

// ---------------------------------------------------------------------
section("19. fixMisparsedMerchants");

test("fixMisparsedMerchants repairs misparsed/truncated merchants and updates category", function () {
  setupEnv({
    transactions: [
      [hoursAgo(24), "אי", 60.71, "Uncategorized", "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-24/10 בסך 60.71 ש\"ח באי.אם.פי.אם כצנלסון.\nלמידע נוסף..."],
      [hoursAgo(12), "קיי", 49.00, "Uncategorized", "שלום,\nבכרטיסך 1234 אושרה עסקה ב-25/10 בסך 49.00 ש\"ח בקיי.אס.פי מחשבים רמת.\nלמידע נוסף..."],
      [hoursAgo(6), "Cal", 54.90, "Uncategorized", "היי, ב 14/11 קיבלנו בקשה לעסקת אינטרנט/טלפון בכרטיס ויזה \nהמסתיים ב 1234 בGoogle YouTube\nבסך 54.90 שח."]
    ],
    categories: [["קיי.אס.פי", "Electronics"], ["אי.אם.פי.אם", "Groceries"], ["Google YouTube", "Entertainment"]]
  });
  fixMisparsedMerchants();
  eq(txRows()[0][1], "אי.אם.פי.אם כצנלסון");
  eq(txRows()[0][3], "Groceries");
  eq(txRows()[1][1], "קיי.אס.פי מחשבים רמת");
  eq(txRows()[1][3], "Electronics");
  eq(txRows()[2][1], "Google YouTube");
  eq(txRows()[2][3], "Entertainment");
});
test("fixMisparsedMerchants repairs Isracard 'בסכום' 3DS SMS fallback to actual merchant", function () {
  setupEnv({
    transactions: [
      [hoursAgo(2), "Isracard", 148.14, "Uncategorized", "חשוב מאוד, לתשומת ליבך-\nזיהינו כעת עסקה בסכום 148.14 ILS ב HOLIDAYS LINES בכרטיסך 1234,\n..."]
    ],
    categories: [["HOLIDAYS LINES", "Vacation"]]
  });
  fixMisparsedMerchants();
  eq(txRows()[0][1], "HOLIDAYS LINES");
  eq(txRows()[0][3], "Vacation");
});
test("fixMisparsedMerchants and reprocessCategories repair poisoned Cal Airalo row to AIRALO / Vacation", function () {
  var airaloSms = "היי, בכרטיס ויזה  שמסתיים ב 1234 קיבלנו בתאריך 06/12 בקשה לעסקה בחו\"ל בAIRALO בסך 14.40 $.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=2018&ts=cal&tm=sms&tc=app330\nתמיד לשירותך,\nכאל [Orig: 14.40 $]";
  setupEnv({
    transactions: [
      [hoursAgo(2), "Cal", 53.28, "Cash Withdraw", airaloSms]
    ],
    categories: [["Cal", "Cash Withdraw"]],
    geminiReply: "Uncategorized"
  });
  fixMisparsedMerchants();
  eq(txRows()[0][1], "AIRALO");
  eq(txRows()[0][3], "Uncategorized");
  eq(cachedMerchants().length, 0, "poisoned 'Cal' must be removed from Categories");

  reprocessCategories();
  eq(txRows()[0][3], "Vacation");
  eq(env.ss.sheets.Categories.rows.slice(1), [["AIRALO", "Vacation"]]);
});
test("fixMisparsedMerchants recovers Google Wallet merchants from Debug tab by text + timestamp, cleans poisoned Categories, and resets stale categories", function () {
  var t1 = new Date(Date.now() - 48 * 3600 * 1000);
  var t2 = new Date(Date.now() - 24 * 3600 * 1000);
  var t3 = new Date(Date.now() - 12 * 3600 * 1000);

  setupEnv({
    transactions: [
      [new Date(t1.getTime() + 1000), "כרטיס Mastercard Corporate Gold ••1234", 16.00, "Bills", "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234"],
      [new Date(t2.getTime() + 1000), "כרטיס Mastercard Corporate Gold ••1234", 16.00, "Bills", "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234"],
      [new Date(t3.getTime() + 1000), "כרטיס Mastercard Corporate Gold •• 1234", 14.78, "Bills", "עסקה בסך 14.78 ₪ בכרטיס Mastercard Corporate Gold •• 1234 "]
    ],
    categories: [
      ["כרטיס Mastercard Corporate Gold ••1234", "Bills"],
      ["golda", "Restaurants"]
    ],
    debug: [
      [t1, JSON.stringify({ text: "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234", merchant: "golda" })],
      [t2, JSON.stringify({ text: "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234", merchant: "aroma" })],
      [t3, JSON.stringify({ text: "עסקה בסך 14.78 ₪ בכרטיס Mastercard Corporate Gold •• 1234 ", merchant: "HAVAT NEOMI" })]
    ]
  });

  fixMisparsedMerchants();

  eq(txRows()[0][1], "golda");
  eq(txRows()[0][3], "Restaurants");
  eq(txRows()[1][1], "aroma");
  eq(txRows()[1][3], "Uncategorized");
  eq(txRows()[2][1], "HAVAT NEOMI");
  eq(txRows()[2][3], "Uncategorized");
  eq(cachedMerchants(), ["golda"], "poisoned card-mask entry should be removed from Categories");
});
test("reprocessCategories scans entire sheet beyond last 15 rows and skips generic merchants", function () {
  var rows = [
    [hoursAgo(200), "HAVAT NEOMI", 14.78, "Uncategorized", "..."],
    [hoursAgo(190), "כרטיס Mastercard Corporate Gold ••1234", 15.00, "Uncategorized", "..."]
  ];
  for (var i = 0; i < 18; i++) {
    rows.push([hoursAgo(100 - i), "שופרסל", 50, "Groceries", "..."]);
  }
  setupEnv({ transactions: rows, geminiReply: "Groceries" });

  reprocessCategories();

  eq(txRows()[0][3], "Groceries", "row 0 (>15 rows back) should be categorized");
  eq(txRows()[1][3], "Uncategorized", "generic card-mask row should remain Uncategorized");
  eq(env.geminiCalls.length, 1, "only HAVAT NEOMI should be sent to Gemini");
  ok(cachedMerchants().indexOf("HAVAT NEOMI") > -1, "HAVAT NEOMI should be cached");
  ok(cachedMerchants().indexOf("כרטיס Mastercard Corporate Gold ••1234") === -1, "card mask must not be cached");
});
test("fixMisparsedMerchants and reprocessCategories upgrade existing cash withdrawal rows to 'Cal' / 'Cash Withdraw'", function () {
  var rawAtm = "היי, ב-25/11 בוצעה בכרטיס ויזה המסתיים ב-1234 משיכת מזומן בסך 600 שח.\n" +
    "אפשר לצפות במידע נוסף באפליקצית כאל\nhttps://www.cal-online.co.il/mobile?link=2018\nתמיד לשירותך,\nכאל";

  setupEnv({ transactions: [[hoursAgo(2), "Cal", 600, "Uncategorized", rawAtm]] });
  fixMisparsedMerchants();
  eq(txRows()[0][1], "Cal");
  eq(txRows()[0][3], "Cash Withdraw");
  eq(cachedMerchants().length, 0, "Cal must not be cached");

  setupEnv({ transactions: [[hoursAgo(2), "SMS", 600, "Uncategorized", rawAtm]] });
  reprocessCategories();
  eq(txRows()[0][1], "Cal");
  eq(txRows()[0][3], "Cash Withdraw");
  eq(env.geminiCalls.length, 0, "Gemini must not be called for cash withdrawal");
  eq(cachedMerchants().length, 0, "Cal must not be cached");
});
test("reprocessCategories memoizes failed AI lookups and resolves keyword merchants without calling Gemini", function () {
  setupEnv({
    transactions: [
      [hoursAgo(10), "Unknown Local Vendor", 40, "Uncategorized", "..."],
      [hoursAgo(8), "Unknown Local Vendor", 55, "Uncategorized", "..."],
      [hoursAgo(6), "AIRALO", 53.28, "Uncategorized", "..."],
      [hoursAgo(4), "Unknown Local Vendor", 20, "Uncategorized", "..."],
      [hoursAgo(2), "Unknown Local Vendor", 30, "Uncategorized", "..."]
    ],
    geminiReply: "Uncategorized"
  });
  reprocessCategories();
  eq(env.geminiCalls.length, 1, "failed AI lookup should be queried only once per merchant");
  eq(txRows()[0][3], "Uncategorized");
  eq(txRows()[1][3], "Uncategorized");
  eq(txRows()[2][3], "Vacation", "AIRALO should resolve via keyword fallback with zero extra Gemini calls");
  eq(txRows()[3][3], "Uncategorized");
  eq(txRows()[4][3], "Uncategorized");
  eq(env.ss.sheets.Categories.rows.slice(1), [["AIRALO", "Vacation"]]);
});
test("reprocessRecentCategories scans only newest 50 rows and batches new Categories rows in one pass", function () {
  var rows = [
    [hoursAgo(500), "AIRALO", 50, "Uncategorized", "..."] // Row 0 (older than last 50)
  ];
  for (var i = 0; i < 55; i++) {
    rows.push([hoursAgo(200 - i), "שופרסל", 100, "Groceries", "..."]);
  }
  rows.push([hoursAgo(3), "AIRALO", 53.28, "Uncategorized", "..."]);
  rows.push([hoursAgo(2), "שווארמה הסולטן", 77, "Uncategorized", "..."]);

  setupEnv({ transactions: rows });
  reprocessRecentCategories();
  eq(txRows()[0][3], "Uncategorized", "older row beyond last 50 must remain untouched");
  eq(txRows()[56][3], "Vacation", "recent AIRALO row should update");
  eq(txRows()[57][3], "Restaurants", "recent Shawarma row should update");
  eq(env.ss.sheets.Categories.rows.slice(1).length, 2, "both new merchants should batch-append to Categories");

  reprocessCategories();
  eq(txRows()[0][3], "Vacation", "full scan should categorize older AIRALO row");
  eq(env.ss.sheets.Categories.rows.slice(1).length, 2, "must not duplicate AIRALO in Categories");
});

// ---------------------------------------------------------------------
section("20. syncAndDeduplicateCategories");

test("syncAndDeduplicateCategories removes newer duplicates and syncs missing merchants", function () {
  setupEnv({
    categories: [
      ["שופרסל", "Groceries"],
      ["י. דראגסטורס - פרישמ", "Health"],
      ["וולט", "Restaurants"],
      ["י דראגסטורס - פרישמ", "Restaurants"], // Newer duplicate of row 2 -> should be deleted!
      ["וולט", "Restaurants"]                 // Newer duplicate of row 3 -> should be deleted!
    ],
    transactions: [
      [hoursAgo(24), "אי.אם.פי.אם כצנלסון", 60.71, "Groceries", "..."],
      [hoursAgo(20), "שופרסל", 120.00, "Groceries", "..."],
      [hoursAgo(12), "קיי.אס.פי מחשבים רמת", 49.00, "Electronics", "..."],
      [hoursAgo(5), "אי.אם.פי.אם כצנלסון", 30.00, "Groceries", "..."],
      [hoursAgo(1), "SMS", 0, "Uncategorized", "..."]
    ]
  });

  syncAndDeduplicateCategories();

  var catData = env.ss.sheets.Categories.rows.slice(1);
  eq(catData.length, 5); // 3 original unique + 2 new from transactions (am:pm, ksp)
  eq(catData[0][0], "שופרסל");
  eq(catData[1][0], "י. דראגסטורס - פרישמ");
  eq(catData[1][1], "Health"); // Preserved older Health category!
  eq(catData[2][0], "וולט");
  eq(catData[3][0], "אי.אם.פי.אם כצנלסון");
  eq(catData[3][1], "Groceries");
  eq(catData[4][0], "קיי.אס.פי מחשבים רמת");
  eq(catData[4][1], "Electronics");
});

// ---------------------------------------------------------------------
section("21. Keyword fallback, grounded parsing & Categories row upgrade");

test("Isracard 'שווארמה הסולטן' SMS parses cleanly, classifies as Restaurants, and caches in Categories", function () {
  var sms = "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-26/11 בסך 77.00 ש\"ח בשווארמה הסולטן.\n" +
    "למידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example1.\nלשירותך, ישראכרט";
  setupEnv({ geminiReply: "Restaurants" });
  eq(send("Isracard", sms), "Success");
  eq(lastTx().merchant, "שווארמה הסולטן");
  eq(lastTx().amount, 77);
  eq(lastTx().category, "Restaurants");
  var cats = env.ss.sheets.Categories.rows.slice(1);
  eq(cats.length, 1);
  eq(cats[0][0], "שווארמה הסולטן");
  eq(cats[0][1], "Restaurants");
});
test("Keyword fallback classifies 'שווארמה הסולטן' as Restaurants and caches when Gemini fails or returns Uncategorized", function () {
  var sms = "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-26/11 בסך 77.00 ש\"ח בשווארמה הסולטן.\n" +
    "למידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example1.\nלשירותך, ישראכרט";
  setupEnv({ geminiReply: "Uncategorized" });
  eq(send("Isracard", sms), "Success");
  eq(lastTx().merchant, "שווארמה הסולטן");
  eq(lastTx().category, "Restaurants");
  var cats = env.ss.sheets.Categories.rows.slice(1);
  eq(cats, [["שווארמה הסולטן", "Restaurants"]]);

  setupEnv({
    transactions: [[hoursAgo(2), "שווארמה הסולטן", 77, "Uncategorized", sms]],
    scriptProperties: { GEMINI_API_KEY: "" }
  });
  reprocessCategories();
  eq(txRows()[0][3], "Restaurants");
  eq(env.ss.sheets.Categories.rows.slice(1), [["שווארמה הסולטן", "Restaurants"]]);
});
test("Existing blank or Uncategorized row in Categories does not block categorization and is upgraded in-place", function () {
  var sms = "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-26/11 בסך 77.00 ש\"ח בשווארמה הסולטן.\nלשירותך, ישראכרט";
  setupEnv({
    categories: [["שווארמה הסולטן", "Uncategorized"], ["פלאפל בר", ""]],
    transactions: [[hoursAgo(2), "פלאפל בר", 35, "Uncategorized", "..."]],
    geminiReply: "Uncategorized"
  });
  eq(send("Isracard", sms), "Success");
  eq(lastTx().category, "Restaurants");

  reprocessCategories();
  eq(txRows()[0][3], "Restaurants");
  var cats = env.ss.sheets.Categories.rows.slice(1);
  eq(cats.length, 2, "must update existing rows in-place without duplicates");
  eq(cats[0], ["שווארמה הסולטן", "Restaurants"]);
  eq(cats[1], ["פלאפל בר", "Restaurants"]);
});
test("syncAndDeduplicateCategories upgrades blank/Uncategorized cache entries from Transactions or keyword fallback", function () {
  setupEnv({
    categories: [["שווארמה הסולטן", ""], ["חנות אקראית", "Uncategorized"]],
    transactions: [
      [hoursAgo(2), "חנות אקראית", 50, "Clothing", "..."],
      [hoursAgo(1), "שווארמה הסולטן", 77, "Uncategorized", "..."]
    ],
    geminiReply: "Uncategorized"
  });
  syncAndDeduplicateCategories();
  var cats = env.ss.sheets.Categories.rows.slice(1);
  eq(cats.length, 2);
  eq(cats[0], ["שווארמה הסולטן", "Restaurants"]);
  eq(cats[1], ["חנות אקראית", "Clothing"]);
});
test("normalizeCategory handles markdown bullets and single-line grounded conclusions without accepting Food", function () {
  eq(normalizeCategory("- **Restaurants**"), "Restaurants");
  eq(normalizeCategory("שווארמה הסולטן is a shawarma restaurant -> Restaurants [1]."), "Restaurants");
  eq(normalizeCategory("שווארמה הסולטן: Restaurants"), "Restaurants");
  eq(normalizeCategory("Food"), "Uncategorized");
});
test("getGeminiCategory trims quoted API key and falls back from gemini-3.8-flash to gemini-3.5-flash-lite on 503", function () {
  setupEnv({
    geminiReply: "Restaurants",
    geminiStatuses: [503, 200],
    scriptProperties: { GEMINI_API_KEY: '  "MY_TEST_KEY"  ' }
  });
  eq(getGeminiCategory("Unknown Cafe"), "Restaurants");
  eq(env.geminiCalls.length, 2);
  ok(env.geminiCalls[0].url.indexOf("key=MY_TEST_KEY") > -1, "API key should be trimmed and unquoted");
  var body0 = JSON.parse(env.geminiCalls[0].payload);
  var body1 = JSON.parse(env.geminiCalls[1].payload);
  ok(env.geminiCalls[0].url.indexOf("gemini-3.8-flash:") > -1 && body0.tools === undefined && body0.generationConfig === undefined);
  ok(env.geminiCalls[1].url.indexOf("gemini-3.5-flash-lite:") > -1 && body1.tools === undefined && body1.generationConfig === undefined);
});
test("Isracard 'קטצוץ' SMS parses cleanly, prompt covers Beauty/Barbershop, and fallback caches Beauty", function () {
  var sms = "שלום,\nבכרטיסך המסתיים ב- 1234, אושרה עסקה ב-29/11 בסך 80.00 ש\"ח בקטצוץ.\n" +
    "למידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example1.\nלשירותך,  ישראכרט";
  setupEnv({ geminiReply: "Barbershop" });
  eq(send("Isracard", sms), "Success");
  eq(lastTx().merchant, "קטצוץ");
  eq(lastTx().amount, 80);
  eq(lastTx().category, "Beauty");
  eq(env.ss.sheets.Categories.rows.slice(1), [["קטצוץ", "Beauty"]]);
  var prompt = JSON.parse(env.geminiCalls[0].payload).contents[0].parts[0].text;
  ok(prompt.indexOf("Beauty") > -1 && prompt.indexOf("Barbershop") > -1 && prompt.indexOf("מספרה") > -1, "prompt should include Beauty and barbershop rules");

  setupEnv({ geminiReply: "Uncategorized" });
  eq(send("Isracard", sms), "Success");
  eq(lastTx().merchant, "קטצוץ");
  eq(lastTx().category, "Beauty");
  eq(env.ss.sheets.Categories.rows.slice(1), [["קטצוץ", "Beauty"]]);
});
test("normalizeCategory maps barbershop/personal-care aliases to Beauty and Beauty keywords exclude bookstores", function () {
  eq(normalizeCategory("Barbershop"), "Beauty");
  eq(normalizeCategory("Hair Salon"), "Beauty");
  eq(normalizeCategory("Personal Care"), "Beauty");
  eq(normalizeCategory("Grooming"), "Beauty");
  eq(normalizeCategory("Food"), "Uncategorized");
  eq(inferCategoryFromKeywords("מספרת דוד"), "Beauty");
  eq(inferCategoryFromKeywords("צומת ספרים"), "Uncategorized");
});
test("getGeminiCategory logs aiDebug diagnostics to Debug sheet on Uncategorized without breaking fixMisparsedMerchants", function () {
  setupEnv({
    geminiReply: "Personal Hobby",
    debug: [[hoursAgo(1), JSON.stringify({ merchant: "golda", text: "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234" })]],
    transactions: [[hoursAgo(1), "SMS", 16, "Uncategorized", "עסקה בסך 16.00 ₪ בכרטיס Mastercard Corporate Gold ••1234"]]
  });
  eq(getGeminiCategory("קטצוץ"), "Uncategorized");
  var debugRows = env.ss.sheets.Debug.rows.slice(1);
  eq(debugRows.length, 2);
  var diag = JSON.parse(debugRows[1][1]);
  eq(diag.aiDebug, true);
  eq(diag.merchant, "קטצוץ");
  eq(diag.result, "Uncategorized");
  eq(diag.attempts.length, 1);
  eq(diag.attempts[0].rawAnswer, "Personal Hobby");

  fixMisparsedMerchants();
  eq(txRows()[0][1], "golda");
});

// ---------------------------------------------------------------------
section("22. Cross-Source Deduplication (Rule C)");

test("Rule C: Google Wallet + Cal SMS (same ILS amount) within 15m is a Cross-Source Duplicate", function () {
  setupEnv({
    categories: [["Super Pharm", "Health"]],
    transactions: [[
      minutesAgo(5),
      "Super Pharm",
      120,
      "Health",
      "עסקה בסך 120.00 ₪ בכרטיס Mastercard ••1111"
    ]]
  });
  var calSms = "היי, בכרטיס ויזה המסתיים ב 1111 קיבלנו בתאריך 15/12 בקשה לעסקה בSuper Pharm בסך 120.00 שח.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);
});

test("Rule C: Foreign currency Wallet + Cal SMS with slight FX rate drift within 15m is a Cross-Source Duplicate", function () {
  var origEur = 84;
  setupEnv({
    categories: [["Bavaria Berlin", "Vacation"]],
    transactions: [[
      minutesAgo(3),
      "Bavaria Berlin",
      Number((origEur * RATES.EUR - 0.05).toFixed(2)),
      "Vacation",
      "€84.00 with ויזה עסקי כאל ••2222 [Orig: €84.00]"
    ]]
  });
  var calForeignSms = "היי, בכרטיס ויזה שמסתיים ב 2222 קיבלנו בתאריך 15/12 בקשה לעסקה בחו\"ל בBavaria Berlin בסך 84.00 EU.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calForeignSms), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);
});

test("Rule C: Cross-script match (Latin Wallet + Hebrew SMS) same amount within 15m is a Cross-Source Duplicate", function () {
  setupEnv({
    categories: [["סופר פארם בורוכוב", "Health"]],
    transactions: [[
      minutesAgo(4),
      "SUPER PHARM BORUHOV GI",
      75.9,
      "Health",
      "עסקה בסך 75.90 ₪ בכרטיס Mastercard Corporate Gold ••XXXX"
    ]]
  });
  var sms = "שלום,\nבכרטיסך המסתיים ב- 1111, אושרה עסקה ב-15/12 בסך 75.90 ש\"ח בסופר פארם בורוכוב.\n" +
    "למידע נוסף באפליקציה ובאתר: https://isracard.onelink.me/bajD/example.\nלשירותך, ישראכרט";
  eq(send("Isracard", sms), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);
});

test("Rule C: Cal App Push (other) + Cal SMS (sms) within 15m is a Cross-Source Duplicate", function () {
  setupEnv({
    categories: [["Super Market", "Groceries"]],
    transactions: [[
      minutesAgo(2),
      "Super Market",
      89.9,
      "Groceries",
      "אושרה עסקה בסך 89.90 ₪ בבית העסק Super Market"
    ]]
  });
  var calSms = "היי, בכרטיס ויזה המסתיים ב 1111 קיבלנו בתאריך 15/12 בקשה לעסקה בSuper Market בסך 89.90 שח.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);
});

test("Rule C does NOT block two separate taps from the same source (Wallet) 3m apart", function () {
  setupEnv({
    categories: [["Aroma", "Restaurants"]],
    transactions: [[
      minutesAgo(3),
      "Aroma",
      18,
      "Restaurants",
      "עסקה בסך 18.00 ₪ בכרטיס Mastercard ••1111"
    ]]
  });
  eq(send("Aroma", "עסקה בסך 18.00 ₪ בכרטיס Mastercard ••2222"), "Success");
  eq(txRows().length, 2);
});

test("Rule C does NOT block same-script different merchants from different sources within 15m", function () {
  setupEnv({
    categories: [["Wolt", "Restaurants"], ["Amazon", "Shopping"]],
    transactions: [[
      minutesAgo(5),
      "Wolt",
      60,
      "Restaurants",
      "עסקה בסך 60.00 ₪ בכרטיס Mastercard ••1111"
    ]]
  });
  var calSms = "היי, בכרטיס ויזה המסתיים ב 1111 קיבלנו בתאריך 15/12 בקשה לעסקה בAmazon בסך 60.00 שח.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms), "Success");
  eq(txRows().length, 2);
});

test("Rule C blocks different sources at 20m (within 30m window) and allows at 35m (outside 30m window)", function () {
  var calSms = "היי, בכרטיס ויזה המסתיים ב 1111 קיבלנו בתאריך 15/12 בקשה לעסקה בWolt בסך 60.00 שח.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";

  setupEnv({
    categories: [["Wolt", "Restaurants"]],
    transactions: [[
      minutesAgo(20),
      "Wolt",
      60,
      "Restaurants",
      "עסקה בסך 60.00 ₪ בכרטיס Mastercard ••1111"
    ]]
  });
  eq(send("Cal", calSms), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);

  setupEnv({
    categories: [["Wolt", "Restaurants"]],
    transactions: [[
      minutesAgo(35),
      "Wolt",
      60,
      "Restaurants",
      "עסקה בסך 60.00 ₪ בכרטיס Mastercard ••1111"
    ]]
  });
  eq(send("Cal", calSms), "Success");
  eq(txRows().length, 2);
});

test("Rule C upgrades generic merchant/category in-place when duplicate carries a resolved merchant", function () {
  setupEnv({
    categories: [["Google YouTube", "Subscriptions"]],
    transactions: [[
      minutesAgo(2),
      "Cal",
      54.9,
      "Uncategorized",
      "עסקה בסך 54.90 ₪ בכרטיס ••1111"
    ]]
  });
  var calSms = "היי, ב 15/12 קיבלנו בקשה לעסקת אינטרנט/טלפון בכרטיס ויזה המסתיים ב 1111 בGoogle YouTube בסך 54.90 שח.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);
  eq(lastTx().merchant, "Google YouTube");
  eq(lastTx().category, "Subscriptions");
});

// ---------------------------------------------------------------------
section("23. Same-Day Cash Withdrawal Dedup (Rule D) & Cal App Push Parsing");

test("Rule D: Cal App Push + delayed Cal SMS for same cash withdrawal amount on same day saves once and upgrades ATM -> Cal", function () {
  var now = new Date();
  var sameDayFar = (now.getHours() === 0 && now.getMinutes() < 5)
    ? new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 55, 0)
    : new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 1);

  var calAppPush = "ב-משיכת מזומנים בינ\"ל בסך ₪1000 בכרטיס ויזה 1111, פרטים נוספים בעוד רגע באפליקציה >";
  var calSms = "היי, ב-23/12 בוצעה בכרטיס ויזה המסתיים ב-1111 משיכת מזומן בסך 1000 שח.\n" +
    "אפשר לצפות במידע נוסף באפליקצית כאל\n" +
    "https://www.cal-online.co.il/mobile?link=example\n" +
    "תמיד לשירותך,\nכאל";

  // 1. Direct push parsing check
  setupEnv();
  eq(send("כאל", calAppPush), "Success");
  eq(lastTx().merchant, "Cal");
  eq(lastTx().amount, 1000);
  eq(lastTx().category, "Cash Withdraw");

  // 2. Same-day delayed SMS (well outside 30m Rule C window) rejected by Rule D, and ATM upgraded to Cal
  setupEnv({
    transactions: [[sameDayFar, "ATM", 1000, "Cash Withdraw", calAppPush]]
  });
  eq(send("Cal", calSms), "Ignored: Duplicate Cash Withdrawal");
  eq(txRows().length, 1);
  eq(lastTx().merchant, "Cal");
  eq(lastTx().category, "Cash Withdraw");
});

test("Rule D: finds same-day cash withdrawal even with >15 transactions logged in between", function () {
  var now = new Date();
  var sameDayFar = (now.getHours() === 0 && now.getMinutes() < 5)
    ? new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 55, 0)
    : new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 1);

  var rows = [[sameDayFar, "Cal", 1000, "Cash Withdraw", "ב-משיכת מזומנים בינ\"ל בסך ₪1000 בכרטיס ויזה 1111, פרטים נוספים בעוד רגע באפליקציה >"]];
  for (var k = 1; k <= 20; k++) {
    rows.push([minutesAgo(40 + k), "Shop " + k, 10 + k, "Shopping", "עסקה בסך " + (10 + k) + " ₪"]);
  }
  setupEnv({ transactions: rows });

  var calSms = "היי, ב-23/12 בוצעה בכרטיס ויזה המסתיים ב-1111 משיכת מזומן בסך 1000 שח.\n" +
    "אפשר לצפות במידע נוסף באפליקצית כאל\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms), "Ignored: Duplicate Cash Withdrawal");
  eq(txRows().length, 21);
});

test("Rule D: allows different cash withdrawal amount on same day and same amount on different day", function () {
  var calSms500 = "היי, ב-23/12 בוצעה בכרטיס ויזה המסתיים ב-1111 משיכת מזומן בסך 500 שח.\n" +
    "אפשר לצפות במידע נוסף באפליקצית כאל\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  var calSms1000 = "היי, ב-23/12 בוצעה בכרטיס ויזה המסתיים ב-1111 משיכת מזומן בסך 1000 שח.\n" +
    "אפשר לצפות במידע נוסף באפליקצית כאל\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";

  setupEnv({
    transactions: [[minutesAgo(15), "Cal", 1000, "Cash Withdraw", "ב-משיכת מזומנים בינ\"ל בסך ₪1000 בכרטיס ויזה 1111, פרטים נוספים בעוד רגע באפליקציה >"]]
  });
  eq(send("Cal", calSms500), "Success");
  eq(txRows().length, 2);

  setupEnv({
    transactions: [[hoursAgo(26), "Cal", 1000, "Cash Withdraw", "ב-משיכת מזומנים בינ\"ל בסך ₪1000 בכרטיס ויזה 1111, פרטים נוספים בעוד רגע באפליקציה >"]]
  });
  eq(send("Cal", calSms1000), "Success");
  eq(txRows().length, 2);
});

test("Rule D helper: handles same-day 9h gap, midnight cross-source crossover, and rejects next-day >2h gap", function () {
  var pushRow = { category: "Cash Withdraw", amount: 1000, rawText: "ב-משיכת מזומנים בינ\"ל בסך ₪1000 בכרטיס ויזה 1111, פרטים נוספים בעוד רגע באפליקציה >" };
  var smsRow = { category: "Cash Withdraw", amount: 1000, rawText: "היי, ב-23/12 בוצעה בכרטיס ויזה המסתיים ב-1111 משיכת מזומן בסך 1000 שח.\nתמיד לשירותך,\nכאל" };

  eq(isCashWithdrawalDuplicate(pushRow, smsRow, new Date(2026, 11, 23, 9, 0, 0), new Date(2026, 11, 23, 18, 30, 0)), true, "same calendar day 9.5h apart");
  eq(isCashWithdrawalDuplicate(pushRow, smsRow, new Date(2026, 11, 23, 23, 50, 0), new Date(2026, 11, 24, 0, 10, 0)), true, "cross-source across midnight within 2h");
  eq(isCashWithdrawalDuplicate(pushRow, smsRow, new Date(2026, 11, 22, 10, 0, 0), new Date(2026, 11, 23, 10, 0, 0)), false, "different calendar days 24h apart");
});

test("Cal App Push regular purchase format extracts merchant cleanly (not trailing app text)", function () {
  setupEnv({ categories: [["קפה ארומה", "Restaurants"]] });
  var push = "ב-קפה ארומה בסך ₪18 בכרטיס ויזה 1111, פרטים נוספים בעוד רגע באפליקציה >";
  eq(send("כאל", push), "Success");
  eq(lastTx().merchant, "קפה ארומה");
  eq(lastTx().amount, 18);
  eq(lastTx().category, "Restaurants");
});

// ---------------------------------------------------------------------
section("24. Geolocation Column, Legacy Fallback & Backfill");

test("parseLocation normalizes valid coordinates and falls back to '0,0' on missing/invalid/magic-text", function () {
  eq(parseLocation("32.0853,34.7818"), "32.085300,34.781800");
  eq(parseLocation(" 32.0852999 , 34.7817676 "), "32.085300,34.781768");
  eq(parseLocation("-33.8688,151.2093"), "-33.868800,151.209300");
  eq(parseLocation("https://maps.google.com/maps?q=40.7128,-74.0060"), "40.712800,-74.006000");
  eq(parseLocation("", "32.0853", "34.7818"), "32.085300,34.781800");
  eq(parseLocation(undefined), "0,0");
  eq(parseLocation(""), "0,0");
  eq(parseLocation("0,0"), "0,0");
  eq(parseLocation("0.0,0.0"), "0,0");
  eq(parseLocation("{last_loc_latlong}"), "0,0");
  eq(parseLocation("Unknown"), "0,0");
  eq(parseLocation("95.0,34.78"), "0,0");
  eq(parseLocation("32.08,185.0"), "0,0");
});

test("doGet saves valid location in Col F and defaults legacy macros (no location param) to '0,0'", function () {
  setupEnv({ categories: [["Wolt", "Restaurants"]] });
  eq(send("Wolt", "Payment ₪60", { location: "32.0853,34.7818" }), "Success");
  eq(lastTx().location, "32.085300,34.781800");

  setupEnv({ categories: [["Wolt", "Restaurants"]] });
  eq(send("Wolt", "Payment ₪60", { lat: "32.0853", lng: "34.7818" }), "Success");
  eq(lastTx().location, "32.085300,34.781800");

  // Legacy MacroDroid client (no location param)
  setupEnv({ categories: [["Wolt", "Restaurants"]] });
  eq(send("Wolt", "Payment ₪60"), "Success");
  eq(lastTx().location, "0,0");
});

test("Duplicate rejection upgrades '0,0' location to real coordinates without overwriting existing real coordinates", function () {
  setupEnv({
    categories: [["Wolt", "Restaurants"]],
    transactions: [[minutesAgo(2), "Wolt", 60, "Restaurants", "עסקה בסך 60.00 ₪ בכרטיס Mastercard ••1111", "0,0"]]
  });
  var calSms = "היי, בכרטיס ויזה המסתיים ב 1111 קיבלנו בתאריך 23/12 בקשה לעסקה בWolt בסך 60.00 שח.\n" +
    "אפשר לראות מידע נוסף על העסקה באפליקציה\nhttps://www.cal-online.co.il/mobile?link=example\nתמיד לשירותך,\nכאל";
  eq(send("Cal", calSms, { location: "32.0853,34.7818" }), "Ignored: Cross-Source Duplicate");
  eq(txRows().length, 1);
  eq(lastTx().location, "32.085300,34.781800");

  // Second check: existing real coordinates must NOT be overwritten by "0,0"
  setupEnv({
    categories: [["Wolt", "Restaurants"]],
    transactions: [[minutesAgo(2), "Wolt", 60, "Restaurants", "עסקה בסך 60.00 ₪ בכרטיס Mastercard ••1111", "32.085300,34.781800"]]
  });
  eq(send("Cal", calSms), "Ignored: Cross-Source Duplicate");
  eq(lastTx().location, "32.085300,34.781800");
});

test("backfillMissingLocations adds 'Location' header, fills blank cells with '0,0', and preserves existing coordinates", function () {
  setupEnv({
    transactions: [
      [hoursAgo(48), "Wolt", 50, "Restaurants", "Payment ₪50"],
      [hoursAgo(24), "Aroma", 18, "Restaurants", "Payment ₪18", ""],
      [hoursAgo(1), "Shufersal", 120, "Groceries", "Payment ₪120", "32.085300,34.781800"]
    ]
  });
  // Verify header starts with only 5 columns (legacy sheet)
  eq(env.ss.sheets.Transactions.rows[0].length, 5);
  backfillMissingLocations();

  eq(env.ss.sheets.Transactions.rows[0][5], "Location");
  eq(txRows()[0][5], "0,0");
  eq(txRows()[1][5], "0,0");
  eq(txRows()[2][5], "32.085300,34.781800");
});

// =====================================================================
realLog("\n==========================================");
realLog("📊 Summary: " + passed + " Passed, " + failures.length + " Failed.");
realLog("==========================================");
if (failures.length > 0) process.exit(1);
