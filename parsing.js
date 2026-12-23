/**
 * Pure parsing / classification helpers shared by doGet, the maintenance tools
 * (fixAdTransactions, fixZeroAmounts, ...) and the Node test suite (tests.js).
 * Nothing in this file calls Apps Script services.
 *
 * NOTE: Top-level declarations use `var` (not const/let) so they are visible
 * from every script file regardless of Apps Script's file load order.
 */

// Categories the AI is allowed to assign (keep in sync with the Dashboard / typed Category column)
var CATEGORIES = ["Groceries", "Restaurants", "Transport", "Bills", "Clothing", "Health",
  "Entertainment", "Home Improvement", "Beauty", "Vacation", "Cash Withdraw"];

// --- AD FILTER KEYWORDS ---

// Hebrew ad keywords are matched as substrings (Hebrew attaches prefixes like ה/ו/ל to words)
var AD_KEYWORDS_HE = [
  "הנחה", "קבלו", "מבצע", "הצטרפו", "מצטרפים", "קופון", "שובר", "הטבה", "הטבות",
  "אל תפספסו", "לא תפספסו", "להזמנה", "לפרטים", "בתוקף עד", "עד גמר המלאי",
  "הירשמו", "חינם", "מתנה", "לרכישה", "לרוכשים", "למזמינים",
  "במקום", "בלבד", "להסרה", "כנסו", "היכנסו", "להציץ", "הציצו",
  "מחירי מועדון", "חברי מועדון", "הצטרפו למועדון", "דאגנו לכם",
  "מטורף", "שווים", "בלעדי", "סייל", "חיסול", "תקנון"
];

// English ad keywords: whole words, case-insensitive ("SALE" matches, "Wholesale" doesn't)
var AD_KEYWORDS_EN = /\b(?:sales?|promo\w*|discounts?)\b|%\s*off\b/i;

// Hard ad patterns: unambiguous marketing/opt-out footers & credit disclaimers that
// NEVER appear in real purchase receipts — cannot be bypassed by safety words.
var HARD_AD_PATTERNS = [
  /להסרה\s*(?:מרשימת התפוצה|השב\s+הסר|יש\s+לשלוח\s+הסר|שלחו?\s+הסר)/,
  /יש\s+לשלוח\s+הסר/,
  /אי[־\-\s]?עמידה\s+בפירעון/,
  /לתקנון\s+המבצע/,
  /למצטרפים\s+חדשים/
];

// Credit card monthly billing-cycle summaries (not individual transactions — hard block)
var MONTHLY_SUMMARY_PATTERNS = [
  /ה?סכום\s+החודשי\s+לחיוב/,
  /סכום\s+החיוב\s+החודשי/,
  /החיוב\s+החודשי\s+(?:שלך|בכרטיס|הקרוב|לכרטיס)/,
  /חיובך\s+החודשי/,
  /פירוט\s+החיובים/,
  /סיכום\s+(?:ה?חיובים|חודשי\s+לכרטיס)/,
  /מועד\s+החיוב\s+הקרוב/,
  /(?:צפוי\s+לרדת|יירד|ירד)\s+מחשבונך/,
  /\b(?:monthly\s+(?:billing\s+)?statement|total\s+monthly\s+(?:bill|charge))\b/i
];

// Safety check: an ad keyword is ignored if the text also looks like a real receipt/transaction.
// Must contain an actual charge/approval verb (never bare "בכרטיס", which matches promo "בכרטיסי").
var TX_SAFETY_WORDS = [
  "shulam", "paid", "Payment", "payment",
  "חוייב", "חויב", "חוייבת", "חויבת", "אושרה", "עסקה",
  "שולם", "שילמת", "הסיבוס שלך", "משיכת מזומן"
];

// Real bank/card SMSes ALWAYS contain at least one transaction keyword
var TX_KEYWORDS = [
  "עסקה", "חוייב", "חויב", "חוייבת", "חויבת", "לחיוב",
  "בכרטיסך", "אושרה", "שולם", "שילמת", "בסך", "על סך", "בסכום", "הסיבוס שלך", "משיכת מזומן",
  "Total", "Amount", "charged", "paid", "Payment", "payment"
];

// --- CURRENCIES ---
// To add a currency: add its tokens here and its code to FOREIGN_CURRENCIES
// (and to `foreignCurrencies` in fixUnconvertedForeignTransactions).
var CURRENCY_PATTERNS = {
  USD: "(?:USD|\\$)",
  EUR: "(?:(?<![A-Za-z])(?:EURO?|EU)(?![A-Za-z])|€)",
  CZK: "(?:CZK|Kč)",
  GBP: "(?:GBP|£)",
  ILS: "(?:ILS|NIS|ש\"?ח|₪)"
};
var FOREIGN_CURRENCIES = ["USD", "EUR", "CZK", "GBP"];

// A number with optional thousands/decimal separators: "50", "1,234.56", "1.234,56", "250,00"
var NUMBER_PATTERN = "\\d(?:[\\d.,]*\\d)?";

function containsAny_(text, words) {
  for (var i = 0; i < words.length; i++) {
    if (text.indexOf(words[i]) > -1) return true;
  }
  return false;
}

/**
 * Two-layer ad filter. Returns null for a (likely) real transaction, or
 * { response, detail } describing why the text should be rejected.
 *   Layer 0: Unambiguous marketing opt-out / credit-offer disclaimer (hard block)
 *   Layer 1: Ad keyword blocklist (skipped if a transaction safety word is present)
 *   Layer 2: SMS structural check — an SMS with no transaction keyword is promotional
 */
function findAdReason(rawText, isSMS) {
  var text = String(rawText);

  // Layer 0: Unambiguous opt-out / legal credit-marketing disclaimers
  for (var h = 0; h < HARD_AD_PATTERNS.length; h++) {
    if (HARD_AD_PATTERNS[h].test(text)) {
      return { response: "Ignored: Ad", detail: "Hard ad pattern matched: " + HARD_AD_PATTERNS[h].source };
    }
  }

  // Layer 0b: Credit card monthly billing summary notifications (not real transactions)
  for (var ms = 0; ms < MONTHLY_SUMMARY_PATTERNS.length; ms++) {
    if (MONTHLY_SUMMARY_PATTERNS[ms].test(text)) {
      return { response: "Ignored: Monthly Summary", detail: "Monthly billing summary matched: " + MONTHLY_SUMMARY_PATTERNS[ms].source };
    }
  }

  // Layer 1: Keyword blocklist
  var adHit = null;
  for (var k = 0; k < AD_KEYWORDS_HE.length && !adHit; k++) {
    if (text.indexOf(AD_KEYWORDS_HE[k]) > -1) adHit = AD_KEYWORDS_HE[k];
  }
  if (!adHit) {
    var enMatch = text.match(AD_KEYWORDS_EN);
    if (enMatch) adHit = enMatch[0];
  }
  if (adHit && !containsAny_(text, TX_SAFETY_WORDS)) {
    return { response: "Ignored: Ad", detail: "Ad Keyword found: " + adHit };
  }

  // Layer 2: SMS structural filter
  if (isSMS && !containsAny_(text, TX_KEYWORDS) && !/בכרטיס\s+(?:המסתיים|\d{4})/.test(text)) {
    return { response: "Ignored: SMS Ad", detail: "SMS with no transaction keywords (likely ad/promo)" };
  }
  return null;
}

/** True when the notification/SMS text represents an ATM / cash withdrawal. */
function isCashWithdrawal(rawText) {
  var text = String(rawText || "");
  return /משיכת\s+מזומ(?:ן|נים)|משיכה\s+מכספומט|\b(?:cash|atm)\s+withdrawal\b/i.test(text);
}

/** Identifies the credit card issuer from sender name or SMS body for ATM withdrawals. */
function extractCardIssuer(rawMerchant, rawText) {
  var sender = String(rawMerchant || "").trim();
  var text = String(rawText || "");
  var sources = [sender, text];
  for (var s = 0; s < sources.length; s++) {
    var src = sources[s];
    if (!src) continue;
    if (/\bamex\b|american\s*express|אמריקן\s*אקספרס/i.test(src)) return "Amex";
    if (/\bdiners\b|דיינרס/i.test(src)) return "Diners";
    if (/\bcal\b|cal-online|כאל/i.test(src)) return "Cal";
    if (/\bmax\b|max\.co\.il|לאומי\s*קארד|מקס/i.test(src)) return "MAX";
    if (/\bisracard\b|ישראכרט/i.test(src)) return "Isracard";
  }
  if (sender && !isGenericMerchant(sender)) return sender;
  return "ATM";
}

/**
 * Extracts and cleans the merchant name from the notification sender + text.
 */
function parseMerchant(rawMerchant, rawText) {
  var merchant = String(rawMerchant || "");
  var text = String(rawText || "").replace(/[\u200B-\u200F\u202A-\u202E\u061C]/g, " ");
  if (isCashWithdrawal(text)) {
    return extractCardIssuer(merchant, text);
  }
  var isCibus = text.indexOf("הסיבוס שלך") > -1;

  // A. Cibus / Pluxee Logic
  if (isCibus) {
    var cibusMatch = text.match(/עבור עסקה במסעדת (.*?) הסיבוס שלך/);
    if (cibusMatch && cibusMatch[1]) {
      merchant = cibusMatch[1];
    }
  }

  // B. Google Wallet vs SMS Logic
  // Wallet notifications already carry the real merchant in rawMerchant, while their text
  // ("עסקה בסך 15.00 ₪ בכרטיס Mastercard ... ••1234") can contain "בכרטיס" / "בסך ... ב...".
  var isWalletNotification = !isGenericMerchant(merchant) &&
    (/••\s*[\dX]{4}/i.test(text) || /^עסקה בסך [^\r\n]+ בכרטיס /.test(text));
  // Check if it's an SMS (sender is generic/card issuer/phone number, OR text contains "בכרטיס")
  var isSMS = !isWalletNotification && (isGenericMerchant(merchant) || text.indexOf("בכרטיס") > -1);

  // If it is an SMS (and not Cibus), we aggressively hunt for the merchant name.
  // FIRST MATCH WINS, most specific pattern first. (Previously every later pattern
  // overrode the earlier ones, so "... בסך 499 ש"ח בתאריך 01/10" became "תאריך 01/10".)
  if (isSMS && !isCibus) {
    var patterns = [
      // Attempt 0: "[הש]מסתיים ב-? 1234 ב-?[Merchant]\nבסך" (Cal multiline/inline card-ending format)
      /[הש]מסתיים\s+ב-?\s*\d{4}\s+ב-?\s*(?!\d{1,2}[./]\d{1,2})([^\r\n]+?)\s+(?:בסך|על סך)/,
      // Attempt 1: "לחיוב ב-[Merchant]... על סך" (Merchant FIRST)
      /לחיוב ב-(.*?)\s+על סך/,
      // Attempt 2: "עסקה/עסקת [...] ב-[Merchant] בסך" (Merchant MIDDLE - Cal/Max, allows newlines)
      // Negative lookahead skips transaction dates ("ב-14/10") and card digits ("ב-1234 ב...")
      /עסק[הת]\s+(?:[\s\S]*?\s+)?ב-(?!\s*(?:\d{1,2}[./]\d{1,2}|\d{4}\s+ב))([^\r\n]+?)\s+(?:בסך|על סך)/,
      // Attempt 2b: "עסקה/עסקת [...] ב[Merchant] בסך" (hyphenless Cal/foreign SMS like "...לעסקה בחו"ל בAIRALO בסך 14.40 $")
      /עסק[הת][\s\S]*?\s+ב(?!-?\s*(?:חו["״']?ל(?:\s|$)|כרטיס(?:ך|\s|$)|תאריך(?:\s|$)|\d{1,2}[./]\d{1,2}(?:\s|$)|\d{4}(?:\s|$)))(?:-?\s*)([^\r\n]+?)\s+(?:בסך|על סך)/,
      // Attempt 2c: Cal App Push format "ב-[Merchant] בסך [Amount] בכרטיס ..."
      /^\s*ב-(?!\s*(?:כרטיס(?:ך|\s|$)|תאריך(?:\s|$)|\d{1,2}[./]\d{1,2}))([^\r\n]+?)\s+(?:בסך|על סך)\s+[^\r\n]+?\s+בכרטיס(?:\s|$)/,
      // Attempt 3: "בסך/בסכום ... ב[Merchant]" (Merchant LAST - Isracard, incl. 3DS verification SMSes)
      // Matches until the end of the sentence/line, without stopping at internal dots within acronyms
      /(?:בסך|בסכום) .*? ב(?!-?\s*(?:כרטיס(?:ך|\s|$)|תאריך(?:\s|$)))(?:-?\s*)(.*?)(?:\.\s*(?:\r?\n|$|למידע|לשירותך)|,\s*(?:\r?\n|$)|\r?\n|$)/
    ];
    for (var p = 0; p < patterns.length; p++) {
      var m = text.match(patterns[p]);
      if (m) {
        merchant = m[1];
        break;
      }
    }
  }

  // C. Universal Cleaner
  return merchant
    .replace("Payment to ", "").replace("You paid ", "")
    .replace("עבור עסקה במסעדת ", "")
    .replace("עסקה במסעדת ", "")
    .replace("עסקה ב-", "").replace("עסקה ב", "")
    .replace("לחיוב ב-", "").replace("לחיוב ב", "")
    .replace("שילמת ב-", "").replace("שילמת ב", "")
    .replace(/^-\s*/, "") // Remove leading hyphen from "ב-[Merchant]" captured by Attempt 3
    .split(" הסיבוס שלך")[0]
    .split(" בכרטיס")[0]
    .split(" על סך")[0]
    .split(" למידע נוסף")[0]
    .split(" למידע")[0]
    .replace(/[.,]+$/, "") // Remove trailing sentence dot or comma
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Parses a number string using either "1,234.56" or "1.234,56" conventions.
 *   - Both separators present: the LAST one is the decimal separator.
 *   - Only commas: a single comma followed by 1-2 digits is decimal ("250,00"),
 *     otherwise commas are thousands separators ("1,234").
 *   - Only dots: a single dot is decimal ("52.94"), several are thousands ("1.234.567").
 * Returns NaN for anything that isn't a number.
 */
function parseLocaleNumber(str) {
  var s = String(str).replace(/\s/g, "");
  if (!/^\d[\d.,]*$/.test(s)) return NaN;

  var lastComma = s.lastIndexOf(",");
  var lastDot = s.lastIndexOf(".");
  var decimalSep = null;

  if (lastComma > -1 && lastDot > -1) {
    decimalSep = lastComma > lastDot ? "," : ".";
  } else if (lastComma > -1) {
    decimalSep = (s.split(",").length === 2 && /,\d{1,2}$/.test(s)) ? "," : null;
  } else if (lastDot > -1) {
    decimalSep = s.split(".").length === 2 ? "." : null;
  }

  if (!decimalSep) return Number(s.replace(/[.,]/g, ""));
  var idx = s.lastIndexOf(decimalSep);
  return Number(s.slice(0, idx).replace(/[.,]/g, "") + "." + s.slice(idx + 1));
}

/**
 * Finds the transaction amount and its currency.
 *   Level 1: Keywords ("Charged $50", "בסך 3960.00 EUR")
 *   Level 2: Explicit currency ("$50", "50 EUR")
 *   No fallback: without a keyword or currency the amount is 0 (rejects promo spam).
 * Returns { amount, currency, rawNum } — amount is 0 when nothing valid was found.
 */
function extractAmount(rawText) {
  // --- 👻 THE FIX: Remove invisible text-direction marks (RLM, LRM) ---
  // This cleans characters \u200B through \u200F (Zero width spaces, direction marks)
  var cleanText = String(rawText).replace(/[\u200B-\u200F\u202A-\u202E\u061C]/g, " ");

  var allCurr = "(?:" + [CURRENCY_PATTERNS.USD, CURRENCY_PATTERNS.EUR, CURRENCY_PATTERNS.CZK,
    CURRENCY_PATTERNS.GBP, CURRENCY_PATTERNS.ILS].join("|") + ")";

  // Level 1: Keywords
  var keywordRegex = new RegExp("(?:בסך|על סך|בסכום|חוייב ב|Amount|Sum|Total)\\s*(" + allCurr + "?\\s*" + NUMBER_PATTERN + "\\s*" + allCurr + "?)", "i");
  // Level 2: Explicit Currency
  var currencyRegex = new RegExp("(\\s*" + NUMBER_PATTERN + "\\s*" + allCurr + "|" + allCurr + "\\s*" + NUMBER_PATTERN + ")", "i");

  var match = cleanText.match(keywordRegex) || cleanText.match(currencyRegex);
  if (!match) return { amount: 0, currency: "ILS", rawNum: "" };

  var rawNum = match[1];
  var currency = "ILS";
  for (var c = 0; c < FOREIGN_CURRENCIES.length; c++) {
    if (new RegExp(CURRENCY_PATTERNS[FOREIGN_CURRENCIES[c]], "i").test(rawNum)) {
      currency = FOREIGN_CURRENCIES[c];
      break;
    }
  }

  var numberMatch = rawNum.match(new RegExp(NUMBER_PATTERN));
  var amount = numberMatch ? parseLocaleNumber(numberMatch[0]) : NaN;
  return { amount: amount > 0 ? amount : 0, currency: currency, rawNum: rawNum };
}

/**
 * True for merchant names that don't identify a merchant (unparsed "SMS",
 * card-issuer sender names, masked card labels, phone-number senders, empty).
 * These must never be sent to the AI or cached.
 */
function isGenericMerchant(merchant) {
  var m = String(merchant || "").trim();
  return m.length < 2
    || /^(?:sms|isracard|cal|max|amex|diners|atm|ישראכרט|כאל|מקס|אמריקן\s*אקספרס|דיינרס)$/i.test(m)
    || /^[\d\s+\-()./]+$/.test(m)
    || /^כרטיס\s/i.test(m)
    || /••\s*[\dX]{4}/i.test(m);
}

function normalizeRawTextForMatch_(text) {
  return String(text || "")
    .replace(/\s*\[(?:Orig|UNCONVERTED):[^\]]*\]/g, "")
    .replace(/[\u200B-\u200F\u202A-\u202E\u061C]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Recovers a lost merchant name (e.g. from Google Wallet notifications whose merchant
 * was only in e.parameter.merchant, not Raw Text) by matching against parsed Debug rows
 * ({ date, merchant, text, normText }). Prefers the closest timestamp within [-5s, +120s];
 * falls back outside that window ONLY if all matching Debug rows agree on one unique merchant.
 */
function findMerchantInDebug(txDate, txRawText, debugEntries) {
  if (!debugEntries || debugEntries.length === 0) return null;
  var normTx = normalizeRawTextForMatch_(txRawText);
  if (!normTx) return null;

  var bestCandidate = null;
  var bestAbsDiff = Infinity;
  var uniqueFallback = null;
  var fallbackAmbiguous = false;
  var hasTxDate = (txDate instanceof Date && !isNaN(txDate.getTime()));

  for (var i = 0; i < debugEntries.length; i++) {
    var entry = debugEntries[i];
    if (entry.normText !== normTx || !entry.merchant) continue;

    var candidate = parseMerchant(entry.merchant, entry.text);
    if (!candidate || isGenericMerchant(candidate)) continue;

    // Track unique fallback candidate (case/punctuation-normalized)
    if (!fallbackAmbiguous) {
      if (uniqueFallback === null) {
        uniqueFallback = candidate;
      } else if (normalizeMerchant(uniqueFallback) !== normalizeMerchant(candidate)) {
        fallbackAmbiguous = true;
        uniqueFallback = null;
      }
    }

    if (hasTxDate && entry.date instanceof Date && !isNaN(entry.date.getTime())) {
      var diffMs = txDate.getTime() - entry.date.getTime();
      if (diffMs >= -5000 && diffMs <= 120000) {
        var absDiff = Math.abs(diffMs);
        if (absDiff < bestAbsDiff) {
          bestAbsDiff = absDiff;
          bestCandidate = candidate;
        }
      }
    }
  }

  return bestCandidate || (!fallbackAmbiguous ? uniqueFallback : null);
}

/**
 * Normalizes a merchant name for exact full-name matching:
 * Removes invisible Unicode marks, quotes, internal abbreviation dots,
 * converts hyphens to spaces, collapses whitespace, and lowercases.
 */
function normalizeMerchant(name) {
  return String(name || "")
    // Remove invisible Unicode direction marks (RLM, LRM, zero-width spaces)
    .replace(/[\u200B-\u200F\u202A-\u202E\u061C]/g, "")
    .toLowerCase()
    // Remove all quotes, apostrophes, gershayim, smart quotes: ' " ` ´ ״ ׳ “ ” ‘ ’
    .replace(/['"`´״׳“”‘’]+/g, "")
    // Remove all dots (abbreviations like י. -> י, co. -> co, etc.)
    .replace(/\./g, "")
    // Convert hyphens and dashes to spaces: - – —
    .replace(/[\-–—_]+/g, " ")
    // Remove leading/trailing punctuation
    .replace(/^[.,;:\s]+|[.,;:\s]+$/g, "")
    // Collapse multiple spaces to single space
    .replace(/\s+/g, " ")
    .trim();
}

function extractNormalizedBase_(rawName) {
  var parts = String(rawName || "").split(/\s*[-–—]\s*/);
  return parts.length > 1 ? normalizeMerchant(parts[0]) : "";
}

/** Zero-regex matcher for pre-normalized incoming + cached merchant strings. */
function isNormalizedMerchantMatch_(cleanIncoming, cleanBase, cleanCached) {
  if (!cleanCached || !cleanIncoming) return false;

  // 1. Exact full-name match
  if (cleanIncoming === cleanCached) return true;

  // 2. Base chain match:
  // a) incoming has branch with dash: "י דראגסטורס - פרישמ", cached is "י דראגסטורס"
  if (cleanBase && cleanBase === cleanCached) return true;

  // b) incoming starts with the cached chain name followed by space:
  // e.g. "אי.אם.פי.אם כצנלסון" starts with "אי.אם.פי.אם "
  // Guard: cleanCached must be at least 5 chars or have multiple words (avoids short generic words like 'קפה' / 'בר')
  if ((cleanCached.indexOf(" ") > -1 || cleanCached.length >= 5) &&
      cleanIncoming.indexOf(cleanCached + " ") === 0) {
    return true;
  }

  // 3. Truncation match: terminal cut 1-2 characters at end (e.g. פרישמ vs פרישמן)
  if (cleanIncoming.length >= 8 && cleanCached.startsWith(cleanIncoming) && (cleanCached.length - cleanIncoming.length) <= 2) return true;
  if (cleanCached.length >= 8 && cleanIncoming.startsWith(cleanCached) && (cleanIncoming.length - cleanCached.length) <= 2) return true;

  return false;
}

/**
 * Checks if an incoming merchant matches a cached merchant name:
 * 1. Exact match after normalization
 * 2. Base chain match: incoming is "י דראגסטורס - פרישמ", cached is "י דראגסטורס"
 * 3. Truncation match: terminal cut 1-2 chars at the end (e.g. פרישמ vs פרישמן)
 */
function isMerchantMatch(incomingRaw, cachedRaw) {
  return isNormalizedMerchantMatch_(
    normalizeMerchant(incomingRaw),
    extractNormalizedBase_(incomingRaw),
    normalizeMerchant(cachedRaw)
  );
}

var CATEGORY_ALIASES = {
  "restaurant": "Restaurants",
  "grocery": "Groceries",
  "bill": "Bills",
  "utilities": "Bills",
  "utility": "Bills",
  "fashion": "Clothing",
  "apparel": "Clothing",
  "transportation": "Transport",
  "travel": "Vacation",
  "personal care": "Beauty",
  "beauty & personal care": "Beauty",
  "beauty and personal care": "Beauty",
  "grooming": "Beauty",
  "hair salon": "Beauty",
  "haircut": "Beauty",
  "haircuts": "Beauty",
  "barbershop": "Beauty",
  "barber": "Beauty",
  "salon": "Beauty",
  "cosmetics": "Beauty",
  "cash withdrawal": "Cash Withdraw",
  "cash withdrawals": "Cash Withdraw",
  "atm": "Cash Withdraw"
};

/**
 * True when a sheet/cache category cell holds an actual resolved category
 * (not blank and not "Uncategorized"). Allows user-defined custom categories.
 */
function isResolvedCategory(cat) {
  var c = String(cat || "").trim();
  return c !== "" && c.toLowerCase() !== "uncategorized";
}

function matchSingleCategory_(line) {
  var t = String(line || "")
    .replace(/\[\d+(?:\s*,\s*\d+)*\]/g, "") // Strip Google Search citation markers like [1]
    .replace(/["'`{}*_~]/g, "")
    .replace(/^[\s\-–—•>]+/, "")
    .replace(/^(?:final\s+)?(?:category|answer|classification|result)\s*[:\-–—>→]+\s*/i, "")
    .replace(/^[\s\-–—•>]+|[.,!;:\s]+$/g, "")
    .toLowerCase();
  for (var i = 0; i < CATEGORIES.length; i++) {
    if (CATEGORIES[i].toLowerCase() === t) return CATEGORIES[i];
  }
  if (CATEGORY_ALIASES[t]) return CATEGORY_ALIASES[t];
  return null;
}

/**
 * Maps a free-text AI answer onto one of CATEGORIES (case-insensitive,
 * tolerating quotes / JSON / markdown bullets / trailing punctuation /
 * search citations / singular forms / grounded conclusion lines).
 * Anything else → "Uncategorized".
 */
function normalizeCategory(text) {
  var raw = String(text || "").trim();
  var direct = matchSingleCategory_(raw);
  if (direct) return direct;

  // Check lines bottom-up for standalone category lines or explicit grounded conclusions
  var lines = raw.split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
  for (var i = lines.length - 1; i >= 0; i--) {
    var lineMatch = matchSingleCategory_(lines[i]);
    if (lineMatch) return lineMatch;
    var tailMatch = /(?:->|→|=>|\bis\s+classified\s+as\b|\bcategory\s+is\b|\bbelongs\s+to\b|:)\s*([^:→>\-]+)$/i.exec(lines[i]);
    if (tailMatch) {
      var extracted = matchSingleCategory_(tailMatch[1]);
      if (extracted) return extracted;
    }
  }
  return "Uncategorized";
}

var KEYWORD_CATEGORY_RULES = [
  {
    category: "Restaurants",
    hebrew: ["שווארמה", "שוורמה", "פלאפל", "שיפודי", "שיפודיה", "פיצה", "פיצריה", "בורגר",
      "המבורגר", "סושי", "חומוס", "שניצל", "מסעדת", "מסעדה", "בית קפה", "בייקרי",
      "מאפיית", "מאפייה", "קונדיטוריה", "גלידה", "גלידריה", "גולדה"],
    english: /\b(?:shawarma|falafel|pizza|pizzeria|burger|burgers|sushi|hummus|bakery|cafe|coffee|gelato|restaurant|bistro|wolt|golda)\b/i
  },
  {
    category: "Groceries",
    hebrew: ["שופרסל", "רמי לוי", "יוחננוף", "ויקטורי", "חצי חינם", "טיב טעם", "אושר עד",
      "יינות ביתן", "קרפור", "סופרמרקט", "מינימרקט", "אי.אם.פי.אם", "איי.אם.פי.אם"],
    english: /\b(?:shufersal|supermarket|minimarket|carrefour)\b|\bam\s*:\s*pm\b/i
  },
  {
    category: "Health",
    hebrew: ["סופר פארם", "דראגסטורס", "בית מרקחת", "מרפאת", "קופת חולים",
      "מכבי שירותי", "שירותי בריאות כללית"],
    english: /\bsuper[\s\-]*pharm\b|\bpharmacy\b|\bdrugstore\b/i
  },
  {
    category: "Vacation",
    hebrew: ["קווי חופשה", "אל על", "ישראייר", "ארקיע", "איסתא", "בוקינג", "איראלו", "איסים"],
    english: /\bholidays?\s+lines\b|\bbooking\.com\b|\bairbnb\b|\bissta\b|\bel[\s\-]*al\b|\barkia\b|\bisrair\b|\bairalo\b|\bholafly\b|\bsaily\b|\bubigi\b|\besim\b/i
  },
  {
    category: "Transport",
    hebrew: ["פנגו", "סלופארק", "רב קו", "רכבת ישראל", "כביש 6", "דלק מנטה", "פז ילו", "סונול"],
    english: /\bpango\b|\bcello\b|\bcellopark\b|\brav[\s\-]*kav\b|\bgett\b|\buber\b/i
  },
  {
    category: "Home Improvement",
    hebrew: ["איקאה", "הום סנטר"],
    english: /\bikea\b|\bhome\s+center\b/i
  },
  {
    category: "Beauty",
    hebrew: ["מספרה", "מספרת", "ברברשופ", "ברבר שופ", "תספורת", "קוסמטיקה",
      "מניקור", "פדיקור", "ביוטי", "קטצוץ"],
    english: /\b(?:barber|barbershop|hair\s*salon|haircut|cosmetics|beauty|manicure|pedicure|nails?\s*salon|sephora|katzuz)\b/i
  }
];

/**
 * Deterministic keyword fallback used ONLY after Categories cache and Gemini AI
 * return "Uncategorized", ensuring unmistakable merchant names like "שווארמה הסולטן"
 * still resolve cleanly even during AI outages or ambiguous search grounding.
 */
function inferCategoryFromKeywords(merchantName) {
  if (!merchantName || isGenericMerchant(merchantName)) return "Uncategorized";
  var clean = String(merchantName)
    .replace(/[\u200B-\u200F\u202A-\u202E\u061C]/g, " ")
    .replace(/['"`´״׳“”‘’]+/g, "")
    .replace(/[\-–—_]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
  if (!clean) return "Uncategorized";

  for (var i = 0; i < KEYWORD_CATEGORY_RULES.length; i++) {
    var rule = KEYWORD_CATEGORY_RULES[i];
    for (var h = 0; h < rule.hebrew.length; h++) {
      if (clean.indexOf(rule.hebrew[h]) > -1) return rule.category;
    }
    if (rule.english && rule.english.test(clean)) return rule.category;
  }
  return "Uncategorized";
}

/** Escapes text for Telegram's HTML parse_mode. */
function escapeHtml(text) {
  return String(text).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

/** Date -> "yyyy-MM-dd" without any API calls (cheap enough for big loops). */
function dateToKey(d) {
  var y = d.getFullYear();
  var m = d.getMonth() + 1;
  var day = d.getDate();
  return y + "-" + (m < 10 ? "0" : "") + m + "-" + (day < 10 ? "0" : "") + day;
}

/**
 * Computes the trailing 30-day daily moving average for `refDate`
 * ([refDate - 29d .. refDate] / 30), for yesterday ([refDate - 30d .. refDate - 1d] / 30),
 * and their difference (today - yesterday).
 * `dailyMap` maps "yyyy-MM-dd" (from dateToKey) -> total daily spend.
 */
function compute30DayMovingAvg(dailyMap, refDate) {
  var map = dailyMap || {};
  var ref = refDate instanceof Date ? refDate : new Date();
  var y = ref.getFullYear();
  var m = ref.getMonth();
  var day = ref.getDate();

  var todaySum = 0;
  var yesterdaySum = 0;

  for (var k = 0; k < 30; k++) {
    var dToday = new Date(y, m, day - k);
    todaySum += Number(map[dateToKey(dToday)]) || 0;

    var dYest = new Date(y, m, day - 1 - k);
    yesterdaySum += Number(map[dateToKey(dYest)]) || 0;
  }

  var todayAvg = todaySum / 30;
  var yesterdayAvg = yesterdaySum / 30;
  return {
    today: todayAvg,
    yesterday: yesterdayAvg,
    diff: todayAvg - yesterdayAvg
  };
}

/**
 * Determines the current reporting month's start boundary (`periodStart`) and the
 * "since yesterday's report" delta cutoff (`recentCutoff`), using persisted report
 * timestamps so transactions made after the previous month's final report carry over
 * cleanly into the new month's totals (and stay included all month long).
 */
function resolveReportWindow(now, storedState) {
  var ref = now instanceof Date ? now : new Date();
  var state = storedState || {};
  var y = ref.getFullYear();
  var m = ref.getMonth();
  var monthKey = y + "-" + (m + 1 < 10 ? "0" : "") + (m + 1);
  var calendarMonthStart = new Date(y, m, 1, 0, 0, 0, 0);
  var oneDayAgo = new Date(ref.getTime() - 24 * 60 * 60 * 1000);
  var todayKey = dateToKey(ref);

  function parseIsoDate(iso) {
    if (!iso) return null;
    var d = new Date(iso);
    return isNaN(d.getTime()) ? null : d;
  }

  var lastReportDate = parseIsoDate(state.lastReportIso);
  var prevDayReportDate = parseIsoDate(state.prevDayReportIso);
  var storedMonthStart = parseIsoDate(state.monthPeriodStartIso);

  // 1. Resolve reporting period start (exclusive lower bound for carryover before calendarMonthStart)
  var periodStart;
  var sevenDaysMs = 7 * 24 * 60 * 60 * 1000;
  if (state.monthPeriodKey === monthKey && storedMonthStart && storedMonthStart <= calendarMonthStart) {
    periodStart = storedMonthStart;
  } else if (lastReportDate && lastReportDate < calendarMonthStart &&
      (calendarMonthStart.getTime() - lastReportDate.getTime()) <= sevenDaysMs) {
    periodStart = lastReportDate;
  } else if (ref.getDate() === 1) {
    // First day of month with no prior-month timestamp saved yet (e.g. first run after deploy)
    periodStart = oneDayAgo < calendarMonthStart ? oneDayAgo : calendarMonthStart;
  } else {
    periodStart = calendarMonthStart;
  }

  // 2. Resolve "since yesterday's report" cutoff for (+delta)
  var fortyEightHoursMs = 48 * 60 * 60 * 1000;
  var nextPrevDayReportIso = state.prevDayReportIso || "";
  var recentCutoff;
  if (lastReportDate && dateToKey(lastReportDate) < todayKey) {
    nextPrevDayReportIso = lastReportDate.toISOString();
    recentCutoff = (ref.getTime() - lastReportDate.getTime() <= fortyEightHoursMs) ? lastReportDate : oneDayAgo;
  } else if (prevDayReportDate && dateToKey(prevDayReportDate) < todayKey &&
      (ref.getTime() - prevDayReportDate.getTime() <= fortyEightHoursMs)) {
    recentCutoff = prevDayReportDate;
  } else {
    recentCutoff = oneDayAgo;
  }

  // Never include transactions older than periodStart in (+delta)
  if (recentCutoff < periodStart) recentCutoff = periodStart;

  return {
    monthKey: monthKey,
    calendarMonthStart: calendarMonthStart,
    periodStart: periodStart,
    recentCutoff: recentCutoff,
    nextState: {
      lastReportIso: ref.toISOString(),
      prevDayReportIso: nextPrevDayReportIso,
      monthPeriodKey: monthKey,
      monthPeriodStartIso: periodStart.toISOString()
    }
  };
}

/**
 * Classifies a raw notification/SMS payload by its origin channel so Rule C
 * only deduplicates notifications arriving from *different* sources.
 * Checked in order: wallet -> sms -> cibus -> other.
 */
function detectSourceKind(rawText) {
  var text = String(rawText || "").replace(/[\u200B-\u200F\u202A-\u202E\u061C]/g, " ");
  if (/••\s*[\dX]{4}/i.test(text) ||
      /^\s*עסקה\s+בסך\s+[\d.,]+\s*₪?\s+בכרטיס(?:\s|$)/i.test(text) ||
      /\bwith\b.*(?:visa|mastercard|amex|diners|ויזה|מאסטרקארד|כאל|ישראכרט|מקס)/i.test(text)) {
    return "wallet";
  }
  if (/https?:\/\/(?:www\.cal-online|isracard\.onelink|max\.co\.il)/i.test(text) ||
      /(?:תמיד\s+לשירותך|לשירותך|שמחים\s+לעזור)[,\s]+(?:כאל|ישראכרט|מקס)/i.test(text) ||
      /(?:קיבלנו[\s\S]*?בקשה\s+לעסקה|זיהינו\s+כעת\s+עסקה)/i.test(text) ||
      /^\s*(?:היי|שלום)[,\s]+[\s\S]*?(?:בכרטיס|בכרטיסך)/i.test(text)) {
    return "sms";
  }
  if (/cibus|pluxee|סיבוס|הסיבוס\s+שלך/i.test(text)) {
    return "cibus";
  }
  return "other";
}

/**
 * Extracts the original transaction amount and currency from "[Orig: ...]" /
 * "[UNCONVERTED: ...]" tags when present, or directly from rawText otherwise.
 */
function extractOriginalAmountKey(rawText) {
  var text = String(rawText || "");
  var tagMatch = text.match(/\[(?:Orig|UNCONVERTED):\s*([^\]]+)\]/i);
  var parsed = extractAmount(tagMatch ? tagMatch[1] : text);
  if (!(parsed.amount > 0)) return null;
  return { amount: parsed.amount, currency: parsed.currency };
}

function areCrossSourceAmountsCompatible_(existingAmount, existingRawText, incomingAmount, incomingRawText) {
  if (Math.abs(existingAmount - incomingAmount) < 0.01) return true;

  var origA = extractOriginalAmountKey(existingRawText);
  var origB = extractOriginalAmountKey(incomingRawText);
  if (origA && origB && origA.currency !== "ILS" &&
      origA.currency === origB.currency && Math.abs(origA.amount - origB.amount) < 0.01) {
    if (existingAmount > 0 && incomingAmount > 0) {
      if (String(existingRawText || "").indexOf("[UNCONVERTED:") > -1 ||
          String(incomingRawText || "").indexOf("[UNCONVERTED:") > -1) {
        return true;
      }
      var maxIls = Math.max(existingAmount, incomingAmount);
      if (Math.abs(existingAmount - incomingAmount) / maxIls <= 0.02) {
        return true;
      }
    }
  }
  return false;
}

function areCrossSourceMerchantsCompatible_(merchantA, merchantB) {
  if (isGenericMerchant(merchantA) || isGenericMerchant(merchantB)) return true;
  if (isMerchantMatch(merchantA, merchantB)) return true;

  var a = String(merchantA || "");
  var b = String(merchantB || "");
  var hebA = /[\u0590-\u05FF]/.test(a);
  var latA = /[A-Za-z]/.test(a);
  var hebB = /[\u0590-\u05FF]/.test(b);
  var latB = /[A-Za-z]/.test(b);
  // Allow Latin Wallet name vs Hebrew SMS name (e.g. "SUPER PHARM BORUHOV GI" vs "סופר פארם בורוכוב")
  if ((hebA && !latA && latB && !hebB) || (latA && !hebA && hebB && !latB)) {
    return true;
  }
  return false;
}

/**
 * Rule C: Detects cross-source duplicates (e.g. Google Wallet + delayed SMS / Bank Push)
 * arriving within 30 minutes from distinct notification channels.
 */
function isCrossSourceDuplicate(existingRow, incoming, diffSeconds) {
  if (!(diffSeconds < 1800)) return false;
  if (detectSourceKind(existingRow.rawText) === detectSourceKind(incoming.rawText)) return false;
  if (!areCrossSourceAmountsCompatible_(existingRow.amount, existingRow.rawText, incoming.amount, incoming.rawText)) {
    return false;
  }
  return areCrossSourceMerchantsCompatible_(existingRow.merchant, incoming.merchant);
}

/**
 * Rule D: Detects duplicate ATM / cash withdrawals for the exact same amount on the
 * same calendar day (regardless of notification delay/source), plus cross-source
 * duplicates within 2 hours across a midnight boundary.
 */
function isCashWithdrawalDuplicate(existingRow, incoming, existingDate, nowDate) {
  var existingIsCash = existingRow.category === "Cash Withdraw" || isCashWithdrawal(existingRow.rawText);
  var incomingIsCash = incoming.category === "Cash Withdraw" || isCashWithdrawal(incoming.rawText);
  if (!existingIsCash || !incomingIsCash) return false;
  if (!areCrossSourceAmountsCompatible_(existingRow.amount, existingRow.rawText, incoming.amount, incoming.rawText)) {
    return false;
  }

  var dA = existingDate instanceof Date ? existingDate : new Date(existingDate);
  var dB = nowDate instanceof Date ? nowDate : new Date(nowDate);
  if (isNaN(dA.getTime()) || isNaN(dB.getTime())) return false;

  if (dateToKey(dA) === dateToKey(dB)) return true;

  // Handle late-night withdrawal where push arrives before midnight and SMS after midnight
  var diffSeconds = Math.abs(dB.getTime() - dA.getTime()) / 1000;
  return diffSeconds < 7200 && detectSourceKind(existingRow.rawText) !== detectSourceKind(incoming.rawText);
}

/**
 * Parses geographic coordinates from MacroDroid query parameters (`location` as "lat,lng"
 * or Google Maps URL, or separate `lat` & `lng` params).
 * Returns canonical "lat,lng" (6 decimal places, never misparsed by Sheets as a number),
 * or "0,0" when missing, empty, unresolved magic text, out-of-range, or zero.
 */
function parseLocation(rawLocation, rawLat, rawLng) {
  var lat = NaN;
  var lng = NaN;

  var locStr = String(rawLocation === undefined || rawLocation === null ? "" : rawLocation).trim();
  // Ignore unresolved MacroDroid magic text like "{last_loc_latlong}" or "{lv=clean_location}"
  if (locStr && locStr.indexOf("{") === -1 && locStr.indexOf("}") === -1) {
    var m = locStr.match(/(-?\d{1,3}(?:\.\d+)?)\s*,\s*(-?\d{1,3}(?:\.\d+)?)/);
    if (m) {
      lat = Number(m[1]);
      lng = Number(m[2]);
    }
  }

  if (isNaN(lat) || isNaN(lng)) {
    var latStr = String(rawLat === undefined || rawLat === null ? "" : rawLat).trim();
    var lngStr = String(rawLng === undefined || rawLng === null ? "" : rawLng).trim();
    if (latStr && lngStr &&
        latStr.indexOf("{") === -1 && lngStr.indexOf("{") === -1 &&
        /^-?\d{1,3}(?:\.\d+)?$/.test(latStr) && /^-?\d{1,3}(?:\.\d+)?$/.test(lngStr)) {
      lat = Number(latStr);
      lng = Number(lngStr);
    }
  }

  if (isNaN(lat) || isNaN(lng) || lat < -90 || lat > 90 || lng < -180 || lng > 180) {
    return "0,0";
  }
  if (Math.abs(lat) < 1e-6 && Math.abs(lng) < 1e-6) {
    return "0,0";
  }
  return lat.toFixed(6) + "," + lng.toFixed(6);
}

/** True when a stored Location cell value is missing, blank, or placeholder "0,0". */
function isEmptyLocation(loc) {
  var s = String(loc === undefined || loc === null ? "" : loc).trim();
  return !s || s === "0,0" || s === "0.0,0.0" || s === "0.000000,0.000000";
}
