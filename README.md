# ReceiptExtractor — Automated Wallet & Credit Card Expense Tracker

An end-to-end automated personal finance pipeline for **Android + Google Sheets + Google Apps Script + Gemini AI + Telegram**.

Whenever you pay with Google Wallet or receive a bank/credit card SMS or app notification (Isracard, Cal, MAX, Cibus/Pluxee, etc.), **MacroDroid** forwards the notification to a **Google Apps Script** Web App. The script filters out promotional spam, parses the merchant and amount, converts foreign currencies to ILS, categorizes the merchant using a local sheet cache, **Gemini 3.8 Flash** (with `gemini-3.5-flash-lite` and local keyword fallbacks), deduplicates simultaneous/replayed notifications, logs the transaction to **Google Sheets**, and sends a daily **Telegram** budget report with cumulative and 30-day moving-average spending charts.

---

## Architecture

```mermaid
flowchart TD
    A["Android Phone<br/>(Google Wallet / Card Apps / Bank SMS)"] -->|"Notification or SMS Trigger"| B["MacroDroid<br/>Force Location Update + HTTP GET<br/>(?merchant=...&text=...&location=...)"]
    B -->|"HTTPS GET"| C["Google Apps Script Web App (doGet)"]
    C --> D["Log raw params to 'Debug' tab"]
    D --> E["Spam & Multi-Layer Ad Filter<br/>(findAdReason)"]
    E -->|"Promo / No Amount"| X["Return 'Ignored: ...'"]
    E -->|"Valid Transaction"| F["Parse Merchant, Amount & Location<br/>+ Live FX Conversion to ILS"]
    F --> G{"Match in 'Categories' Cache?"}
    G -->|"Hit"| I["Acquire LockService (30s)"]
    G -->|"Miss"| H["Gemini 3.8 Flash + 3.5 Flash-Lite<br/>(getGeminiCategory)"]
    H --> I
    I --> J{"Duplicate Check (Last 50 rows)<br/>Rule A: <60s | Rule B: <12h<br/>Rule C: Cross-Source <30m | Rule D: Same-Day Cash"}
    J -->|"Duplicate"| Y["Upgrade generic merchant / 0,0 location<br/>Return 'Ignored: ... Duplicate'"]
    J -->|"Unique"| K["Append to 'Transactions' (Cols A–F)<br/>+ Cache new merchant"]
    L["Daily Time Trigger"] --> M["checkAndNotify()"]
    M --> N["Read 'Dashboard' (E:G) & 24h deltas<br/>+ Build YTD & 30-Day Avg Charts"]
    N --> O["Send HTML Report + PNGs via Telegram Bot"]
```

---

## Repository Structure

| File | Purpose |
| :--- | :--- |
| [`קוד.js`](קוד.js) | Apps Script entry points (`doGet`, `onOpen`, `checkAndNotify`), `LockService` deduplication (Rules A–D), Gemini API call, currency conversion, and `Wallet Tools` repair/migration utilities (`backfillMissingLocations`, etc.). *(Named in Hebrew to match the bound Apps Script project file.)* |
| [`parsing.js`](parsing.js) | Pure parsing and validation helpers (`findAdReason`, `parseMerchant`, `extractAmount`, `parseLocation`, `parseLocaleNumber`, `isMerchantMatch`, `isCrossSourceDuplicate`, `isCashWithdrawalDuplicate`, `normalizeCategory`, `CATEGORIES`). Contains zero Apps Script calls so it runs identically in Node and Apps Script. |
| [`appsscript.json`](appsscript.json) | Apps Script manifest (`Asia/Jerusalem` timezone, V8 runtime, Web App `USER_DEPLOYING` + `ANYONE_ANONYMOUS`). |
| [`tests.js`](tests.js) | Local Node.js test suite (120 tests) that loads `parsing.js` and `קוד.js` into a mocked Apps Script `vm` context. Excluded from `clasp push` via `.claspignore`. |
| [`.clasp.json.example`](.clasp.json.example) | Template for binding [`clasp`](https://github.com/google/clasp) to your own Apps Script project. Real `.clasp.json` is gitignored. |
| [`.claspignore`](.claspignore) | Ensures only `appsscript.json`, `parsing.js`, and `קוד.js` are pushed to Apps Script. |
| [`CONTEXT.md`](CONTEXT.md) | Architectural invariants and "do not touch" safeguards for contributors. |

---

## Prerequisites

1. **Google Account** with a Google Sheet for tracking expenses.
2. **Android Phone** with [**MacroDroid**](https://play.google.com/store/apps/details?id=com.arlosoft.macrodroid) installed.
3. **Google AI Studio API Key** ([aistudio.google.com](https://aistudio.google.com/)) for Free-Tier Gemini 3.8 Flash / 3.5 Flash-Lite.
4. **Telegram Account** (to create a bot via `@BotFather` and receive daily reports).
5. *(Optional, for local development & CLI deploys)* **Node.js** and **`@google/clasp`**.

---

## Step 1: Set Up the Google Sheet ("Wallet Sheet")

Create a new Google Sheet (e.g., `Wallet`) and create the following **three tabs** with **exact** case-sensitive names:

### 1. `Transactions` tab
Row 1 headers (**Columns A–F**):

| Column | Header | Type / Notes |
| :---: | :--- | :--- |
| **A** | `Date` | Timestamp (written as a `Date` object by `doGet`). |
| **B** | `Merchant` | Cleaned merchant name extracted from the notification/SMS. |
| **C** | `Amount` | Numeric amount in **ILS** (`Number`). |
| **D** | `Category` | Expense category. Can use Google Sheets **Tables / Typed Column** dropdowns (see warning below). |
| **E** | `Raw Text` | Original notification/SMS body plus optional `[Orig: ...]` or `[UNCONVERTED: ...]` tags. |
| **F** | `Location` | Geographic coordinates `"lat,lng"` (6 decimal places, e.g., `32.085300,34.781768`) captured by MacroDroid at transaction time, or `"0,0"` when unavailable / sent by older MacroDroid clients. |

> **Upgrading an existing 5-column sheet:** Run **Wallet Tools → Backfill Missing Locations (0,0)** once to add the `Location` header in `F1` and populate `"0,0"` for all historical rows in a single batched write.

> **Important — Google Sheets Typed Columns / Tables:**
> If you convert `Transactions` into a Google Sheets **Table** with a **Dropdown (Typed Column)** on Column D (`Category`), make sure the allowed dropdown options **exactly match** `CATEGORIES` in [`parsing.js`](parsing.js) (plus `Uncategorized`):
> `Groceries`, `Restaurants`, `Transport`, `Bills`, `Clothing`, `Health`, `Entertainment`, `Home Improvement`, `Beauty`, `Vacation`, `Cash Withdraw`, `Uncategorized`.
> Never use Apps Script's legacy `DataValidationBuilder` on a Typed Column — Google Sheets will reject it.

### 2. `Categories` tab (Merchant Cache)
Row 1 headers (**Columns A–B**):

| Column | Header | Notes |
| :---: | :--- | :--- |
| **A** | `Merchant` | Cached merchant name (normalized at lookup time for quotes, dots, hyphens, branch suffixes, and 1–2 char terminal truncation). |
| **B** | `Category` | Target category name. |

- Whenever Gemini (or the deterministic keyword fallback for unmistakable Hebrew/English business-type names like `שווארמה`, `פלאפל`, `סופר-פארם`) classifies a new merchant, `doGet` appends `[merchant, category]` here (and `addToMerchantCache` upgrades any existing blank/`Uncategorized` row in-place) so future purchases skip the AI call.
- If a merchant is ever misclassified, **update both `Transactions` and `Categories`**, otherwise future transactions will keep using the cached category.

### 3. `Dashboard` tab (Used for Daily Telegram Reports)
`checkAndNotify()` specifically reads **Columns E, F, and G** starting at **Row 2** (`dashSheet.getRange(2, 5, lastRow - 1, 3)`):

| Column | Header (Row 1) | Example / Formula (Row 2+) |
| :---: | :--- | :--- |
| **A–D** | *(Free for your own KPIs)* | You can put monthly totals, charts, or notes in Columns A–D. |
| **E** | `Category` | `Groceries`, `Restaurants`, `Transport`, ... *(must match `Transactions` Column D)* |
| **F** | `Budget` | Monthly budget target in ILS (e.g., `2500`) |
| **G** | `Spent` | Current month's spend in ILS, e.g.:<br>`=SUMIFS(Transactions!$C:$C, Transactions!$D:$D, E2, Transactions!$A:$A, ">="&EOMONTH(TODAY(),-1)+1)` |

- Every named category row on `Dashboard` is shown in the Telegram report (even if both `Budget` and `Spent` are `0`); only blank or summary (`Total`) rows are skipped. If `Dashboard` `Spent` is `0`, the report automatically falls back to current-month spending from `Transactions`.
- Any category with current-month (or last-24h) transactions in `Transactions` (such as `Vacation` or `Cash Withdraw`) is automatically included in the report and `Total Spent`, even if it has not yet been added as a row on `Dashboard`.
- If there are any `"Uncategorized"` or blank-category transactions in the current month (or last 24 hours) — scanned directly from `Transactions`, even if `Dashboard` does not include an `Uncategorized` row — the report automatically includes a `⚠️ Uncategorized` summary line (with item count and 24h delta) and prepends `⚠️ ACTION REQUIRED: Uncategorized Items!`.
- Beneath `💰 Total Spent`, the report includes `📈 30-Day Avg: <value> (<delta>)` showing the current trailing 30-day daily average and its rounded change compared to yesterday's 30-day average.
- Transactions made after the previous month's final daily report automatically carry over into the new month's Telegram report totals (tracked via `REPORT_*` Script Properties) so the 1st-of-month total and `(+delta)` always reconcile.

### 4. `Debug` tab (Auto-created)
You do **not** need to create this manually. On the first incoming request, `doGet()` creates a `Debug` tab (`Date`, `Parameters`) and logs every raw webhook payload **before** any spam/amount/duplicate filters run.

---

## Step 2: Create the Telegram Bot & Find Chat IDs

1. **Create the Bot:**
   - Open Telegram and message **`@BotFather`**.
   - Send `/newbot`, choose a display name (e.g., `Wallet Tracker`) and a username ending in `bot` (e.g., `my_wallet_tracker_bot`).
   - Copy the **HTTP API Token** (looks like `1234567890:ABCdef...`). Keep this secret!
2. **Activate the Bot for Every Recipient:**
   - Every user who should receive daily reports (yourself, a partner, etc.) **must** open the new bot's link (`t.me/<your_bot_username>`) and press **Start** (`/start`). Telegram bots cannot initiate a chat with a user who hasn't started the bot.
3. **Get Each Recipient's Numeric `chat_id`:**
   - **Option A:** Send a message to your new bot, then open `https://api.telegram.org/bot<YOUR_BOT_TOKEN>/getUpdates` in a browser and read `result[0].message.chat.id`.
   - **Option B:** Message **`@userinfobot`** or **`@RawDataBot`** on Telegram and copy the numeric `Id`.
   - Combine multiple IDs as a comma-separated string, e.g., `111111111,222222222`.

---

## Step 3: Get a Gemini API Key

1. Go to [Google AI Studio](https://aistudio.google.com/) and sign in.
2. Click **Get API key → Create API key**.
3. Copy the key. Keep it secret!
4. The script runs 100% on the **Free Tier** using **`gemini-3.8-flash`** (with automatic fallback to **`gemini-3.5-flash-lite`** and the local keyword classifier `inferCategoryFromKeywords()`) without requiring paid `google_search` grounding, avoiding `429` tool-quota errors.

---

## Step 4: Deploy Google Apps Script & Configure Secrets

You can upload the script either via the browser editor or using `clasp`.

### Option A: Browser Editor (Copy & Paste)
1. Open your Google Sheet → **Extensions → Apps Script**.
2. Click **Project Settings (⚙️)** and check **"Show `appsscript.json` manifest file in editor"**.
3. Replace/create the files in the editor:
   - `appsscript.json` ← contents of [`appsscript.json`](appsscript.json)
   - `parsing.gs` ← contents of [`parsing.js`](parsing.js)
   - `Code.gs` ← contents of [`קוד.js`](קוד.js)

### Option B: CLI Deployment with `clasp` (Recommended)
1. Install `clasp` and log in:
   ```bash
   npm install -g @google/clasp
   clasp login
   ```
2. Open your Google Sheet → **Extensions → Apps Script** → **Project Settings (⚙️)** and copy the **Script ID**.
3. Copy the example config and paste your Script ID:
   ```bash
   cp .clasp.json.example .clasp.json
   ```
   Edit `.clasp.json` and replace `YOUR_GOOGLE_APPS_SCRIPT_ID` with your actual Script ID.
   > **Security:** `.clasp.json` is listed in `.gitignore` so your personal Script ID is never committed to Git.
4. Push the code:
   ```bash
   clasp push
   ```

### Configure Secrets in Script Properties (Required!)
**Never put tokens, API keys, or chat IDs in code.** Store them in Google Apps Script's encrypted-at-rest Script Properties:

1. In the Apps Script editor, click **Project Settings (⚙️)** on the left sidebar.
2. Scroll down to **Script Properties** and click **Add script property** for each of the three required keys:

| Property | Value | Example |
| :--- | :--- | :--- |
| `TELEGRAM_BOT_TOKEN` | Your bot token from `@BotFather` | `1234567890:AAH...` |
| `TELEGRAM_CHAT_IDS` | Comma-separated Telegram chat IDs | `111111111,222222222` |
| `GEMINI_API_KEY` | Your Google AI Studio API key | `AQ....` (or legacy `AIzaSy...`) |

3. Click **Save script properties**.

### Deploy as a Web App
1. In Apps Script, click **Deploy → New deployment**.
2. Click the gear icon next to "Select type" → **Web app**.
3. Configure:
   - **Description:** `MacroDroid Receipt Webhook v1`
   - **Execute as:** `Me` (`USER_DEPLOYING`)
   - **Who has access:** `Anyone` (`ANYONE_ANONYMOUS` — required because MacroDroid calls the endpoint without Google authentication cookies)
4. Click **Deploy**, authorize the requested Google permissions (Sheets + External URL requests), and **copy the Web App URL** (`https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`).

> **Crucial note on updates:** Whenever you change code later (including via `clasp push`), the live `/exec` URL remains pinned to the old deployment version until you go to **Deploy → Manage deployments → Edit (✏️) → Version: New version → Deploy**.

### Set Up the Daily Telegram Report Trigger
1. In Apps Script, open **Triggers (⏰)** on the left sidebar → **+ Add Trigger**.
2. Configure:
   - **Choose which function to run:** `checkAndNotify`
   - **Choose which deployment should run:** `Head`
   - **Select event source:** `Time-driven`
   - **Select type of time based trigger:** `Day timer`
   - **Select time of day:** e.g., `8pm to 9pm` (runs daily in `Asia/Jerusalem` timezone per `appsscript.json`)
3. Save and authorize if prompted. You can test it immediately by clicking **Run → `checkAndNotify`** in the Apps Script editor.

---

## Step 5: Configure MacroDroid on Android

To avoid missing transactions (some banks/cards don't send SMS below 50 ₪, while contactless Wallet payments may appear separately from card SMSes or app pushes), configure a single unified macro (`Wallet Backup`) that listens to **App Notifications** and **Bank/Card SMSes**, refreshes GPS coordinates, and routes everything into one `HTTP Request (GET)` action. `LockService` + deduplication Rules A–D automatically prevent double entries.

> **Backwards compatibility:** Older devices/macros that only send `merchant` and `text` (without `location`) continue to work seamlessly — the backend stores `"0,0"` in Column F.

### 1. Triggers (Red)
Add three triggers to the macro:

1. **Google Wallet Notification:**
   - **Device Events → Notification → Notification Received**
   - **Application:** `Google Wallet` (`com.google.android.apps.walletnfcrel`)
   - **Text Content:** `Excludes` → `Preparing your receipt` *(the script also rejects this server-side as a fallback)*
2. **Bank / Credit Card SMS:**
   - **SMS / Messaging → SMS Received**
   - **Select Contact:** `[Any Number]` *(cards often use alphabetical shortcodes like `Isracard`, `Cal`, `MAX`, or changing numbers)*
   - **Content:** `Contains` → **`בכרטיס`**
     > **Important:** Use **`בכרטיס`** (without the final `ך`), **NOT** `בכרטיסך`! Isracard writes `"בכרטיסך"` while Cal writes `"בכרטיס"`. Matching `"בכרטיס"` captures **both** issuers.
3. **Cibus / Pluxee & Card Apps:**
   - **Device Events → Notification → Notification Received**
   - **Applications:** `Cibus-Pluxee` (`com.sodexo.mysodexo`), `כאל` / Cal (`com.onoapps.cal4u`) *(you can also add `ישראכרט` / Isracard or `MAX` to this same trigger if you prefer app push notifications)*
   - **Text Content:** `Any Content`

### 2. Local Variables
In the macro's **Local Variables** drawer (bottom bar), create two **String** variables:
- `clean_merchant`
- `clean_text`

### 3. Actions (Blue)
Add the following **11 actions** in exact order:

1. **Set Local Variable (`clean_merchant`):** `(empty)`
2. **Set Local Variable (`clean_text`):** `(empty)`
3. **If (`Trigger Fired`):** `SMS from Any Number: Contains: בכרטיס`
   - **4. Set Local Variable (`clean_merchant`):** `{sms_number}`
   - **5. Set Local Variable (`clean_text`):** `{sms_message}`
6. **Else If (`Trigger Fired`):** `Notification Received (Google Wallet)` **OR** `Notification Received (Cibus-Pluxee, כאל)`
   - **7. Set Local Variable (`clean_merchant`):** `{not_title}`
   - **8. Set Local Variable (`clean_text`):** `{notification}`
9. **End If**
10. **Location → Force Location Update:**
    - Select **Block next actions until complete**
    - Set **Timeout (s):** `10` *(usually resolves in 1–2s via Fused Location; indoors without GPS it times out cleanly at 10s so the transaction is still sent immediately)*
11. **Web Interactions → HTTP Request (GET):**
    - **Settings tab → Request Method:** `GET`
    - **Settings tab → URL:**
      ```text
      https://script.google.com/macros/s/<YOUR_DEPLOYMENT_ID>/exec
      ```
    - **Settings tab → Follow redirects:** Enabled
    - **Settings tab → Request timeout:** `45` seconds *(allows headroom for `LockService` wait + Gemini lookup)*
    - **Query Params tab:**
      | Parameter Name | Value (MacroDroid Magic Text) | Required? |
      | :--- | :--- | :---: |
      | `merchant` | `{lv=clean_merchant}` | Yes |
      | `text` | `{lv=clean_text}` | Yes |
      | `location` | `{last_loc_latlong}` *(Magic Text: **Last known location (lat,lon)**)* | Optional *(defaults to `0,0`)* |
      *(MacroDroid automatically URL-encodes values in the `Query Params` tab so Hebrew text, `%`, `&`, `+`, and newlines don't break the request.)*

### 4. Recommended Android System Settings for Reliability
- **Battery Optimization:** Set MacroDroid to **Unrestricted** (Settings → Apps → MacroDroid → Battery → Unrestricted) so Android does not kill triggers in the background.
- **Permissions:** Grant MacroDroid:
  - **Notification Access** (Special app access)
  - **SMS** (Allow)
  - **Location:** **Allow all the time** + **Use precise location** (`ACCESS_FINE_LOCATION` + `ACCESS_BACKGROUND_LOCATION`, required so `Force Location Update` succeeds when the screen is off after an NFC tap or SMS)
  - **Allow background data usage**
- **Card App Push Notifications:** If you added `כאל` (`com.onoapps.cal4u`), make sure Android notifications are enabled for the Cal app **and** transaction push alerts are turned on inside the Cal app settings.
- **Verify:** Make a small test purchase or tap **Test action** on `HTTP Request (GET)` in MacroDroid, then check the **`Debug`** and **`Transactions`** tabs in your Google Sheet.

Your macro should look like this:

<img src="docs/macrodroid-example.png" alt="MacroDroid Wallet Backup Macro" width="320" />

---

## AI Agent Installation & Automation Playbook

This section is written as a deterministic, machine-actionable specification so an AI agent (coding assistant or Android ADB agent) can deploy the entire pipeline and configure MacroDroid end-to-end without guesswork.

### 1. Backend Deployment Checklist (CLI)
1. **Verify local code & tests:**
   ```bash
   node tests.js
   ```
   Expected: `0 Failed` (`120 Passed, 0 Failed`).
2. **Bind Google Apps Script via `clasp`:**
   - Copy `.clasp.json.example` → `.clasp.json` and fill `"scriptId"` with the bound Google Sheet's Apps Script ID (never commit `.clasp.json`).
   - Verify `.claspignore` excludes `tests.js` and `README.md` so only `appsscript.json`, `parsing.js`, and `קוד.js` are pushed.
3. **Push & deploy Web App:**
   - Initial deploy: `clasp push --force && clasp deploy -d "Initial deploy"` (record `<DEPLOYMENT_ID>`).
   - Subsequent updates (preserves the same `/exec` URL in MacroDroid):
     ```bash
     clasp push --force
     clasp deploy -i <DEPLOYMENT_ID> -d "<short change description>"
     ```
4. **Configure required Apps Script `Script Properties`** (Apps Script UI → Project Settings → Script Properties):
   - `TELEGRAM_BOT_TOKEN` — Telegram Bot HTTP API token
   - `TELEGRAM_CHAT_IDS` — comma-separated numeric chat IDs
   - `GEMINI_API_KEY` — Google AI Studio API key
5. **Create Google Sheet tabs & headers** (case-sensitive names):
   - `Transactions`: Row 1 = `["Date", "Merchant", "Amount", "Category", "Raw Text", "Location"]` (if upgrading an existing sheet, run `backfillMissingLocations` from `Wallet Tools`).
   - `Categories`: Row 1 = `["Merchant", "Category"]`.
   - `Dashboard`: Columns `E:G` starting Row 2 = `[Category, Budget, Spent]`.
   - `Debug`: auto-created on first webhook hit.
6. **Create daily Apps Script trigger:** Time-driven → Day timer → function `checkAndNotify` (Deployment: `Head`).

### 2. Webhook API Contract (`doGet`)
- **Endpoint:** `GET https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec`
- **Query Parameters:**
  - `merchant` *(string, optional, defaults to `"SMS"`)* — Notification title (`{not_title}`) or SMS sender (`{sms_number}`).
  - `text` *(string, required)* — Notification body (`{notification}`) or SMS message (`{sms_message}`).
  - `location` *(string, optional)* — `"lat,lng"` (e.g., `32.085300,34.781768`) or Google Maps URL containing `lat,lng`. Also accepts `loc`, or separate `lat` + `lng`/`lon`. Missing, empty, unresolved `{...}` magic text, or invalid values default to `"0,0"`.
- **Expected plain-text responses:**
  - `Success` — saved to `Transactions` (6 columns: `Date, Merchant, Amount, Category, Raw Text, Location`).
  - `Ignored: Temporary` / `Ignored: Ad` / `Ignored: SMS Ad` / `Ignored: No Amount` — filtered before save.
  - `Ignored: Rapid Duplicate` / `Ignored: Ghost Replay` / `Ignored: Cross-Source Duplicate` / `Ignored: Duplicate Cash Withdrawal` — deduplicated (and upgrades generic merchant / `"0,0"` location in-place when richer data arrives).
  - `Error: Busy, retry later` — `LockService` timeout (30s).

### 3. Machine-Readable MacroDroid Specification (`Wallet Backup`)
When configuring MacroDroid (either manually or via ADB UI automation):

```yaml
macro_name: Wallet Backup
enabled: true
local_variables:
  - { name: clean_merchant, type: String }
  - { name: clean_text, type: String }
triggers:
  - type: NotificationTrigger # Event: Notification Received
    packages: [com.google.android.apps.walletnfcrel] # Google Wallet
    text_filter: { mode: excludes, value: "Preparing your receipt", ignore_case: true }
  - type: IncomingSMSTrigger # Contact: Any Number
    content_filter: { mode: contains, value: "בכרטיס", ignore_case: true }
  - type: NotificationTrigger # Event: Notification Received
    packages:
      - com.sodexo.mysodexo # Cibus-Pluxee
      - com.onoapps.cal4u   # כאל (Cal)
    text_filter: { mode: any }
actions:
  - SetLocalVariable: { var: clean_merchant, value: "" }
  - SetLocalVariable: { var: clean_text, value: "" }
  - If: { constraint: TriggerFired, trigger: IncomingSMSTrigger }
  -   SetLocalVariable: { var: clean_merchant, value: "{sms_number}" }
  -   SetLocalVariable: { var: clean_text, value: "{sms_message}" }
  - ElseIf: { logic: OR, constraints: [TriggerFired(WalletTrigger), TriggerFired(CibusCalTrigger)] }
  -   SetLocalVariable: { var: clean_merchant, value: "{not_title}" }
  -   SetLocalVariable: { var: clean_text, value: "{notification}" }
  - EndIf
  - ForceLocationUpdate: { block_next_actions: true, timeout_seconds: 10 }
  - HttpRequest:
      method: GET
      url: "https://script.google.com/macros/s/<YOUR_DEPLOYMENT_ID>/exec"
      follow_redirects: true
      timeout_seconds: 45
      query_params:
        - { name: merchant, value: "{lv=clean_merchant}" }
        - { name: text, value: "{lv=clean_text}" }
        - { name: location, value: "{last_loc_latlong}" }
constraints: []
```

### 4. ADB Automation Notes for AI Agents (Android USB Debugging)
If an AI agent is configuring MacroDroid directly on a connected Android device via `adb`:
- **Inspect existing macros read-only:** MacroDroid saves plain JSON backups at `/sdcard/Android/data/com.arlosoft.macrodroid/files/MacroDroid/AutoBackup/*.mdr`. Pull the newest `.mdr` to inspect exact macro names, trigger `m_SIGUID`s, and actions before touching the UI.
- **Preserve `m_SIGUID` on edits:** MacroDroid's `ElseIf` (`TriggerThatInvokedConstraint`) binds to triggers by `m_siGuidThatInvoked`. Adding a new payment app (like `com.onoapps.cal4u`) into an *existing* `NotificationTrigger` automatically updates `ElseIf` without editing Actions.
- **Never guess tap coordinates:** Launch `am start -n com.arlosoft.macrodroid/.homescreen.NewHomeScreenActivity`, dump UI via `adb shell uiautomator dump /sdcard/ui.xml`, parse `bounds="[x1,y1][x2,y2]"` locally, and tap exact centers. Always delete temporary files from `/sdcard/` afterward.
- **Hebrew input & soft keyboard pitfalls:** `adb shell input text` drops non-ASCII characters (including Hebrew like `כאל` or `בכרטיס`). In MacroDroid's app picker, scroll down past `Z` to find Hebrew app names (or verify `com.onoapps.cal4u` under `app_package`), and dismiss the soft keyboard with `adb shell input keyevent 111` (Escape) before tapping lower-half rows so taps don't hit keyboard keys.
- **Runtime permissions on OEM ROMs (ColorOS / OxygenOS / Realme / MIUI):** `adb shell pm grant` often throws `SecurityException: GRANT_RUNTIME_PERMISSIONS` unless "Disable Permission Monitoring" is enabled. Instead, launch the official Settings screen (`adb shell am start -a android.settings.APPLICATION_DETAILS_SETTINGS -d package:com.arlosoft.macrodroid`), navigate to **Permissions → Location**, select **Allow all the time** + **Precise**, and verify via `adb shell dumpsys package com.arlosoft.macrodroid | grep LOCATION` that `ACCESS_FINE_LOCATION`, `ACCESS_COARSE_LOCATION`, and `ACCESS_BACKGROUND_LOCATION` all report `granted=true`.
- **Privacy when capturing documentation screenshots:** Crop out the Android status bar (clock, carrier, notification icons) and redact the `<DEPLOYMENT_ID>` inside `HTTP Request (GET)` before committing any image to Git.

---

## Google Sheets Custom Menu (`Wallet Tools`)

When you open the spreadsheet, `onOpen()` adds a **`Wallet Tools`** menu with maintenance utilities:

| Menu Item | Function | What It Does |
| :--- | :--- | :--- |
| **Update Recent Categories (Last 50)** | `reprocessRecentCategories()` | Fast-path scan of the latest 50 rows of `Transactions` (newest first) using pre-normalized cache, keyword matching, up to 5 memoized Gemini calls (`25s` budget), batched writes, and a non-blocking toast notification. |
| **Update All Categories** | `reprocessCategories()` | Full-sheet scan of `Transactions` (newest first) using pre-normalized O(1)/zero-regex fuzzy cache, instant keyword matching, memoized failed AI lookups, batched writes, and a non-blocking toast (with no modal alert blocking completion). |
| **Sync & Deduplicate Categories** | `syncAndDeduplicateCategories()` | Deletes newer duplicate rows in `Categories` (keeping the oldest/canonical category) and backfills missing non-generic merchants from `Transactions`. |
| **Fix Misparsed Merchants** | `fixMisparsedMerchants()` | Cleans poisoned generic/card-mask entries from `Categories`, re-runs `parseMerchant()` on Column E (`Raw Text`) across all `Transactions` rows, recovers lost Google Wallet merchants from `Debug` (matching normalized text + timestamp), and updates/resets categories accordingly. |
| **Fix Zero Amounts** | `fixZeroAmounts()` | Re-runs `extractAmount()` on rows where `Amount` is `0` or blank. |
| **Remove SMS Ad Transactions** | `fixAdTransactions()` | Retroactively deletes rows from `Transactions` that match the live multi-layer ad filter (`findAdReason`). |
| **Fix Unconverted Foreign Transactions** | `fixUnconvertedForeignTransactions()` | Finds unconverted USD/EUR/CZK/GBP rows (including `[UNCONVERTED: ...]` rows from failed live lookups) and converts them using **historical daily exchange rates** for each row's exact date via `frankfurter.app`. |
| **Backfill Missing Locations (0,0)** | `backfillMissingLocations()` | Ensures Column F has header `Location` and backfills every historical `Transactions` row with a blank Location cell to `"0,0"` in a single batched write (preserving any existing coordinates). |

---

## Local Development & Testing

All pure parsing logic is shared between Google Apps Script and Node.js.

```bash
node tests.js
```

`tests.js` loads `parsing.js` and `קוד.js` into Node's `vm` with mocked Apps Script services (`SpreadsheetApp`, `LockService`, `PropertiesService`, `UrlFetchApp`, `Charts`, `ContentService`, `Utilities`) and executes **120 unit and regression tests** covering:
- Ad/promo filtering and safety words
- Israeli card SMS & App Push formats (Isracard, Cal SMS + Cal App Push, MAX, Cibus, Google Wallet)
- Locale number parsing, Unicode direction marks, and currency conversion
- Cache fuzzy matching & poisoning prevention
- Gemini JSON/grounding parsing and Script Properties validation
- `LockService` concurrency, Rules A–D deduplication (Rapid Duplicate, Ghost Replay, 30m Cross-Source, Same-Day Cash Withdrawal), Telegram HTML escaping, and Geolocation (`0,0` fallback + backfill)

You can also run `runUnitTests()` directly inside the Apps Script editor for a quick sanity check.

### Adding a New Currency
1. Add the currency token regex to `CURRENCY_PATTERNS` and its ISO code to `FOREIGN_CURRENCIES` in [`parsing.js`](parsing.js).
2. Add the same entry to `foreignCurrencies` in `fixUnconvertedForeignTransactions()` in [`קוד.js`](קוד.js).
3. Add a test case in [`tests.js`](tests.js) and run `node tests.js`.

---

## Security & Privacy Checklist

- **Secrets stay in Apps Script `Script Properties`:** `TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_IDS`, and `GEMINI_API_KEY` are never stored in source files.
- **`.clasp.json` is gitignored:** Only `.clasp.json.example` is tracked so your personal Apps Script `scriptId` stays private.
- **If a token was ever leaked in code or Git history:**
  - **Telegram:** Message `@BotFather` → `/revoke` → select your bot → paste the new token into Apps Script `Script Properties`.
  - **Gemini:** Delete/revoke the old key in [Google AI Studio](https://aistudio.google.com/) and generate a new one.

---

## Troubleshooting & FAQ (Lessons from Real Bugs)

<details>
<summary><strong>1. I switched my default card (e.g., Isracard → Cal) and transactions stopped appearing in the sheet!</strong></summary>

- **Step 1 — Check the `Debug` tab first:**
  - **Nothing in `Debug`:** MacroDroid never triggered or never sent the request.
  - **Row appears in `Debug`, missing in `Transactions`:** The script received it and rejected/misparsed it.
- **Root Cause & Fix:** Isracard SMS messages write `"בכרטיסך"`, whereas Cal writes `"בכרטיס"`.
  - In **MacroDroid**, change your SMS content filter from `"בכרטיסך"` to **`"בכרטיס"`** (substring match captures both!).
  - Make sure SMS transaction alerts are enabled with the new card issuer and that the new card's Android app is checked in your MacroDroid Notification trigger.
  - Ensure you have pushed the latest [`parsing.js`](parsing.js) (which detects `"בכרטיס"` in `parseMerchant` and checks `בכרטיס <4 digits>` / `בכרטיסך` in `TX_KEYWORDS`) and created a **new Web App deployment version**.

</details>

<details>
<summary><strong>2. Gemini categorized a local business literally and got it completely wrong (e.g., <code>KOKPIT 67</code> → <code>Transport</code> instead of <code>Restaurants</code>).</strong></summary>

- **Root Cause:** Without web search, LLMs guess from the literal English word (*"Cockpit"* → aviation → `Transport`) instead of recognizing transliterated Israeli businesses (`KOKPIT 67` = *קוקפיט 67*, a cocktail bar/pub in Givatayim). Worse, the wrong category gets saved to the `Categories` cache tab, so every future visit repeats the mistake!
- **How It Was Fixed:**
  - `getGeminiCategory()` now uses **`gemini-3.8-flash`** (with `gemini-3.5-flash-lite` and local keyword fallbacks) without requiring paid `google_search` grounding (so Free-Tier keys never hit `429` tool-quota errors), and explicitly instructs the model on Israeli transliteration rules (e.g., `KOKPIT 67` → `קוקפיט 67`) and all 11 categories (`Beauty`, `Vacation`, etc.).
  - `normalizeCategory()` handles search/markdown formatting, category aliases (`Barbershop` → `Beauty`), singular forms (`Restaurant`), and multi-line responses.
- **What You Must Do When Fixing a Misclassification:** Fix the category in **both** the `Transactions` tab **and** the `Categories` cache tab (or delete the row in `Categories`).

</details>

<details>
<summary><strong>3. Duplicate transactions appear when MacroDroid fires from both Google Wallet and SMS, or old notifications replay hours later.</strong></summary>

- **Root Cause:**
  1. MacroDroid fires multiple webhooks within milliseconds of a purchase (concurrency race condition).
  2. Android Notification Grouping occasionally replays old notifications hours later ("Ghost Replay").
- **How It Was Fixed:**
  - `doGet` acquires `LockService.getScriptLock().waitLock(30000)` before scanning the last 50 rows and writing. (Gemini AI calls happen *before* the lock so slow API calls don't cause lock timeouts.)
  - **Rule A (Rapid Duplicate):** Drops any transaction with the same amount (`< 0.01` diff) arriving within **60 seconds**.
  - **Rule B (Ghost Replay):** Drops any transaction with the same amount and **identical `Raw Text`** arriving within **12 hours** (`43200` seconds).
  - **Rule C (Cross-Source Duplicate):** Drops any transaction from a **different** notification channel (e.g., Google Wallet / Cal App Push vs delayed SMS) with a matching amount (or matching foreign `[Orig:]` amount within 2%) and compatible merchant (including English Wallet vs Hebrew SMS) arriving within **30 minutes** (`1800` seconds).
  - **Rule D (Same-Day Cash Withdrawal Duplicate):** Drops duplicate `Cash Withdraw` notifications for the exact same amount on the **same calendar day** (plus cross-source duplicates within 2 hours across midnight).
  - Whenever Rule A/C/D drops a duplicate that carries a better merchant name or real coordinates (replacing `"0,0"`), it upgrades the existing row in-place.

</details>

<details>
<summary><strong>4. Amounts are saved as <code>0</code>, rejected as <code>No Amount</code>, or extract the card's last 4 digits (e.g., <code>1234</code>).</strong></summary>

- **Root Cause:** Israeli bank SMS messages inject invisible Unicode bidirectional control marks (`\u200F` RLM, `\u202A` LRE, etc.) around numbers and currency symbols, breaking standard regexes. Naive fallback regexes also match card digits (`בכרטיס 1234`).
- **How It Was Fixed:**
  - `extractAmount()` strips `[\u200B-\u200F\u202A-\u202E\u061C]` before matching.
  - Two-level extraction requires either an explicit amount keyword (`בסך`, `על סך`, `חוייב ב`, `Amount`, `Sum`, `Total`) or a currency symbol/code (`₪`, `USD`, etc.) — **never** falling back to bare numbers.
  - Run **Wallet Tools → Fix Zero Amounts** (`fixZeroAmounts`) to repair historical rows.

</details>

<details>
<summary><strong>5. Promotional / spam SMS messages are logged as transactions (e.g., 10,000 ₪ credit-card promo), OR legitimate merchants like <code>Costco Wholesale</code> get blocked as ads.</strong></summary>

- **Root Cause:**
  - Promo SMSes contain numbers and shekel signs (e.g., `"ב-₪599 בלבד במקום ₪1,490"`, `"כפוף לרכישות בסך 10,000 ₪"`, `"YUMMI 28.2.26"`).
  - Credit card marketing SMSes often contain `"בכרטיסי"` (`"רק בכרטיסי אמריקן אקספרס"`), which previously matched `"בכרטיס"` in `TX_SAFETY_WORDS` and bypassed the ad keyword blocklist!
  - Naive substring matching on `"sale"` falsely blocked `"Wholesale"`.
- **How It Was Fixed:**
  - **Layer 0 (`HARD_AD_PATTERNS` & `MONTHLY_SUMMARY_PATTERNS`):** Unambiguous unsubscribe footers (`"להסרה מרשימת התפוצה"`, `"יש לשלוח הסר"`), mandatory loan/credit disclaimers (`"אי־עמידה בפירעון"`, `"לתקנון המבצע"`, `"למצטרפים חדשים"`), and credit-card monthly billing summary alerts (`"הסכום החודשי לחיוב"`, `"פירוט החיובים"`) are always rejected and **cannot** be bypassed by safety words.
  - **Layer 1 (`findAdReason`):** Hebrew promo keywords (`הנחה`, `מבצע`, `הטבות`, `תקנון`, `מצטרפים`, `במקום`, `בלבד`, `להסרה`, `מועדון`, etc.) + **word-boundary** English regex (`\b(?:sales?|promo\w*|discounts?)\b` — so `"Wholesale"` is safe). `TX_SAFETY_WORDS` only allows real charge/approval verbs (`חוייב`, `אושרה`, `עסקה`, `שולם`, `paid`, etc. — **never** bare `"בכרטיס"`).
  - **Layer 2:** SMS messages with zero transaction keywords (`TX_KEYWORDS`) are rejected as `Ignored: SMS Ad`.
  - Run **Wallet Tools → Remove SMS Ad Transactions** (`fixAdTransactions`) to clean up past spam rows.

</details>

<details>
<summary><strong>6. Merchant name becomes the card label (<code>"כרטיס Mastercard Corporate Gold ••1234"</code>), falls back to the sender (<code>"Cal"</code>), becomes a date (<code>"תאריך 01/10"</code>), or gets cut off at acronym dots (<code>"אי"</code>, <code>"קיי"</code>).</strong></summary>

- **Root Cause:**
  - Google Wallet Hebrew notifications send the real merchant in `merchant` while `text` reads `"עסקה בסך 15.00 ₪ בכרטיס Mastercard Corporate Gold ••1234"`. Because `text` contains `"בכרטיס"`, `parseMerchant()` previously treated it as a bank SMS and overwrote the merchant via Attempt 3 (`"בסך ... ב..."`) with `"כרטיס Mastercard..."`!
  - Cal online/phone transaction SMSes span multiple lines with construct-state `"עסקת"` and no hyphen before the merchant (`"המסתיים ב 1234 בGoogle YouTube\nבסך 54.90 שח."`), causing single-line `.*` patterns to fail and fall back to the sender (`"Cal"`).
  - Earlier regexes also overwrote each other, matched dates in `"עסקה ב-14/10 בסך ..."`, or stopped at the first period `.` inside Hebrew acronyms (`אי.אם.פי.אם`, `קיי.אס.פי`).
- **How It Was Fixed:**
  - `parseMerchant()` detects Google Wallet notifications (`isWalletNotification`) so the real `rawMerchant` is preserved instead of overwritten by SMS regexes, and `isGenericMerchant()` blocks `"כרטיס ..."` / `"••1234"` strings from ever being sent to Gemini or cached.
  - For SMSes, `parseMerchant()` strips invisible Unicode marks and runs **first-match-wins** ordered patterns, starting with Cal's `המסתיים ב <4 digits> ב<Merchant>\s+בסך` multiline pattern, multiline `עסק[הת]` support, negative lookaheads skipping dates/card words, Isracard 3DS `"בסכום <amount> ב <Merchant> בכרטיסך"` support, and sentence-ending dot matching (`\.\s*(?:\r?\n|$|למידע|לשירותך)`).
  - Run **Wallet Tools → Fix Misparsed Merchants** (`fixMisparsedMerchants`) to clean poisoned card-mask entries from `Categories`, recover lost Google Wallet merchants from the `Debug` tab (matching normalized text + timestamp), and repair `Transactions` (including `"Cal"` / `"Isracard"` / `"SMS"` fallback rows), then run **Wallet Tools → Update All Categories**.

</details>

<details>
<summary><strong>7. Foreign currency amounts are mis-parsed (<code>250,00 Kč</code> → <code>25000</code>), stored as <code>NaN</code>, or unconverted when traveling.</strong></summary>

- **Root Cause:**
  - European format uses `.` for thousands and `,` for decimals (`1.234,56 EUR`, `250,00 Kč`).
  - Live exchange rate API outages or missing currency codes caused `NaN` or mislabeled `[Orig:]` tags.
- **How It Was Fixed:**
  - `parseLocaleNumber()` intelligently handles both US/IL (`1,234.56`) and EU (`1.234,56`, `250,00`) conventions.
  - `convertToILS()` verifies `rate > 0`. If live conversion fails, `doGet()` preserves the foreign amount and tags the raw text with `[UNCONVERTED: ...]` instead of `[Orig:]`.
  - Run **Wallet Tools → Fix Unconverted Foreign Transactions** (`fixUnconvertedForeignTransactions`) to convert them using historical rates for each transaction's exact date via `frankfurter.app`.

</details>

<details>
<summary><strong>8. <code>"SMS"</code> or a phone number poisoned the <code>Categories</code> cache, or Gemini returned <code>"Food"</code> / JSON instead of an allowed category.</strong></summary>

- **Root Cause:** If `parseMerchant()` fell back to `"SMS"` and that got cached, every future unparsed SMS matched `"SMS"` in `Categories`. Off-list AI strings (`"Food"`, `{"category": "groceries"}`) also broke Dashboard `SUMIFS`.
- **How It Was Fixed:**
  - `isGenericMerchant()` prevents `"SMS"`, card-issuer sender names (`"Cal"`, `"Isracard"`, `"כאל"`, `"ישראכרט"`), 1-char strings, and phone numbers from ever being sent to Gemini or cached.
  - `normalizeCategory()` enforces the strict `CATEGORIES` allowlist (defaulting anything unknown to `"Uncategorized"`).
  - Run **Wallet Tools → Sync & Deduplicate Categories** (`syncAndDeduplicateCategories`) to clean duplicates and sync missing merchants.

</details>

<details>
<summary><strong>9. <code>checkAndNotify</code> hits Google's 6-minute execution timeout, crashes on empty Dashboard, or fails to send Telegram messages with <code>&amp;</code> in category names.</strong></summary>

- **Root Cause:** Calling `Utilities.formatDate()` inside a nested loop over 365 days triggers thousands of Apps Script service calls; Telegram `parse_mode: 'HTML'` rejects unescaped `&` (e.g., `Food & Drinks`).
- **How It Was Fixed:**
  - Chart data uses an `O(N)` sliding window with lightweight `dateToKey()` string formatting.
  - `escapeHtml()` escapes `&`, `<`, `>` on category names.
  - Empty `Dashboard` sheets are handled gracefully without throwing range errors.

</details>

<details>
<summary><strong>10. I pushed new code with <code>clasp push</code>, why is MacroDroid still running the old behavior?</strong></summary>

- **Root Cause:** `clasp push` updates the `HEAD` script code, **not** an existing versioned Web App deployment (`/exec`).
- **Fix:** In Apps Script, open **Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy**. (No need to change the URL in MacroDroid as long as you edit the existing deployment rather than creating a new one.)

</details>

<details>
<summary><strong>11. <code>clasp push</code> failed or threw an error about Google Sheets Data Validation on the Category column.</strong></summary>

- **Root Cause:** Using `DataValidationBuilder` against a Google Sheets **Typed Column / Table** throws an error because Typed Columns enforce schema validation natively.
- **Fix:** Keep Column D's dropdown options configured in the Google Sheets UI and keep `CATEGORIES` in [`parsing.js`](parsing.js) in sync manually.

</details>

