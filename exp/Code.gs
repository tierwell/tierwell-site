/**
 * Tierwell EXP - Tierwell, LLC expense tracker backend
 *
 * Its own Google Sheet (own SHEET_ID below), its own Apps Script project
 * and deployment (own /exec URL), and its own session store.
 *
 * Deploy: Extensions > Apps Script > Deploy > New deployment > Web app
 *   - Execute as: Me
 *   - Who has access: Anyone with the link
 * Then copy the /exec URL into the front end's API_URL constant.
 */

// ---------- Spreadsheet ----------
// Create a brand-new Google Sheet for Tierwell EXP and paste its ID here.
// The ID is the long string in the sheet's URL:
// https://docs.google.com/spreadsheets/d/<THIS PART>/edit
const SHEET_ID = '1UdYDk0NVa5LjLAb1dWewUD3lPQe3vQv1aEelsU6V5SA';

let _cachedSpreadsheet_ = null;
function getSpreadsheet_() {
  if (!_cachedSpreadsheet_) {
    _cachedSpreadsheet_ = SpreadsheetApp.openById(SHEET_ID);
  }
  return _cachedSpreadsheet_;
}

const EXPENSES_SHEET = 'Expenses';
const EXPENSES_HEADERS = [
  'ExpenseId', 'Date', 'Category', 'Vendor', 'Description', 'Amount',
  'PaymentMethod', 'Miles', 'MileageRate', 'ReceiptFileId', 'ReceiptFileUrl',
  'ReceiptFileName', 'Notes', 'CreatedAt', 'CreatedBy',
  // Added for Google Maps-based mileage entry. Appended at the end (never
  // inserted in the middle) so existing rows and columns never shift —
  // ensureSheet_ will add these as new columns on your existing sheet
  // automatically, the next time the app loads (no need to re-run setup).
  'StartLocation', 'EndLocation',
  // Which client or project a mileage entry was for (free text — no CRM
  // to pull a list from here, unlike the BDD EXP build this was adapted
  // from). Appended at the end for the same reason.
  'ClientName',
  // Set only on expenses that came from a recurring subscription template
  // (the manually-entered first occurrence, and every auto-generated one
  // after it) — see the Recurring Subscriptions section below. Blank for
  // every ordinary one-off expense or mileage entry.
  'RecurringTemplateId',
  // Intermediate stops on a multi-stop mileage entry (Start -> Stop 1 ->
  // Stop 2 -> ... -> End), stored as a JSON array string, e.g.
  // '["123 Main St, Boston, MA","456 Oak Ave, Cambridge, MA"]'. Blank/empty
  // array for every ordinary two-point drive. Appended at the end for the
  // same backward-compatibility reason as the other additions above.
  'Stops',
  // Duplicate-flag dismissals: a JSON array of other ExpenseIds this
  // expense has been confirmed NOT a duplicate of (see findDuplicateExpenses_
  // in index.html). Written to BOTH sides of a dismissed pair at once, so
  // whichever of the two you look at later, the dismissal still applies.
  // Blank for every expense that's never had its duplicate flag dismissed.
  // Appended at the end for the same backward-compatibility reason as the
  // other additions above.
  'DismissedDuplicateIds'
];

const EXPENSE_CATEGORIES = [
  'Mileage', 'Equipment & Supplies', 'Software & Subscriptions', 'Insurance',
  'Marketing', 'Professional Services', 'Travel & Lodging', 'Office Supplies',
  // Added to catch commonly-missed self-employed deductions. Meals is split
  // out on its own (rather than folded into Travel & Lodging or Other)
  // because only 50% of it is deductible — the Tax Summary report below
  // relies on this exact category name to apply that. Health Insurance
  // (Self-Employed) is also its own category on purpose: it isn't a
  // Schedule C business expense at all — it's deducted on Schedule 1 of the
  // personal return — so the Tax Summary carves it out by this exact name
  // rather than counting it toward the Schedule C total.
  'Continuing Education', 'Dues & Licensing', 'Phone & Internet', 'Meals',
  'Health Insurance (Self-Employed)',
  'Other'
];

const PAYMENT_METHODS = [
  'Business Debit Card', 'Business Credit Card', 'Personal (to be reimbursed)',
  'Check', 'Cash', 'Other'
];

// ---------- Purchase Orders (separate from Expenses/Mileage) ----------
const PURCHASE_ORDERS_SHEET = 'PurchaseOrders';
const PURCHASE_ORDERS_HEADERS = [
  'PoId', 'PoNumber', 'Date', 'Category', 'Vendor', 'Description', 'Amount',
  'Status', 'Notes', 'CreatedAt', 'CreatedBy',
  // Set once this PO has been recorded as an actual Expense (holds that
  // expense's ExpenseId) — lets the UI show "Recorded" and stops it from
  // being recorded twice. Appended at the end so existing rows aren't
  // shifted.
  'RecordedExpenseId'
];
// Reuses the expense categories (minus Mileage, which a PO never applies to).
const PO_CATEGORIES = EXPENSE_CATEGORIES.filter(c => c !== 'Mileage');
const PO_STATUSES = ['Open', 'Received', 'Cancelled'];

// ---------- Assets (equipment / capital purchases) ----------
// A simple purchase log for anything that's typically depreciated or
// expensed under Section 179 rather than deducted as an ordinary expense
// in the year of purchase (equipment, computers, furniture, a vehicle,
// etc). This app doesn't attempt to calculate actual depreciation
// schedules — that's genuinely complex tax law best left to your
// accountant — it just keeps a clean, receipt-backed record of what was
// bought, when, and for how much, so nothing gets missed or lost in the
// regular Expenses list.
const ASSETS_SHEET = 'Assets';
const ASSETS_HEADERS = [
  'AssetId', 'Date', 'Description', 'Category', 'Vendor', 'Cost', 'Notes',
  'ReceiptFileId', 'ReceiptFileUrl', 'ReceiptFileName', 'CreatedAt', 'CreatedBy'
];
const ASSET_CATEGORIES = [
  'Computer & Technology', 'Furniture & Fixtures',
  'Vehicle', 'Office Equipment', 'Other Equipment'
];

// ---------- Recurring Subscriptions ----------
// A subscription is entered ONCE as a normal Expense (the first occurrence,
// tagged with a RecurringTemplateId), plus one row here describing how
// often it repeats. From then on, checkRecurringExpenses (run automatically
// once a day — see installRecurringExpensesTrigger below) creates each
// future occurrence as its own Expense row on its due date, with no manual
// re-entry. Pausing, editing the amount/interval, or deleting a subscription
// here never touches Expense rows already generated — those stay put as the
// historical record.
const RECURRING_SHEET = 'RecurringSubscriptions';
const RECURRING_HEADERS = [
  'TemplateId', 'Category', 'Vendor', 'Description', 'Amount', 'PaymentMethod', 'Notes',
  // 'day' | 'week' | 'month' | 'year', repeated every IntervalCount of them
  // (e.g. month + 3 = quarterly, year + 1 = annual).
  'IntervalUnit', 'IntervalCount',
  // StartDate is the date of the first (manually-entered) occurrence, kept
  // only for reference. NextDueDate is the one date that actually drives
  // generation — advanced by one interval each time an occurrence is made.
  'StartDate', 'NextDueDate',
  // Optional — leave blank for a subscription with no known end. Once the
  // next due date would fall after EndDate, the template deactivates itself.
  'EndDate',
  'Active', 'CreatedAt', 'CreatedBy', 'LastGeneratedAt'
];

function ensureRecurringSheet_() {
  ensureSheet_(getSpreadsheet_(), RECURRING_SHEET, RECURRING_HEADERS);
}

// 'YYYY-MM-DD' -> a local-midnight Date, immune to the timezone shifting
// that `new Date('YYYY-MM-DD')` can cause (that form parses as UTC).
function parseDateOnly_(s) {
  if (!s) return null;
  const parts = String(s).split('-').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) return null;
  const d = new Date(parts[0], parts[1] - 1, parts[2]);
  return isNaN(d.getTime()) ? null : d;
}

function formatDateOnly_(d) {
  const tz = getSpreadsheet_().getSpreadsheetTimeZone();
  return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
}

// Adds `count` of `unit` to `date`. Months/years clamp to the last real day
// of the resulting month instead of rolling over (Jan 31 + 1 month lands on
// Feb 28/29, never Mar 2/3), which is what anyone billed "monthly" expects.
function addInterval_(date, unit, count) {
  const n = Math.max(1, parseInt(count, 10) || 1);
  const result = new Date(date.getTime());
  if (unit === 'day') {
    result.setDate(result.getDate() + n);
  } else if (unit === 'week') {
    result.setDate(result.getDate() + n * 7);
  } else if (unit === 'year') {
    const originalDay = date.getDate();
    result.setFullYear(result.getFullYear() + n);
    // Handles Feb 29 -> a non-leap year.
    if (result.getDate() !== originalDay) result.setDate(0);
  } else { // 'month' (default)
    const originalDay = date.getDate();
    result.setDate(1);
    result.setMonth(result.getMonth() + n);
    const daysInResultMonth = new Date(result.getFullYear(), result.getMonth() + 1, 0).getDate();
    result.setDate(Math.min(originalDay, daysInResultMonth));
  }
  return result;
}

function isActiveFlag_(v) {
  return !(v === false || v === 'FALSE' || v === 'false' || v === '');
}

function createRecurringSubscription_(data, userEmail) {
  ensureRecurringSheet_();
  const id = data.TemplateId || newId_();
  const row = Object.assign({}, data, {
    TemplateId: id,
    Active: data.Active === false ? false : true,
    CreatedAt: new Date().toISOString(),
    CreatedBy: userEmail || data.CreatedBy || ''
  });
  appendRow_(RECURRING_SHEET, RECURRING_HEADERS, row);
  return row;
}

function listRecurringSubscriptions_() {
  ensureRecurringSheet_();
  return readSheet_(RECURRING_SHEET, RECURRING_HEADERS);
}

function updateRecurringSubscription_(data) {
  if (!data || !data.TemplateId) throw new Error('Missing TemplateId');
  ensureRecurringSheet_();
  const rowIndex = findRowIndex_(RECURRING_SHEET, 'TemplateId', data.TemplateId);
  if (rowIndex === -1) throw new Error('Subscription not found');
  updateRow_(RECURRING_SHEET, RECURRING_HEADERS, rowIndex, data);
  return { updated: true, TemplateId: data.TemplateId };
}

function deleteRecurringSubscription_(templateId) {
  ensureRecurringSheet_();
  return deleteRow_(RECURRING_SHEET, 'TemplateId', templateId);
}

// The actual catch-up engine: generates every Expense row that's come due
// (possibly several at once, if a subscription went untouched a while) for
// every active template, then advances each template's NextDueDate past
// today. Safe to call as often as you like — it only ever creates
// occurrences whose due date has actually arrived.
const MAX_RECURRING_CATCHUP_PER_TEMPLATE = 36; // e.g. 3 years of monthly, per run

function generateDueRecurringExpenses_() {
  // This does a read-NextDueDate, create-expenses, write-back-NextDueDate
  // cycle per template. It's called on every single app load (the 'all'
  // action) plus once a day from the trigger, so two calls can easily
  // overlap in time (two tabs/devices open, a page reload while a slow
  // first load is still in flight, the daily trigger firing right as
  // someone opens the app). Without a lock, two overlapping calls can both
  // read the same stale NextDueDate, both decide the same occurrence is
  // due, and both create an expense for it before either writes the
  // advanced date back — producing a duplicate entry. The script lock
  // forces overlapping calls to run one at a time so that can't happen;
  // a call that can't get the lock within a few seconds just skips this
  // round rather than piling up, since the next 'all' load or tomorrow's
  // trigger will catch anything still due.
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    Logger.log('generateDueRecurringExpenses_: another run is already in progress, skipping this round.');
    return { generated: 0, skipped: true };
  }
  try {
    ensureRecurringSheet_();
    ensureSheet_(getSpreadsheet_(), EXPENSES_SHEET, EXPENSES_HEADERS);
    const templates = listRecurringSubscriptions_();
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    let generatedCount = 0;

    templates.forEach(tmpl => {
      // Each template is independent, and everything here is wrapped so one
      // template's trouble (a bad date, a sheet hiccup) can't stop the
      // others from being checked, and can't leave a half-generated
      // template stuck: NextDueDate is written back after EVERY single
      // occurrence (not just once at the end), so if something throws
      // partway through a backdated catch-up run, whatever was already
      // created is never regenerated on the next run — only what's still
      // actually due gets retried.
      try {
        if (!isActiveFlag_(tmpl.Active)) return;
        let nextDue = parseDateOnly_(tmpl.NextDueDate);
        if (!nextDue) return;
        const end = tmpl.EndDate ? parseDateOnly_(tmpl.EndDate) : null;
        let iterations = 0;

        while (nextDue && nextDue <= today && iterations < MAX_RECURRING_CATCHUP_PER_TEMPLATE) {
          if (end && nextDue > end) {
            updateRecurringSubscription_({ TemplateId: tmpl.TemplateId, Active: false });
            return;
          }
          createExpense_({
            Category: tmpl.Category,
            Date: formatDateOnly_(nextDue),
            Vendor: tmpl.Vendor,
            Description: tmpl.Description,
            Amount: tmpl.Amount,
            PaymentMethod: tmpl.PaymentMethod,
            Notes: tmpl.Notes,
            RecurringTemplateId: tmpl.TemplateId
          }, tmpl.CreatedBy);
          generatedCount++;
          iterations++;
          nextDue = addInterval_(nextDue, tmpl.IntervalUnit, tmpl.IntervalCount);
          const nowPastEnd = end && nextDue > end;
          // Persist the advance immediately, before generating the next
          // occurrence — this is the line that makes a mid-run failure safe.
          updateRecurringSubscription_({
            TemplateId: tmpl.TemplateId,
            NextDueDate: formatDateOnly_(nextDue),
            LastGeneratedAt: new Date().toISOString(),
            Active: !nowPastEnd
          });
          if (nowPastEnd) return;
        }
      } catch (err) {
        Logger.log('generateDueRecurringExpenses_: template ' + tmpl.TemplateId + ' failed: ' + err.message);
      }
    });

    return { generated: generatedCount };
  } finally {
    lock.releaseLock();
  }
}

// ---------- Recurring Subscriptions: the daily automatic trigger ----------
// checkRecurringExpenses is what actually makes this "hands-off" — Apps
// Script calls it once a day on its own, whether or not anyone has Tierwell EXP
// open. To turn it on: open Extensions > Apps Script on this project, pick
// installRecurringExpensesTrigger from the function dropdown, click Run,
// and approve the one-time permission prompt. That's it — it's a one-time
// setup step per script project, not something to redo after every code
// update, and it's safe to run again if you're ever unsure whether it's on
// (it clears any previous copy of the trigger before creating a fresh one,
// so it never doubles up).
//
// As a safety net in case a given day's trigger run is ever missed or
// fails, opening the app also runs the same catch-up check (see the 'all'
// action in doGet below) — so a due subscription never stays silently
// un-added for more than "however long until someone next opens Tierwell EXP."
const RECURRING_TRIGGER_FUNCTION = 'checkRecurringExpenses';

function checkRecurringExpenses() {
  try {
    const result = generateDueRecurringExpenses_();
    if (result.generated > 0) {
      Logger.log('checkRecurringExpenses: generated ' + result.generated + ' expense(s).');
    }
  } catch (err) {
    Logger.log('checkRecurringExpenses FAILED: ' + err.message);
    try {
      MailApp.sendEmail(
        ALLOWED_GOOGLE_EMAILS[0],
        'Tierwell EXP: recurring subscription check failed',
        'The daily recurring-subscription check in Tierwell EXP failed with this error:\n\n' + err.message +
        '\n\nNo subscription expenses were added during this run. Opening Tierwell EXP itself will still ' +
        'attempt the same catch-up check as a fallback, or you can open Extensions > Apps Script on ' +
        'the Tierwell EXP project to investigate directly.'
      );
    } catch (mailErr) { /* best-effort notification only — never block on it */ }
  }
}

// Run once from the Apps Script editor (select installRecurringExpensesTrigger
// from the function dropdown, click Run) to turn on the daily automatic
// recurring-subscription check — same pattern as setup() above. Deliberately
// named WITHOUT a trailing underscore (unlike every _-suffixed helper in this
// file) specifically so it shows up in that dropdown; the editor hides
// underscore-suffixed functions from it.
function installRecurringExpensesTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === RECURRING_TRIGGER_FUNCTION) {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger(RECURRING_TRIGGER_FUNCTION)
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .create();
  Logger.log('Installed a daily trigger (~6am, spreadsheet timezone) for ' + RECURRING_TRIGGER_FUNCTION + '.');
}

// Effective 2026-07-01, the IRS business standard mileage rate is
// $0.76/mile (up from $0.725 for the first half of 2026). This is only the
// DEFAULT offered on the mileage entry form — each saved expense stores
// its own MileageRate, so changing this later never rewrites past entries.
// Verify the current rate at irs.gov/tax-professionals/standard-mileage-rates.
const DEFAULT_MILEAGE_RATE = 0.76;

// ---------- Google Sign-In ----------
// Paste the OAuth Client ID you create in Google Cloud Console (Credentials)
// here. Must match the value used in index.html's GOOGLE_CLIENT_ID.
const GOOGLE_CLIENT_ID = "PASTE_YOUR_GOOGLE_OAUTH_CLIENT_ID_HERE";
// Only these Google account emails are allowed to sign in (lowercase).
const ALLOWED_GOOGLE_EMAILS = ["inquiries@tierwell.ai"];

// ---------- Session management ----------
// Own PropertiesService store on THIS script project, so a session here
// has no relationship to a CRM session, even for the same signed-in user.
const SESSION_DURATION_MS = 12 * 60 * 60 * 1000; // 12 hours

function getSessions_() {
  const raw = PropertiesService.getScriptProperties().getProperty('sessions');
  return raw ? JSON.parse(raw) : {};
}
function saveSessions_(sessions) {
  PropertiesService.getScriptProperties().setProperty('sessions', JSON.stringify(sessions));
}
function cleanExpiredSessions_(sessions) {
  const now = Date.now();
  Object.keys(sessions).forEach(t => {
    if (!sessions[t] || sessions[t].expires < now) delete sessions[t];
  });
  return sessions;
}
// createSession_/deleteSession_ both do a read-modify-write of the single
// 'sessions' blob above. Without a lock, two of these running in truly
// concurrent executions (e.g. two devices signing in/out on the shared
// account around the same moment) can race: exec B reads the blob before
// exec A's write lands, then exec B's write overwrites exec A's — silently
// dropping exec A's brand-new token even though exec A's browser is already
// holding it. That shows up as "signed in fine, then unauthorized on the
// very next request." LockService.getScriptLock() serializes these two
// functions against each other (across ALL executions of this script, not
// just this one) so the read-modify-write is effectively atomic.
function createSession_(email) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    throw new Error('Sign-in is busy right now — please try again in a moment.');
  }
  try {
    const token = Utilities.getUuid();
    const sessions = cleanExpiredSessions_(getSessions_());
    sessions[token] = { email: email, expires: Date.now() + SESSION_DURATION_MS };
    saveSessions_(sessions);
    return token;
  } finally {
    lock.releaseLock();
  }
}
function isValidSession_(token) {
  if (!token) return false;
  const sessions = getSessions_();
  const session = sessions[token];
  return !!(session && session.expires >= Date.now());
}
function deleteSession_(token) {
  if (!token) return { loggedOut: true };
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    // Signing out is best-effort — if we can't get the lock in time, just
    // let the token expire naturally (SESSION_DURATION_MS) rather than
    // blocking the user on the way out.
    return { loggedOut: true };
  }
  try {
    const sessions = getSessions_();
    delete sessions[token];
    saveSessions_(sessions);
    return { loggedOut: true };
  } finally {
    lock.releaseLock();
  }
}

function verifyGoogleLogin_(idToken) {
  if (!idToken) throw new Error('Missing sign-in token');

  const response = UrlFetchApp.fetch(
    'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
    { muteHttpExceptions: true }
  );
  if (response.getResponseCode() !== 200) {
    throw new Error('Could not verify sign-in - please try again');
  }

  const payload = JSON.parse(response.getContentText());

  if (payload.aud !== GOOGLE_CLIENT_ID) {
    throw new Error('Sign-in token was not issued for this app');
  }
  if (payload.email_verified !== 'true' && payload.email_verified !== true) {
    throw new Error('Google account email is not verified');
  }

  const email = String(payload.email || '').toLowerCase();
  const allowed = ALLOWED_GOOGLE_EMAILS.map(e => e.toLowerCase());
  if (allowed.indexOf(email) === -1) {
    throw new Error('That Google account is not authorized for this app');
  }

  const sessionToken = createSession_(email);
  return { email: email, name: payload.name || '', authorized: true, sessionToken: sessionToken };
}

// ---------- PO numbers (expenses only, not mileage) ----------
// Format: PO-<CATEGORY CODE>-<YYYYMMDD>-<0001>. The running sequence is a
// single counter shared across all categories (not reset daily/per-category)
// — simple and collision-free for a single small team, stored in this
// script's own Script Properties so it's independent of the CRM entirely.
const CATEGORY_CODES = {
  'Equipment & Supplies': 'EQP',
  'Software & Subscriptions': 'SW',
  'Insurance': 'INS',
  'Marketing': 'MKT',
  'Professional Services': 'PRO',
  'Travel & Lodging': 'TRV',
  'Office Supplies': 'OFC',
  'Other': 'OTH'
};

function categoryCode_(category) {
  return CATEGORY_CODES[category] || 'GEN';
}

function nextPoSequence_() {
  const props = PropertiesService.getScriptProperties();
  const next = (parseInt(props.getProperty('poSequence'), 10) || 0) + 1;
  props.setProperty('poSequence', String(next));
  return next;
}

function generatePoNumber_(category, dateStr) {
  const d = dateStr ? new Date(dateStr + 'T00:00:00') : new Date();
  const tz = getSpreadsheet_().getSpreadsheetTimeZone();
  const ymd = Utilities.formatDate(isNaN(d.getTime()) ? new Date() : d, tz, 'yyyyMMdd');
  const seq = nextPoSequence_();
  return 'PO-' + categoryCode_(category) + '-' + ymd + '-' + String(seq).padStart(4, '0');
}

// ---------- Settings (mileage rate, receipts folder) ----------
function getSettings_() {
  const props = PropertiesService.getScriptProperties();
  const irs = getIrsMileageRateInfo_();
  return {
    mileageRate: parseFloat(props.getProperty('mileageRate')) || DEFAULT_MILEAGE_RATE,
    irsMileageRate: irs.irsMileageRate,
    irsMileageRateCheckedAt: irs.irsMileageRateCheckedAt
  };
}

// ---------- IRS standard mileage rate (auto-check) ----------
// Keeps the "current IRS rate" comparison in Preferences honest without
// hand-editing a constant every time the IRS changes it — which, as of
// 2026, can now happen mid-year too (the business rate rose from 72.5c to
// 76c on July 1, 2026, a rare in-year revision). The actual IRS.gov check
// (checkIrsMileageRate_) ONLY ever runs from the weekly trigger below or
// the "Check now" button in Preferences (checkIrsMileageRateNow action) —
// never from here. getSettings_ is on the hot path of every single app
// load (doGet's main "all" action), so it only ever reads whatever's
// already cached in Script Properties — instant, no network call, so a
// slow or unreachable irs.gov can never slow down or break opening the
// app itself.
//
// Deliberately never touches DEFAULT_MILEAGE_RATE, the saved mileageRate
// setting, or any expense data — this only ever populates read-only
// fields the frontend uses to flag drift. Applying a new rate to what
// actually gets used on new mileage entries stays a manual Save in
// Preferences, by design (see the frontend's irsRateMismatch comment).
const IRS_MILEAGE_RATE_URL = 'https://www.irs.gov/tax-professionals/standard-mileage-rates';

function getIrsMileageRateInfo_() {
  const props = PropertiesService.getScriptProperties();
  try { ensureIrsMileageRateTrigger_(); } catch (e) { /* trigger setup is best-effort, never blocks a settings read — it's just one cheap property check after the first successful run */ }
  const rate = parseFloat(props.getProperty('irsMileageRate'));
  return {
    irsMileageRate: isNaN(rate) ? null : rate,
    irsMileageRateCheckedAt: props.getProperty('irsMileageRateCheckedAt') || null
  };
}

function checkIrsMileageRate_() {
  const props = PropertiesService.getScriptProperties();
  try {
    const res = UrlFetchApp.fetch(IRS_MILEAGE_RATE_URL, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('IRS page returned HTTP ' + res.getResponseCode());
    const rate = parseIrsBusinessRateFromHtml_(res.getContentText());
    if (rate === null) throw new Error("Couldn't find a business mileage rate on the page — its layout may have changed.");
    // The business rate has stayed well inside this band for decades
    // (31.5c in 1997 to 76c in 2026) — reject anything wildly outside it
    // rather than trust what's likely a mis-parse.
    if (rate < 0.20 || rate > 1.50) throw new Error('Parsed rate ' + rate + ' is outside a plausible range — ignoring.');
    props.setProperty('irsMileageRate', String(rate));
    props.setProperty('irsMileageRateCheckedAt', new Date().toISOString());
    props.deleteProperty('irsMileageRateError');
  } catch (e) {
    // Fails safe: keeps whatever was last known-good and just records
    // that the latest attempt didn't succeed, rather than ever writing a
    // guessed/garbage rate.
    props.setProperty('irsMileageRateError', String((e && e.message) || e));
    props.setProperty('irsMileageRateErrorAt', new Date().toISOString());
  }
}

// The page lists its rate history newest-period-first in a table (one row
// per effective period, with the business rate as its first data
// column) — verified against the live page in Oct 2026. Reading the
// table's first data row is more reliable than scanning the page's prose
// for "cents per mile": this year, prose-scanning could easily have
// matched the OLDER half of the mid-year-revised rate instead of the one
// actually in effect now.
function parseIrsBusinessRateFromHtml_(html) {
  const tableMatch = html.match(/<table[\s\S]*?<\/table>/i);
  const scope = tableMatch ? tableMatch[0] : html;
  const rows = scope.match(/<tr[\s\S]*?<\/tr>/gi) || [];
  for (const row of rows) {
    const cells = (row.match(/<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi) || [])
      .map(c => c.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim());
    if (cells.length < 2) continue;
    const n = parseFloat(cells[1]);
    // Skip header rows (no digits in the period label) and any row whose
    // second column isn't actually numeric.
    if (!isNaN(n) && /\d/.test(cells[0])) return Math.round(n * 10) / 1000;
  }
  // Fallback if the table didn't match the expected shape: look for the
  // page's own lead-sentence statement of the current rate instead.
  const text = html.replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ');
  const m = text.match(/Business[^.]{0,120}?(\d{2,3}(?:\.\d)?)\s*cents? per mile/i);
  return m ? Math.round(parseFloat(m[1]) * 10) / 1000 : null;
}

function ensureIrsMileageRateTrigger_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('irsMileageRateTriggerInstalled') === 'true') return;
  const already = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'checkIrsMileageRate_');
  if (!already) {
    ScriptApp.newTrigger('checkIrsMileageRate_').timeBased().everyDays(7).create();
  }
  props.setProperty('irsMileageRateTriggerInstalled', 'true');
}
function updateSettings_(data) {
  const props = PropertiesService.getScriptProperties();
  if (data && data.mileageRate !== undefined && data.mileageRate !== null && data.mileageRate !== '') {
    const rate = parseFloat(data.mileageRate);
    if (!isNaN(rate) && rate >= 0) {
      props.setProperty('mileageRate', String(rate));
    }
  }
  return getSettings_();
}

// ---------- Sheet setup ----------
function ensureSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  const existingLastCol = sheet.getLastColumn();
  const existingHeaders = existingLastCol > 0
    ? sheet.getRange(1, 1, 1, existingLastCol).getValues()[0]
    : [];
  if (existingHeaders.filter(Boolean).length === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    return;
  }
  const missing = headers.filter(h => existingHeaders.indexOf(h) === -1);
  if (missing.length > 0) {
    const startCol = existingLastCol + 1;
    sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
    sheet.getRange(1, startCol, 1, missing.length).setFontWeight('bold');
  }
}

// Run once from the Apps Script editor (select `setup`, click Run) after
// pasting in SHEET_ID, to create the Expenses tab with headers.
function setup() {
  const ss = getSpreadsheet_();
  ensureSheet_(ss, EXPENSES_SHEET, EXPENSES_HEADERS);
  ensureSheet_(ss, RECURRING_SHEET, RECURRING_HEADERS);
}

// ---------- Generic sheet CRUD ----------
function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

const DATE_ONLY_FIELDS = new Set(['Date', 'StartDate', 'NextDueDate', 'EndDate']);

function normalizeCellValue_(header, value) {
  if (value instanceof Date) {
    if (DATE_ONLY_FIELDS.has(header)) {
      const tz = getSpreadsheet_().getSpreadsheetTimeZone();
      return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
    }
    return value.toISOString();
  }
  return value;
}

function readSheet_(sheetName, headers) {
  const sheet = getSpreadsheet_().getSheetByName(sheetName);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values
    .filter(row => row.join('') !== '')
    .map(row => {
      const obj = {};
      headers.forEach((h, i) => obj[h] = normalizeCellValue_(h, row[i]));
      return obj;
    });
}

function appendRow_(sheetName, headers, dataObj) {
  const sheet = getSpreadsheet_().getSheetByName(sheetName);
  const row = headers.map(h => dataObj[h] !== undefined ? dataObj[h] : '');
  sheet.appendRow(row);
}

function updateRow_(sheetName, headers, rowIndex, data) {
  const sheet = getSpreadsheet_().getSheetByName(sheetName);
  const range = sheet.getRange(rowIndex, 1, 1, headers.length);
  const currentRow = range.getValues()[0];
  const newRow = headers.map((h, i) => data[h] !== undefined ? data[h] : currentRow[i]);
  range.setValues([newRow]);
}

function findRowIndex_(sheetName, idColumn, idValue) {
  const sheet = getSpreadsheet_().getSheetByName(sheetName);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idCol = headers.indexOf(idColumn);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, idCol + 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(idValue)) return i + 2;
  }
  return -1;
}

function deleteRow_(sheetName, idColumn, idValue) {
  const rowIndex = findRowIndex_(sheetName, idColumn, idValue);
  if (rowIndex === -1) return { deleted: false };
  getSpreadsheet_().getSheetByName(sheetName).deleteRow(rowIndex);
  return { deleted: true };
}

function newId_() {
  return Utilities.getUuid();
}

// ---------- Expenses ----------
function createExpense_(data, userEmail) {
  const id = newId_();
  const row = Object.assign({}, data, {
    ExpenseId: id,
    CreatedAt: new Date().toISOString(),
    CreatedBy: userEmail || data.CreatedBy || ''
  });
  ensureSheet_(getSpreadsheet_(), EXPENSES_SHEET, EXPENSES_HEADERS);
  appendRow_(EXPENSES_SHEET, EXPENSES_HEADERS, row);
  return row;
}

function updateExpense_(data) {
  if (!data || !data.ExpenseId) throw new Error('Missing ExpenseId');
  const rowIndex = findRowIndex_(EXPENSES_SHEET, 'ExpenseId', data.ExpenseId);
  if (rowIndex === -1) throw new Error('Expense not found');
  updateRow_(EXPENSES_SHEET, EXPENSES_HEADERS, rowIndex, data);
  return { updated: true, ExpenseId: data.ExpenseId };
}

function deleteExpense_(expenseId) {
  const row = readSheet_(EXPENSES_SHEET, EXPENSES_HEADERS).find(e => e.ExpenseId === expenseId);
  const result = deleteRow_(EXPENSES_SHEET, 'ExpenseId', expenseId);
  // Best-effort: also remove the receipt file from Drive so orphaned files
  // don't accumulate. Never blocks the delete if this fails.
  if (row && row.ReceiptFileId) {
    try { DriveApp.getFileById(row.ReceiptFileId).setTrashed(true); } catch (err) {}
  }
  return result;
}

// ---------- Purchase Orders ----------
function createPurchaseOrder_(data, userEmail) {
  const id = newId_();
  const row = Object.assign({}, data, {
    PoId: id,
    CreatedAt: new Date().toISOString(),
    CreatedBy: userEmail || data.CreatedBy || ''
  });
  ensureSheet_(getSpreadsheet_(), PURCHASE_ORDERS_SHEET, PURCHASE_ORDERS_HEADERS);
  appendRow_(PURCHASE_ORDERS_SHEET, PURCHASE_ORDERS_HEADERS, row);
  return row;
}

function updatePurchaseOrder_(data) {
  if (!data || !data.PoId) throw new Error('Missing PoId');
  const rowIndex = findRowIndex_(PURCHASE_ORDERS_SHEET, 'PoId', data.PoId);
  if (rowIndex === -1) throw new Error('Purchase order not found');
  updateRow_(PURCHASE_ORDERS_SHEET, PURCHASE_ORDERS_HEADERS, rowIndex, data);
  return { updated: true, PoId: data.PoId };
}

function deletePurchaseOrder_(poId) {
  return deleteRow_(PURCHASE_ORDERS_SHEET, 'PoId', poId);
}

// ---------- Assets ----------
function createAsset_(data, userEmail) {
  const id = newId_();
  const row = Object.assign({}, data, {
    AssetId: id,
    CreatedAt: new Date().toISOString(),
    CreatedBy: userEmail || data.CreatedBy || ''
  });
  ensureSheet_(getSpreadsheet_(), ASSETS_SHEET, ASSETS_HEADERS);
  appendRow_(ASSETS_SHEET, ASSETS_HEADERS, row);
  return row;
}

function updateAsset_(data) {
  if (!data || !data.AssetId) throw new Error('Missing AssetId');
  const rowIndex = findRowIndex_(ASSETS_SHEET, 'AssetId', data.AssetId);
  if (rowIndex === -1) throw new Error('Asset not found');
  updateRow_(ASSETS_SHEET, ASSETS_HEADERS, rowIndex, data);
  return { updated: true, AssetId: data.AssetId };
}

function deleteAsset_(assetId) {
  const row = readSheet_(ASSETS_SHEET, ASSETS_HEADERS).find(function (r) { return r.AssetId === assetId; });
  const result = deleteRow_(ASSETS_SHEET, 'AssetId', assetId);
  // Best-effort: also remove the receipt file from Drive, same as expenses.
  if (row && row.ReceiptFileId) {
    try { DriveApp.getFileById(row.ReceiptFileId).setTrashed(true); } catch (err) {}
  }
  return result;
}

// ---------- Receipts (Google Drive) ----------
const RECEIPTS_FOLDER_NAME = 'Tierwell EXP Receipts';

function getReceiptsFolder_() {
  const props = PropertiesService.getScriptProperties();
  const cachedId = props.getProperty('receiptsFolderId');
  if (cachedId) {
    try { return DriveApp.getFolderById(cachedId); } catch (err) { /* fall through and recreate */ }
  }
  const existing = DriveApp.getFoldersByName(RECEIPTS_FOLDER_NAME);
  const folder = existing.hasNext() ? existing.next() : DriveApp.createFolder(RECEIPTS_FOLDER_NAME);
  props.setProperty('receiptsFolderId', folder.getId());
  return folder;
}

// data is a base64 string (no data: prefix), sent from the browser's
// FileReader. Stored under the expense's own id so re-uploads don't collide.
function uploadReceipt_(expenseId, filename, mimeType, base64Data) {
  if (!expenseId) throw new Error('Missing ExpenseId');
  if (!base64Data) throw new Error('Missing file data');
  const bytes = Utilities.base64Decode(base64Data);
  const blob = Utilities.newBlob(bytes, mimeType || 'application/octet-stream', filename || 'receipt');
  const folder = getReceiptsFolder_();
  const safeName = expenseId + '_' + (filename || 'receipt');
  const file = folder.createFile(blob).setName(safeName);
  // Anyone with the unguessable link can view — the same trust model as the
  // app's own Apps Script URL. Keeps receipts viewable inline without
  // requiring the viewer to separately authenticate with Google.
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return {
    fileId: file.getId(),
    url: file.getUrl(),
    downloadUrl: 'https://drive.google.com/uc?export=view&id=' + file.getId(),
    name: safeName
  };
}

// ---------- Receipt scanning (Document AI Expense Parser) ----------
// Reads a receipt photo with Google's pretrained Expense Parser and hands
// back its best guess at vendor/amount/date so the mobile app's "Scan
// receipt" button can pre-fill Add Expense instead of typing it
// all in by hand. Category isn't something any Google API can know (it's
// specific to how this business organizes its own spending) — that's
// guessed client-side instead, from what category was used last time for
// the same vendor (see guessCategoryFromVendor_ in index.html).
//
// One-time setup (see the app's setup notes for the full walkthrough):
//   1. In Google Cloud Console, on the SAME project the Places API key
//      already uses, enable the "Document AI API".
//   2. Document AI console -> Create Processor -> type "Expense Parser".
//      Note its Processor ID and region (e.g. "us").
//   3. In this Apps Script project: Project Settings -> Script Properties
//      -> add DOCAI_PROJECT_ID (the GCP project ID/number), DOCAI_LOCATION
//      (the processor's region), and DOCAI_PROCESSOR_ID (from step 2).
//   4. Project Settings -> "Show appsscript.json manifest file in editor"
//      -> add the cloud-platform OAuth scope (needed so ScriptApp.getOAuthToken()
//      below is allowed to call Document AI) -> redeploy. The next run will
//      prompt for a one-time re-authorization.
const DOCAI_ENTITY_MATCHERS = {
  vendor: [/^supplier_name$/i, /supplier/i, /merchant/i, /vendor/i],
  amount: [/^total_amount$/i, /^total$/i, /grand_total/i, /^(?!.*sub)(?!.*tax)(?!.*tip).*total.*/i],
  // Google's docs don't spell out this processor's exact date field name —
  // receipt_date is the expected one, with a few fallbacks, then any
  // generic "*date*" entity as a last resort. See the Logger.log below if
  // these ever need adjusting after a real scan.
  date: [/^receipt_date$/i, /purchase_time/i, /transaction_date/i, /^date$/i, /date/i]
};

function scanReceipt_(mimeType, base64Data) {
  if (!base64Data) throw new Error('Missing image data.');
  const props = PropertiesService.getScriptProperties();
  const projectId = props.getProperty('DOCAI_PROJECT_ID');
  const location = props.getProperty('DOCAI_LOCATION') || 'us';
  const processorId = props.getProperty('DOCAI_PROCESSOR_ID');
  if (!projectId || !processorId) {
    throw new Error("Receipt scanning isn't set up yet — missing the DOCAI_PROJECT_ID/DOCAI_PROCESSOR_ID script properties.");
  }
  const url = 'https://' + location + '-documentai.googleapis.com/v1/projects/' + projectId +
    '/locations/' + location + '/processors/' + processorId + ':process';
  const resp = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: JSON.stringify({ rawDocument: { content: base64Data, mimeType: mimeType || 'image/jpeg' } }),
    muteHttpExceptions: true
  });
  const code = resp.getResponseCode();
  const body = JSON.parse(resp.getContentText() || '{}');
  if (code < 200 || code >= 300) {
    Logger.log('Document AI error %s: %s', code, resp.getContentText());
    throw new Error('Receipt scan failed' + (body.error && body.error.message ? ': ' + body.error.message : (' (HTTP ' + code + ').')));
  }
  const entities = (body.document && body.document.entities) || [];
  // Logged so the exact entity type names Document AI returns can be
  // confirmed (and DOCAI_ENTITY_MATCHERS above tuned if needed) from the
  // Apps Script execution log after a real scan.
  Logger.log('Document AI entities: %s', JSON.stringify(entities.map(function (e) {
    return { type: e.type, text: e.mentionText, confidence: e.confidence };
  })));

  function findEntity(patterns) {
    for (let i = 0; i < patterns.length; i++) {
      const re = patterns[i];
      const hit = entities.find(function (e) { return re.test(e.type || ''); });
      if (hit) return hit;
    }
    return null;
  }
  function amountFromEntity(e) {
    if (!e) return null;
    const mv = e.normalizedValue && e.normalizedValue.moneyValue;
    if (mv) {
      const units = Number(mv.units || 0), nanos = Number(mv.nanos || 0);
      return Math.round((units + nanos / 1e9) * 100) / 100;
    }
    const cleaned = String(e.mentionText || '').replace(/[^0-9.]/g, '');
    return cleaned ? Number(cleaned) : null;
  }
  function dateFromEntity(e) {
    if (!e) return null;
    const nv = e.normalizedValue;
    if (nv && nv.dateValue && nv.dateValue.year) {
      const y = nv.dateValue.year;
      const m = ('0' + (nv.dateValue.month || 1)).slice(-2);
      const d = ('0' + (nv.dateValue.day || 1)).slice(-2);
      return y + '-' + m + '-' + d;
    }
    const raw = (nv && nv.text) || e.mentionText || '';
    // Confirmed against a real scan: Document AI's plain-text fallback for
    // this processor comes through as whatever was printed on the receipt
    // (e.g. "09/15/2026", US MM/DD/YYYY) rather than already-normalized —
    // the date input needs ISO YYYY-MM-DD or it silently stays blank.
    const usMatch = raw.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
    if (usMatch) {
      const mm = ('0' + usMatch[1]).slice(-2);
      const dd = ('0' + usMatch[2]).slice(-2);
      return usMatch[3] + '-' + mm + '-' + dd;
    }
    return raw || null;
  }

  const vendorEntity = findEntity(DOCAI_ENTITY_MATCHERS.vendor);
  const amountEntity = findEntity(DOCAI_ENTITY_MATCHERS.amount);
  const dateEntity = findEntity(DOCAI_ENTITY_MATCHERS.date);
  return {
    vendor: vendorEntity ? vendorEntity.mentionText : '',
    amount: amountFromEntity(amountEntity),
    date: dateFromEntity(dateEntity),
    confidence: {
      vendor: vendorEntity ? vendorEntity.confidence : null,
      amount: amountEntity ? amountEntity.confidence : null,
      date: dateEntity ? dateEntity.confidence : null
    }
  };
}

// ---------- Web app entry points ----------
function doGet(e) {
  if (!isValidSession_(e.parameter.token)) {
    return jsonOut_({ error: 'Unauthorized - please sign in again' });
  }

  const action = (e.parameter.action || 'all');

  if (action === 'all') {
    ensureSheet_(getSpreadsheet_(), EXPENSES_SHEET, EXPENSES_HEADERS);
    ensureSheet_(getSpreadsheet_(), PURCHASE_ORDERS_SHEET, PURCHASE_ORDERS_HEADERS);
    ensureSheet_(getSpreadsheet_(), ASSETS_SHEET, ASSETS_HEADERS);
    ensureRecurringSheet_();
    // Safety net alongside the daily server-side trigger (see
    // installRecurringExpensesTrigger above): if a day's automatic run
    // ever gets missed, opening the app catches everything up right away
    // instead of silently staying behind until the next successful run.
    try { generateDueRecurringExpenses_(); } catch (err) { /* tomorrow's trigger run will retry regardless */ }
    const expenses = readSheet_(EXPENSES_SHEET, EXPENSES_HEADERS);
    const purchaseOrders = readSheet_(PURCHASE_ORDERS_SHEET, PURCHASE_ORDERS_HEADERS);
    const assets = readSheet_(ASSETS_SHEET, ASSETS_HEADERS);
    const recurringSubscriptions = listRecurringSubscriptions_();
    return jsonOut_({
      expenses: expenses,
      purchaseOrders: purchaseOrders,
      assets: assets,
      recurringSubscriptions: recurringSubscriptions,
      settings: getSettings_(),
      categories: EXPENSE_CATEGORIES,
      paymentMethods: PAYMENT_METHODS,
      poCategories: PO_CATEGORIES,
      poStatuses: PO_STATUSES,
      assetCategories: ASSET_CATEGORIES
    });
  }

  return jsonOut_({ error: 'Unknown action' });
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const action = body.action;

  if (action !== 'verifyGoogleLogin' && action !== 'logout' && !isValidSession_(body.token)) {
    return jsonOut_({ success: false, error: 'Unauthorized - please sign in again' });
  }

  let result;
  try {
    switch (action) {
      case 'verifyGoogleLogin':
        result = verifyGoogleLogin_(body.idToken);
        break;
      case 'logout':
        result = deleteSession_(body.token);
        break;
      case 'createExpense': {
        const email = isValidSession_(body.token) ? getSessions_()[body.token].email : '';
        result = createExpense_(body.data, email);
        break;
      }
      case 'updateExpense':
        result = updateExpense_(body.data);
        break;
      case 'deleteExpense':
        result = deleteExpense_(body.expenseId);
        break;
      case 'uploadReceipt':
        result = uploadReceipt_(body.expenseId, body.filename, body.mimeType, body.base64Data);
        break;
      case 'scanReceipt':
        result = scanReceipt_(body.mimeType, body.base64Data);
        break;
      case 'generatePoNumber':
        result = { poNumber: generatePoNumber_(body.category, body.date) };
        break;
      case 'createPurchaseOrder': {
        const email = isValidSession_(body.token) ? getSessions_()[body.token].email : '';
        result = createPurchaseOrder_(body.data, email);
        break;
      }
      case 'updatePurchaseOrder':
        result = updatePurchaseOrder_(body.data);
        break;
      case 'deletePurchaseOrder':
        result = deletePurchaseOrder_(body.poId);
        break;
      case 'createAsset': {
        const email = isValidSession_(body.token) ? getSessions_()[body.token].email : '';
        result = createAsset_(body.data, email);
        break;
      }
      case 'updateAsset':
        result = updateAsset_(body.data);
        break;
      case 'deleteAsset':
        result = deleteAsset_(body.assetId);
        break;
      case 'updateSettings':
        result = updateSettings_(body.data);
        break;
      case 'checkIrsMileageRateNow':
        // Manual "Check now" from Preferences — runs the same check the
        // weekly trigger does, but on demand, so a known IRS update
        // doesn't have to wait up to 8 days to show up.
        checkIrsMileageRate_();
        result = getSettings_();
        break;
      case 'createRecurringSubscription': {
        const email = isValidSession_(body.token) ? getSessions_()[body.token].email : '';
        result = createRecurringSubscription_(body.data, email);
        break;
      }
      case 'updateRecurringSubscription':
        result = updateRecurringSubscription_(body.data);
        break;
      case 'deleteRecurringSubscription':
        result = deleteRecurringSubscription_(body.templateId);
        break;
      default:
        return jsonOut_({ error: 'Unknown action: ' + action });
    }
    return jsonOut_({ success: true, result: result });
  } catch (err) {
    return jsonOut_({ success: false, error: err.message });
  }
}
