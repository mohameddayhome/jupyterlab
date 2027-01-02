/**
 * CRM Console — Customer balances & collections (Dynamics 365 data)
 * Google Apps Script backend. Google Sheets is the database.
 *
 * First run: open the Apps Script editor and run `setup()` once.
 * Default login: admin / admin123  (change it from the Users page).
 */

// ───────────────────────────── Schema ─────────────────────────────
// Each field: [key, sheet header]. Headers match the Dynamics 365 export
// names so exported data can be pasted directly under them.
const SCHEMA = {
  Customers: [
    ['account', 'Customer account'], ['name', 'Name'], ['group', 'Customer group'],
    ['currency', 'Currency'], ['contactPerson', 'Contact Person'], ['phone', 'Contact Number'],
    ['email', 'Email'], ['address', 'Address'], ['city', 'City'], ['country', 'Country'],
    ['taxNo', 'Tax Number'], ['creditLimit', 'Credit Limit'], ['termsDays', 'Payment Terms Days'],
    ['collector', 'Collector'], ['status', 'Status'], ['notes', 'Notes'],
    ['createdAt', 'Created date and time'], ['updatedBy', 'Updated By'], ['updatedAt', 'Updated At']
  ],
  Transactions: [
    ['voucher', 'Voucher'], ['type', 'Transaction type'], ['account', 'Customer account'],
    ['date', 'Date'], ['description', 'Description'], ['dueDate', 'Due Date'],
    ['amountCur', 'Amount in transaction currency'], ['currency', 'Currency'],
    ['exchange', 'Exchange rate'], ['creditMST', 'Credit in local currency'],
    ['debitMST', 'Debit in local currency'], ['userAdd', 'user add'],
    ['createdById', 'created_by_user_id'], ['createdByName', 'created_by_name'],
    ['createdAt', 'created_at'], ['updatedByName', 'updated_by_name'], ['updatedAt', 'updated_at'],
    ['isDeleted', 'is_deleted'], ['postStatus', 'posting_status'], ['postedBy', 'posted_by'],
    ['postedAt', 'posted_at'], ['rowId', 'row_id'],
    // Collection receipts (added in v3): method, cheque / transfer details, collector.
    ['payMethod', 'Payment method'], ['chequeNo', 'Cheque number'], ['chequeDate', 'Cheque date'],
    ['bankName', 'Bank'], ['payRef', 'Payment reference'], ['collectedBy', 'Collected by'],
    // Lines of a customer-accounts adjustment (v12): adjustment number + line number.
    ['batchId', 'Adjustment no'], ['lineNo', 'Line no'],
    // Delivery to the customer (v13): days late are counted from here, the due date only marks the revenue period.
    ['deliveryDate', 'Delivery date'],
    // One collection receipt for several customers (v16): its lines share the voucher and this id.
    ['receiptGroup', 'Receipt group'],
    // Invoice adjustment (v18): the original invoice an increase / decrease belongs to.
    ['refInvoice', 'Original invoice'],
    // Bulk invoice upload (v19): the upload batch the invoice came from.
    ['uploadId', 'Upload no'], ['advance', 'Advance amount']
  ],
  CustomerGroups: [['groupId', 'GroupId'], ['groupName', 'GroupName']],
  Users: [
    ['userId', 'UserId'], ['username', 'Username'], ['fullName', 'Full Name'], ['email', 'Email'],
    ['passwordHash', 'PasswordHash'], ['salt', 'Salt'], ['role', 'Role'], ['pages', 'Pages'],
    ['canAdd', 'CanAdd'], ['canEdit', 'CanEdit'], ['canDelete', 'CanDelete'], ['canPost', 'CanPost'],
    ['isCollector', 'IsCollector'], ['scope', 'DataScope'], ['active', 'Active'],
    ['lastLogin', 'LastLogin'], ['createdAt', 'CreatedAt'],
    ['perms', 'Permissions'] // JSON {page: [add, edit, delete, post]} — empty = legacy global flags
  ],
  FollowUps: [
    ['id', 'FollowUpId'], ['account', 'Customer account'], ['voucher', 'Voucher'],
    ['actionDate', 'Action Date'], ['actionType', 'Action Type'], ['note', 'Note'],
    ['promiseDate', 'Promise Date'], ['promiseAmount', 'Promise Amount'], ['status', 'Status'],
    ['createdBy', 'Created By'], ['createdAt', 'Created At']
  ],
  // Links a collection receipt (payment row) to the invoices it pays.
  // Customer-accounts adjustment header; its lines live in Transactions (type Adjustment, batchId = id).
  Adjustments: [
    ['id', 'AdjustmentNo'], ['date', 'Date'], ['description', 'Description'], ['status', 'Status'], ['lines', 'Lines'],
    ['debit', 'Total Debit (local)'], ['credit', 'Total Credit (local)'], ['createdBy', 'Created By'], ['createdAt', 'Created At'],
    ['updatedBy', 'Updated By'], ['updatedAt', 'Updated At'], ['postedBy', 'Posted By'], ['postedAt', 'Posted At']
  ],
  Allocations: [
    ['id', 'AllocationId'], ['paymentRowId', 'Payment row_id'], ['paymentVoucher', 'Payment voucher'],
    ['account', 'Customer account'], ['invoiceVoucher', 'Invoice voucher'], ['amount', 'Amount (local)'],
    ['date', 'Date'], ['createdBy', 'Created By'], ['createdAt', 'Created At']
  ],
  // Messages between users + system notifications (to = usernames comma list, or ALL).
  Messages: [
    ['id', 'MessageId'], ['from', 'From'], ['to', 'To'], ['subject', 'Subject'], ['body', 'Body'], ['type', 'Type'],
    ['account', 'Customer account'], ['replyTo', 'ReplyTo'], ['createdAt', 'Created At'], ['readBy', 'ReadBy'], ['deletedBy', 'DeletedBy']
  ],
  Currencies: [['code', 'Code'], ['name', 'Name'], ['rate', 'Rate to reporting currency'], ['active', 'Active'], ['updatedAt', 'Updated At']],
  Settings: [['key', 'Key'], ['value', 'Value']],
  // Bulk invoice upload page (v19): saved Excel templates (column mapping + options) and the log of uploads.
  UploadTemplates: [['id', 'TemplateId'], ['name', 'Name'], ['mapping', 'Mapping (JSON)'], ['options', 'Options (JSON)'],
    ['updatedBy', 'Updated By'], ['updatedAt', 'Updated At']],
  InvoiceUploads: [['id', 'UploadNo'], ['date', 'Date'], ['user', 'User'], ['template', 'Template'], ['fileName', 'File'],
    ['count', 'Invoices'], ['total', 'Total (local)'], ['status', 'Status'], ['createdAt', 'Created At']]
};

const ID_FIELD = { Customers: 'account', Transactions: 'rowId', CustomerGroups: 'groupId', Users: 'userId', FollowUps: 'id', Currencies: 'code', Allocations: 'id', Messages: 'id', Adjustments: 'id', UploadTemplates: 'id', InvoiceUploads: 'id' };
const DATE_FIELDS = ['date', 'dueDate', 'createdAt', 'updatedAt', 'postedAt', 'lastLogin', 'actionDate', 'promiseDate', 'chequeDate', 'deliveryDate'];
const NUMBER_FIELDS = ['amountCur', 'exchange', 'creditMST', 'debitMST', 'creditLimit', 'termsDays', 'promiseAmount', 'rate', 'amount', 'lines', 'debit', 'credit', 'lineNo', 'count', 'total', 'advance'];
const BOOL_FIELDS = ['isDeleted', 'canAdd', 'canEdit', 'canDelete', 'canPost', 'isCollector', 'active'];

const ALL_PAGES = ['dashboard', 'customers', 'transactions', 'invupload', 'receipts', 'adjustments', 'groups', 'statement', 'balances', 'paid',
  'overdue', 'opening', 'delivery', 'credit', 'followup', 'collection', 'collections', 'performance', 'currencies', 'import', 'users'];
const PAY_METHODS = ['Cash', 'Cheque', 'Transfer'];
/** Actions that make sense on each page (permissions matrix). */
const PAGE_ACTIONS = {
  customers: ['add', 'edit', 'delete'], transactions: ['add', 'edit', 'delete', 'post', 'unpost'], receipts: ['add', 'edit', 'delete', 'post', 'unpost'],
  groups: ['add', 'edit', 'delete'], followup: ['add', 'edit', 'delete'], currencies: ['add', 'edit', 'delete'], import: ['add', 'delete'],
  adjustments: ['add', 'edit', 'delete', 'post'], invupload: ['add', 'delete', 'post', 'unpost']
};

// Which entity each page edits (used for permission checks on writes).
const ENTITY_PAGE = { Customers: 'customers', Transactions: 'transactions', CustomerGroups: 'groups', FollowUps: 'followup', Users: 'users', Currencies: 'currencies', Adjustments: 'adjustments' };

/** Must match CLIENT_VERSION in Script.html — a mismatch means Code.gs was not updated/deployed. */
const APP_VERSION = '30';
function getVersion() { return APP_VERSION; }
/** Public branding for the sign-in screen (no login needed, nothing sensitive). */
function getBranding() {
  const s = getSettings_();
  return { AppName: s.AppName || '', CompanyName: s.CompanyName || '', CompanyLogo: s.CompanyLogo || '' };
}

// Per-execution read cache: every server call re-reads the sheet once at most.
const MEMO = {};
function invalidate_() { Object.keys(MEMO).forEach(function (k) { if (k.indexOf('hdr_') !== 0) delete MEMO[k]; }); bumpCache_(); }

// ───── Cross-request table cache ─────
// Sheet reads are the slowest part of every call. Each table is kept (gzipped) in the script cache under a
// version stamp; any write from the app, or an edit typed in the sheet (onEdit), changes the stamp.
// Entries expire after 10 minutes anyway, so changes made in other ways (row deletes, other scripts) show up soon.
const CACHE_TTL = 600, CACHE_PART = 90000;
function cacheVer_() {
  if (MEMO.__ver) return MEMO.__ver;
  const c = CacheService.getScriptCache();
  let v = c.get('crm_ver');
  if (!v) { v = String(Date.now()); c.put('crm_ver', v, 21600); }
  return (MEMO.__ver = v);
}
function bumpCache_() {
  delete MEMO.__ver;
  try { CacheService.getScriptCache().put('crm_ver', Date.now() + '.' + Math.floor(Math.random() * 1e6), 21600); } catch (e) { /* cache unavailable */ }
}
function cacheGet_(name) {
  try {
    const c = CacheService.getScriptCache(), k = 'tbl_' + name + '_' + cacheVer_();
    const n = +c.get(k);
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(k + '_' + i);
    const parts = c.getAll(keys);
    let str = '';
    for (let i = 0; i < n; i++) { if (parts[keys[i]] == null) return null; str += parts[keys[i]]; }
    const blob = Utilities.newBlob(Utilities.base64Decode(str), 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'));
  } catch (e) { return null; }
}
function cachePut_(name, rows) {
  try {
    const json = Utilities.newBlob('').setDataFromString(JSON.stringify(rows), 'UTF-8');
    const str = Utilities.base64Encode(Utilities.gzip(json).getBytes());
    const n = Math.ceil(str.length / CACHE_PART) || 1;
    if (n > 80) return; // very large table: read it from the sheet
    const k = 'tbl_' + name + '_' + cacheVer_(), o = {};
    for (let i = 0; i < n; i++) o[k + '_' + i] = str.substr(i * CACHE_PART, CACHE_PART);
    o[k] = String(n);
    CacheService.getScriptCache().putAll(o, CACHE_TTL);
  } catch (e) { /* too big or cache unavailable */ }
}
/** Edits typed straight into the sheet make the app read it again. */
function onEdit() { bumpCache_(); }
/** The ↻ button: drop the cache so the next reads come from the sheet. */
function refreshData(token) { auth_(token); bumpCache_(); invalidate_(); return true; }

/** Idle minutes before a session expires (Settings → SessionMinutes, max 360). */
function sessionSeconds_() {
  const m = +getSettings_().SessionMinutes || 60;
  return Math.max(5, Math.min(m, 360)) * 60;
}
const TZ = Session.getScriptTimeZone();

// ───────────────────────────── Web app ─────────────────────────────
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('CRM Console')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('CRM')
    .addItem('Setup / repair sheets', 'setup')
    .addItem('Load demo data', 'loadDemoData')
    .addToUi();
}

// ───────────────────────────── Setup ─────────────────────────────
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = SCHEMA[name].map(function (f) { return f[1]; });
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const existing = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    const missing = headers.filter(function (h) { return existing.indexOf(h) === -1; });
    if (sh.getLastRow() === 0 || existing.join('') === '') {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else if (missing.length) {
      sh.getRange(1, existing.length + 1, 1, missing.length).setValues([missing]);
    }
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#111114').setFontColor('#fafafa');
    formatSheet_(name, sh);
  });
  // Default admin
  if (!readTable('Users').some(function (u) { return String(u.username).toLowerCase() === 'admin'; })) {
    const salt = Utilities.getUuid();
    appendRows('Users', [{
      userId: Utilities.getUuid(), username: 'admin', fullName: 'Administrator', email: '',
      passwordHash: hash_('admin123', salt), salt: salt, role: 'Admin', pages: ALL_PAGES.join(','),
      canAdd: true, canEdit: true, canDelete: true, canPost: true, isCollector: false,
      scope: 'all', active: true, createdAt: new Date()
    }]);
  }
  const settings = readTable('Settings');
  const defaults = { AppName: 'CRM Console', LocalCurrency: 'SAR', ReportCurrency: 'SAR', ConversionBasis: 'local', CompanyName: 'My Company',
    LateFallback: 'due', DeliveryTargetDays: 7,
    CompanyAddress: '', CompanyPhone: '', CompanyEmail: '', BankDetails: '', StatementNote: '', SessionMinutes: 60 };
  const toAdd = Object.keys(defaults).filter(function (k) {
    return !settings.some(function (s) { return s.key === k; });
  }).map(function (k) { return { key: k, value: defaults[k] }; });
  if (toAdd.length) appendRows('Settings', toAdd);
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  return 'Setup complete';
}

/**
 * Column formats (dates as dates, amounts as numbers) so values typed or pasted in the sheet are read correctly,
 * and a warning when someone edits the data sheets by hand (the app itself is not affected).
 */
function formatSheet_(name, sh) {
  try {
    const hm = headerMap_(sh), idx = fieldIndex_(name, hm), rows = Math.max(sh.getMaxRows() - 1, 1);
    const stamp = ['createdAt', 'updatedAt', 'postedAt', 'lastLogin'];
    Object.keys(idx).forEach(function (k) {
      const r = sh.getRange(2, idx[k] + 1, rows, 1);
      if (DATE_FIELDS.indexOf(k) > -1) r.setNumberFormat(stamp.indexOf(k) > -1 ? 'yyyy-mm-dd hh:mm' : 'yyyy-mm-dd');
      else if (['debitMST', 'creditMST', 'amountCur', 'amount', 'debit', 'credit', 'total', 'advance', 'creditLimit', 'promiseAmount'].indexOf(k) > -1) r.setNumberFormat('#,##0.##');
      else if (['voucher', 'account', 'rowId', 'paymentRowId', 'paymentVoucher', 'invoiceVoucher', 'refInvoice', 'chequeNo', 'payRef'].indexOf(k) > -1) r.setNumberFormat('@');
    });
    if (['Transactions', 'Allocations', 'Adjustments', 'Customers', 'Users'].indexOf(name) > -1 &&
        !sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) {
      sh.protect().setWarningOnly(true).setDescription('CRM data — please edit from the app');
    }
  } catch (e) { /* formatting is best effort */ }
}

// ───────────────────────────── Sheet helpers ─────────────────────────────
function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh && SCHEMA[name]) { // new tables added in later versions are created on first use
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name].map(function (f) { return f[1]; })]);
    sh.setFrozenRows(1);
  }
  if (!sh) throw new Error('Sheet "' + name + '" not found. Run setup() first.');
  if (SCHEMA[name] && !MEMO['hdr_' + name]) { // add columns introduced by newer versions
    MEMO['hdr_' + name] = true;
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const have = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
    const missing = SCHEMA[name].map(function (f) { return f[1]; }).filter(function (h) { return have.indexOf(h) === -1; });
    if (missing.length) sh.getRange(1, (have.join('') === '' ? 0 : lastCol) + 1, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function headerMap_(sh) {
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (h) { return String(h).trim(); });
  const map = {};
  headers.forEach(function (h, i) { map[h] = i; });
  return { headers: headers, map: map };
}

function fieldIndex_(name, hm) {
  const out = {};
  SCHEMA[name].forEach(function (f) { if (hm.map[f[1]] !== undefined) out[f[0]] = hm.map[f[1]]; });
  return out;
}

/** Reads a sheet into plain objects (dates → yyyy-MM-dd strings for transport). */
function readTable(name, keepDates) {
  const key = name + (keepDates ? '#d' : '');
  if (!MEMO[key]) MEMO[key] = name === 'Customers' ? mergeCustomers_(readTableRaw_(name, keepDates)) : readTableRaw_(name, keepDates);
  return MEMO[key];
}

/**
 * One customer per account everywhere in the app, even if the sheet holds repeated rows
 * (e.g. a file imported twice or into the wrong table): the first row wins and its empty
 * fields are filled from the repeats. MEMO.dupCustomers tells the UI to offer a cleanup.
 */
function mergeCustomers_(rows) {
  const byId = {}, out = [];
  let dups = 0;
  rows.forEach(function (r) {
    const id = r.account;
    if (!id) return;
    const b = byId[id];
    if (!b) { byId[id] = r; out.push(r); return; }
    dups++;
    Object.keys(r).forEach(function (k) {
      if (k !== '_row' && (b[k] === '' || b[k] === null || b[k] === undefined) && r[k] !== '' && r[k] !== null && r[k] !== undefined) b[k] = r[k];
    });
  });
  MEMO.dupCustomers = dups;
  return out;
}

function readTableRaw_(name, keepDates) {
  if (!keepDates) { const hit = cacheGet_(name); if (hit) return hit; }
  const sh = sheet_(name);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const hm = headerMap_(sh);
  const idx = fieldIndex_(name, hm);
  const values = sh.getRange(2, 1, lastRow - 1, hm.headers.length).getValues();
  const out = [];
  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    if (row.join('') === '') continue;
    const o = { _row: r + 2 };
    for (const k in idx) o[k] = normalizeValue_(k, row[idx[k]], keepDates);
    out.push(o);
  }
  if (!keepDates) cachePut_(name, out);
  return out;
}

function normalizeValue_(key, v, keepDates) {
  if (DATE_FIELDS.indexOf(key) > -1) {
    const d = toDate_(v);
    if (!d) return '';
    if (keepDates) return d;
    return Utilities.formatDate(d, TZ, (key === 'createdAt' || key === 'updatedAt' || key === 'postedAt' || key === 'lastLogin') ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  }
  if (NUMBER_FIELDS.indexOf(key) > -1) return toNum_(v);
  if (BOOL_FIELDS.indexOf(key) > -1) return toBool_(v);
  return v === null || v === undefined ? '' : String(v).trim();
}

function toDate_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? null : v;
  if (typeof v === 'number') { // Excel serial → same calendar day/time, no timezone drift
    const u = new Date(Math.round((v - 25569) * 86400) * 1000);
    return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate(), u.getUTCHours(), u.getUTCMinutes());
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  m = s.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?)?/i);
  if (m) { // D365 exports usually use M/D/YYYY
    let h = +(m[4] || 0);
    if (m[6] && /pm/i.test(m[6]) && h < 12) h += 12;
    if (m[6] && /am/i.test(m[6]) && h === 12) h = 0;
    const a = +m[1], b = +m[2];
    // DATE_ORDER: 'dmy' / 'mdy' chosen on the import page; 'auto' = month first unless the first part > 12.
    const dayFirst = DATE_ORDER === 'dmy' ? true : DATE_ORDER === 'mdy' ? false : a > 12;
    const month = dayFirst ? b : a, day = dayFirst ? a : b;
    return new Date(+m[3], month - 1, day, h, +(m[5] || 0));
  }
  const d = new Date(s);
  return isNaN(d) ? null : d;
}

let DATE_ORDER = 'auto';

function toNum_(v) {
  if (v === '' || v === null || v === undefined) return 0;
  if (typeof v === 'number') return v;
  const str = String(v).trim();
  const neg = /^\(.*\)$/.test(str); // accounting style (1,234.00)
  const n = parseFloat(str.replace(/[^\d.\-]/g, ''));
  return isNaN(n) ? 0 : (neg ? -Math.abs(n) : n);
}

function toBool_(v) {
  if (typeof v === 'boolean') return v;
  return /^(true|yes|1|y|نعم)$/i.test(String(v).trim());
}

function toSheetValue_(key, v) {
  if (DATE_FIELDS.indexOf(key) > -1) return toDate_(v) || '';
  if (NUMBER_FIELDS.indexOf(key) > -1) return v === '' || v === null || v === undefined ? '' : toNum_(v);
  if (BOOL_FIELDS.indexOf(key) > -1) return toBool_(v);
  return v === null || v === undefined ? '' : v;
}

function appendRows(name, objs) {
  if (!objs.length) return;
  invalidate_();
  const sh = sheet_(name);
  const hm = headerMap_(sh);
  const idx = fieldIndex_(name, hm);
  const rows = objs.map(function (o) {
    const row = new Array(hm.headers.length).fill('');
    for (const k in idx) if (o[k] !== undefined) row[idx[k]] = toSheetValue_(k, o[k]);
    return row;
  });
  const chunk = 5000;
  for (let i = 0; i < rows.length; i += chunk) {
    const part = rows.slice(i, i + chunk);
    sh.getRange(sh.getLastRow() + 1, 1, part.length, hm.headers.length).setValues(part);
  }
  invalidate_();
}

function findRow_(name, id) {
  const sh = sheet_(name);
  const hm = headerMap_(sh);
  const col = fieldIndex_(name, hm)[ID_FIELD[name]];
  const last = sh.getLastRow();
  if (last < 2) return -1;
  const ids = sh.getRange(2, col + 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === String(id).trim()) return i + 2;
  return -1;
}

function updateRow_(name, rowNum, patch) {
  invalidate_();
  const sh = sheet_(name);
  const hm = headerMap_(sh);
  const idx = fieldIndex_(name, hm);
  const range = sh.getRange(rowNum, 1, 1, hm.headers.length);
  const row = range.getValues()[0];
  for (const k in patch) if (idx[k] !== undefined) row[idx[k]] = toSheetValue_(k, patch[k]);
  range.setValues([row]);
  invalidate_();
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { invalidate_(); lock.releaseLock(); }
}

function getSettings_() {
  const o = {};
  readTable('Settings').forEach(function (s) { o[s.key] = s.value; });
  return o;
}

// ───────────────────────────── Auth ─────────────────────────────
function hash_(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + password, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function login(username, password) {
  const user = readTable('Users').filter(function (u) {
    return String(u.username).toLowerCase() === String(username || '').trim().toLowerCase();
  })[0];
  if (!user || !user.active || hash_(password, user.salt) !== user.passwordHash) {
    throw new Error('INVALID_LOGIN');
  }
  user.isAdmin = user.role === 'Admin';
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('sess_' + token, user.userId, sessionSeconds_());
  updateRow_('Users', user._row, { lastLogin: new Date() });
  return { token: token, user: publicUser_(user), settings: getSettings_(), lookups: lookups_(user) };
}

/** Any signed-in user changes their own password (current password required). */
function changePassword(token, current, next) {
  const user = auth_(token);
  if (hash_(String(current || ''), user.salt) !== user.passwordHash) throw new Error('WRONG_PASSWORD');
  if (String(next || '').length < 6) throw new Error('PASSWORD_SHORT');
  const salt = Utilities.getUuid();
  withLock_(function () { updateRow_('Users', user._row, { salt: salt, passwordHash: hash_(String(next), salt) }); });
  return true;
}

function logout(token) {
  CacheService.getScriptCache().remove('sess_' + token);
  return true;
}

function resume(token) {
  const user = auth_(token);
  return { token: token, user: publicUser_(user), settings: getSettings_(), lookups: lookups_(user) };
}

function auth_(token, page, noSlide) {
  const userId = token && CacheService.getScriptCache().get('sess_' + token);
  if (!userId) throw new Error('SESSION_EXPIRED');
  const user = readTable('Users').filter(function (u) { return u.userId === userId; })[0];
  if (!user || !user.active) throw new Error('SESSION_EXPIRED');
  if (!noSlide) CacheService.getScriptCache().put('sess_' + token, userId, sessionSeconds_()); // sliding idle timeout
  user.isAdmin = user.role === 'Admin';
  user.pageList = user.isAdmin ? ALL_PAGES.slice() : String(user.pages || '').split(',').map(function (p) { return p.trim(); }).filter(String);
  if (page && !user.isAdmin && user.pageList.indexOf(page) === -1) throw new Error('NO_PERMISSION');
  return user;
}

/** {page: [actions]} from the Permissions column, or null for users still on the old global flags. */
function permMap_(u) {
  if (!u.perms) return null;
  try { const m = JSON.parse(u.perms); return m && typeof m === 'object' ? m : null; } catch (e) { return null; }
}

function hasAction_(user, action, page) {
  if (user.isAdmin) return true;
  const pm = permMap_(user);
  if (pm) return !!(pm[page] && pm[page].indexOf(action) > -1);
  return !!user[{ add: 'canAdd', edit: 'canEdit', delete: 'canDelete', post: 'canPost' }[action]];
}

function requireAction_(user, action, page) {
  if (!hasAction_(user, action, page)) throw new Error('NO_PERMISSION');
}

function publicUser_(u) {
  const isAdmin = u.role === 'Admin';
  return {
    userId: u.userId, username: u.username, fullName: u.fullName, email: u.email, role: u.role,
    pages: isAdmin ? ALL_PAGES : String(u.pages || '').split(',').map(function (p) { return p.trim(); }).filter(String),
    canAdd: isAdmin || u.canAdd, canEdit: isAdmin || u.canEdit, canDelete: isAdmin || u.canDelete,
    canPost: isAdmin || u.canPost, isCollector: u.isCollector, scope: u.scope || 'all', isAdmin: isAdmin,
    perms: isAdmin ? null : permMap_(u)
  };
}

/** Customers the user is allowed to see (DataScope = own → only their collector accounts). */
function visibleCustomers_(user) {
  const all = readTable('Customers');
  if (user.isAdmin || user.scope !== 'own') return all;
  return all.filter(function (c) { return c.collector === user.username; });
}

function lookups_(user) {
  const users = readTable('Users');
  return {
    groups: readTable('CustomerGroups').map(function (g) { return { id: g.groupId, name: g.groupName }; }),
    collectors: users.filter(function (u) { return u.isCollector && u.active; })
      .map(function (u) { return { username: u.username, name: u.fullName || u.username }; }),
    customers: visibleCustomers_(user).map(function (c) { return { account: c.account, name: c.name, currency: c.currency }; }),
    currencies: readTable('Currencies').map(function (c) { return { code: String(c.code).toUpperCase(), name: c.name, rate: c.rate }; }),
    users: users.filter(function (u) { return u.active; }).map(function (u) { return { username: u.username, name: u.fullName || u.username }; }),
    payMethods: PAY_METHODS,
    dupCustomers: MEMO.dupCustomers || 0,
    transactionTypes: TX_TYPES
  };
}

function getLookups(token) { return lookups_(auth_(token)); }

// ───────────────────────────── Generic list ─────────────────────────────
/**
 * Server-side search / filter / sort / paging so big D365 tables stay fast on mobile.
 * opts: { q, filters: {field: value}, dateFrom, dateTo, sort, desc, page, pageSize }
 */
function listRecords(token, entity, opts) {
  opts = opts || {};
  const page = ENTITY_PAGE[entity];
  if (!page) throw new Error('Unknown entity');
  const user = auth_(token, opts.receipts ? 'receipts' : page);
  if (entity === 'Users' && !user.isAdmin) throw new Error('NO_PERMISSION');
  if (entity === 'Transactions') ensureRowIds_();
  let rows;
  if (entity === 'Customers') rows = visibleCustomers_(user);
  else rows = readTable(entity);

  if (entity === 'Transactions' || entity === 'FollowUps') {
    const allowed = {};
    visibleCustomers_(user).forEach(function (c) { allowed[c.account] = c; });
    rows = rows.filter(function (r) { return allowed[r.account] !== undefined; }).map(function (r0) {
      const r = Object.assign({}, r0), c = allowed[r.account];
      r.customerName = c.name; r.group = c.group; r.custCurrency = c.currency;
      return r;
    });
    if (entity === 'Transactions') {
      rows.forEach(function (r) { if (!r.postStatus) r.postStatus = 'Posted'; });
      if (!opts.showDeleted) rows = rows.filter(function (r) { return !r.isDeleted; });
      // Running customer balance (local currency, posted rows, date order).
      const byCust = {};
      rows.forEach(function (r) { if (r.postStatus !== 'Draft') (byCust[r.account] = byCust[r.account] || []).push(r); });
      Object.keys(byCust).forEach(function (a) {
        let run = 0;
        byCust[a].sort(function (x, y) {
          return x.date < y.date ? -1 : x.date > y.date ? 1 : String(x.createdAt).localeCompare(String(y.createdAt)) || String(x.voucher).localeCompare(String(y.voucher), undefined, { numeric: true });
        }).forEach(function (r) { run = round2_(run + (+r.debitMST || 0) - (+r.creditMST || 0)); r.balance = run; });
      });
    }
  }
  if (entity === 'Transactions' && opts.receipts) {
    const re = /pay|receipt|دفع|سداد|تحصيل|قبض/i;
    rows = rows.filter(function (r) { return r.payMethod || (+r.creditMST > 0 && re.test(r.type)); });
    const al = allocationsByPayment_();
    rows.forEach(function (r) {
      const list = al[r.rowId] || [];
      const adv = round2_(+r.advance || 0);
      r.allocText = list.map(function (a) { return a.invoiceVoucher + ' (' + fmtInt_(a.amount) + ')'; })
        .concat(adv > 0.5 ? ['Advance (' + fmtInt_(adv) + ')'] : []).join('، ');
      r.advance = adv > 0.005 ? adv : 0;
    });
  }
  if (opts.voucher) {
    const v = String(opts.voucher).trim().toLowerCase();
    rows = rows.filter(function (r) { return String(r.voucher).toLowerCase().indexOf(v) > -1; });
  }
  if (entity === 'Users') rows = rows.map(function (u) { const o = Object.assign({}, u); delete o.passwordHash; delete o.salt; return o; });

  const q = String(opts.q || '').trim().toLowerCase();
  if (q) rows = rows.filter(function (r) {
    for (const k in r) if (k !== '_row' && String(r[k]).toLowerCase().indexOf(q) > -1) return true;
    return false;
  });
  const filters = opts.filters || {};
  Object.keys(filters).forEach(function (k) {
    const v = filters[k];
    if (v === '' || v === null || v === undefined) return;
    rows = rows.filter(function (r) { return String(r[k]) === String(v); });
  });
  const dateKey = entity === 'FollowUps' ? 'actionDate' : 'date';
  if (opts.dateFrom) rows = rows.filter(function (r) { return r[dateKey] && r[dateKey] >= opts.dateFrom; });
  if (opts.dateTo) rows = rows.filter(function (r) { return r[dateKey] && r[dateKey] <= opts.dateTo; });

  const sortKey = opts.sort || (entity === 'Transactions' || entity === 'Adjustments' ? 'date' : entity === 'FollowUps' ? 'actionDate' : ID_FIELD[entity]);
  const desc = opts.desc !== undefined ? opts.desc : (entity === 'Transactions' || entity === 'FollowUps' || entity === 'Adjustments');
  rows.sort(function (a, b) {
    const x = a[sortKey], y = b[sortKey];
    const c = (typeof x === 'number' && typeof y === 'number') ? x - y : String(x).localeCompare(String(y), undefined, { numeric: true });
    return desc ? -c : c;
  });

  const totals = {};
  if (entity === 'Transactions') {
    totals.debit = sum_(rows, 'debitMST');
    totals.credit = sum_(rows, 'creditMST');
    totals.net = round2_(totals.debit - totals.credit);
    if (opts.receipts) {
      totals.byMethod = { Cash: 0, Cheque: 0, Transfer: 0, Other: 0 };
      rows.forEach(function (r) {
        const k = totals.byMethod[r.payMethod] !== undefined ? r.payMethod : 'Other';
        totals.byMethod[k] = round2_(totals.byMethod[k] + (+r.creditMST || 0) - (+r.debitMST || 0));
      });
    }
    totals.localCurrency = getSettings_().LocalCurrency || '';
  }
  const size = Math.min(Math.max(+opts.pageSize || 25, 5), 500);
  const total = rows.length;
  const p = Math.max(1, Math.min(+opts.page || 1, Math.ceil(total / size) || 1));
  return { rows: opts.all ? rows : rows.slice((p - 1) * size, p * size), total: total, page: p, pageSize: size, totals: totals };
}

function sum_(rows, key) {
  return round2_(rows.reduce(function (s, r) { return s + (+r[key] || 0); }, 0));
}
function round2_(n) { return Math.round(n * 100) / 100; }
/** Whole number with thousands separators, for texts built on the server. */
function fmtInt_(n) { return String(Math.round(+n || 0) || 0).replace(/\B(?=(\d{3})+(?!\d))/g, ','); }

// ───────────────────────────── Save / delete / post ─────────────────────────────
function saveRecord(token, entity, record, isNew) {
  const page = ENTITY_PAGE[entity];
  if (!page || entity === 'Adjustments') throw new Error('Unknown entity');
  const user = auth_(token, page);
  requireAction_(user, isNew ? 'add' : 'edit', page);
  return withLock_(function () {
    const now = new Date();
    const who = user.fullName || user.username;
    const rec = Object.assign({}, record);
    delete rec._row;

    if (entity === 'Customers') {
      if (!rec.account || !rec.name) throw new Error('REQUIRED_FIELDS');
      if (user.scope === 'own' && !user.isAdmin) rec.collector = user.username;
      rec.updatedBy = who; rec.updatedAt = now;
      if (isNew) {
        if (findRow_('Customers', rec.account) > -1) throw new Error('DUPLICATE_ID');
        rec.createdAt = rec.createdAt || now;
        rec.status = rec.status || 'Active';
      }
    } else if (entity === 'Transactions') {
      if (!rec.account || !rec.date) throw new Error('REQUIRED_FIELDS');
      assertCustomerVisible_(user, rec.account);
      const debit = toNum_(rec.debitMST), credit = toNum_(rec.creditMST);
      rec.amountCur = rec.amountCur !== '' && rec.amountCur !== undefined ? rec.amountCur : round2_(credit - debit);
      rec.exchange = rec.exchange || 1;
      if (isNew) {
        rec.rowId = Utilities.getUuid();
        rec.createdById = user.userId; rec.createdByName = who; rec.createdAt = now;
        rec.userAdd = rec.userAdd || user.username;
        rec.isDeleted = false;
        rec.postStatus = 'Draft';
      } else {
        const existing = getById_(entity, rec.rowId);
        if (existing.postStatus === 'Posted') throw new Error('POSTED_LOCKED');
        if ((allocationsByPayment_()[rec.rowId] || []).length) throw new Error('RECEIPT_LOCKED');
        if (existing.batchId) throw new Error('BATCH_LOCKED');
        ['createdById', 'createdByName', 'createdAt', 'userAdd', 'postStatus', 'postedBy', 'postedAt', 'isDeleted']
          .forEach(function (k) { delete rec[k]; });
      }
      rec.updatedByName = who; rec.updatedAt = now;
    } else if (entity === 'CustomerGroups') {
      if (!rec.groupId || !rec.groupName) throw new Error('REQUIRED_FIELDS');
      if (isNew && findRow_(entity, rec.groupId) > -1) throw new Error('DUPLICATE_ID');
    } else if (entity === 'FollowUps') {
      if (!rec.account) throw new Error('REQUIRED_FIELDS');
      assertCustomerVisible_(user, rec.account);
      if (isNew) { rec.id = Utilities.getUuid(); rec.createdBy = who; rec.createdAt = now; }
      rec.actionDate = rec.actionDate || now;
      rec.status = rec.status || 'Open';
    } else if (entity === 'Users') {
      if (!user.isAdmin) throw new Error('NO_PERMISSION');
      return saveUser_(rec, isNew);
    } else if (entity === 'Currencies') {
      rec.code = String(rec.code || '').trim().toUpperCase();
      if (!rec.code) throw new Error('REQUIRED_FIELDS');
      const s = getSettings_();
      if (rec.code === String(s.ReportCurrency || '').toUpperCase()) rec.rate = 1;
      if (!(toNum_(rec.rate) > 0)) throw new Error('RATE_REQUIRED');
      if (isNew && findRow_(entity, rec.code) > -1) throw new Error('DUPLICATE_ID');
      rec.active = rec.active === undefined ? true : rec.active;
      rec.updatedAt = now;
    }

    if (isNew) appendRows(entity, [rec]);
    else {
      const rowNum = findRow_(entity, rec[ID_FIELD[entity]]);
      if (rowNum < 0) throw new Error('NOT_FOUND');
      updateRow_(entity, rowNum, rec);
    }
    return true;
  });
}

function getById_(entity, id) {
  const r = readTable(entity).filter(function (x) { return String(x[ID_FIELD[entity]]) === String(id); })[0];
  if (!r) throw new Error('NOT_FOUND');
  return r;
}

function assertCustomerVisible_(user, account) {
  if (!visibleCustomers_(user).some(function (c) { return c.account === account; })) throw new Error('NO_PERMISSION');
}

function saveUser_(rec, isNew) {
  if (!rec.username) throw new Error('REQUIRED_FIELDS');
  const users = readTable('Users');
  const clash = users.some(function (u) {
    return String(u.username).toLowerCase() === String(rec.username).toLowerCase() && u.userId !== rec.userId;
  });
  if (clash) throw new Error('DUPLICATE_ID');
  if (Array.isArray(rec.pages)) rec.pages = rec.pages.join(',');
  if (rec.perms && typeof rec.perms === 'object') {
    const clean = {};
    Object.keys(rec.perms).forEach(function (pg) {
      const allowed = PAGE_ACTIONS[pg] || [];
      const acts = (rec.perms[pg] || []).filter(function (a) { return allowed.indexOf(a) > -1; });
      if (acts.length) clean[pg] = acts;
    });
    ['add', 'edit', 'delete', 'post'].forEach(function (a) {
      rec['can' + a.charAt(0).toUpperCase() + a.slice(1)] = Object.keys(clean).some(function (pg) { return clean[pg].indexOf(a) > -1; });
    });
    rec.perms = JSON.stringify(clean);
  }
  const pw = rec.password; delete rec.password;
  if (pw) { rec.salt = Utilities.getUuid(); rec.passwordHash = hash_(pw, rec.salt); }
  delete rec.lastLogin;
  if (isNew) {
    if (!pw) throw new Error('PASSWORD_REQUIRED');
    rec.userId = Utilities.getUuid(); rec.createdAt = new Date();
    appendRows('Users', [rec]);
  } else {
    const rowNum = findRow_('Users', rec.userId);
    if (rowNum < 0) throw new Error('NOT_FOUND');
    updateRow_('Users', rowNum, rec);
  }
  return true;
}

function deleteRecord(token, entity, id) {
  if (entity === 'Adjustments') return deleteAdjustment(token, id); // removes its lines too
  const page = ENTITY_PAGE[entity];
  const user = auth_(token, page);
  requireAction_(user, 'delete', page);
  return withLock_(function () {
    if (entity === 'Transactions') {
      const t = getById_(entity, id);
      assertCustomerVisible_(user, t.account);
      if (t.postStatus === 'Posted' && !user.isAdmin) throw new Error('POSTED_LOCKED');
      if (t.batchId) throw new Error('BATCH_LOCKED');
      const rows = t.receiptGroup ? readTable('Transactions').filter(function (x) { return x.receiptGroup === t.receiptGroup && !x.isDeleted; }) : [t];
      rows.forEach(function (x) {
        assertCustomerVisible_(user, x.account);
        if (x.postStatus === 'Posted' && !user.isAdmin) throw new Error('POSTED_LOCKED');
      });
      rows.forEach(function (x) { updateRow_(entity, x._row, { isDeleted: true, updatedByName: user.fullName || user.username, updatedAt: new Date() }); });
      return true;
    }
    if (entity === 'Customers') {
      assertCustomerVisible_(user, id);
      const used = readTable('Transactions').some(function (t) { return t.account === id && !t.isDeleted; });
      if (used) throw new Error('HAS_TRANSACTIONS');
    }
    if (entity === 'CustomerGroups' && readTable('Customers').some(function (c) { return c.group === id; })) {
      throw new Error('IN_USE');
    }
    if (entity === 'Users') {
      if (!user.isAdmin) throw new Error('NO_PERMISSION');
      if (id === user.userId) throw new Error('CANNOT_DELETE_SELF');
    }
    if (entity === 'Currencies' && String(id).toUpperCase() === String(getSettings_().ReportCurrency || '').toUpperCase()) {
      throw new Error('IN_USE');
    }
    const rowNum = findRow_(entity, id);
    if (rowNum < 0) throw new Error('NOT_FOUND');
    invalidate_();
    sheet_(entity).deleteRow(rowNum);
    return true;
  });
}

/** Post (ترحيل) or un-post draft transactions. Only posted rows affect balances & reports. */
/**
 * Bulk invoices from Excel (transactions page).
 * rows: [{ account, voucher, date, dueDate, deliveryDate, amount, currency, exchange, description }]
 * check = true → validate only (preview). Otherwise the valid rows are saved as type "Invoice"
 * (posted at once when post = true and the user may post); invalid rows are skipped and reported.
 */
function saveInvoiceBatch(token, rows, post, check, meta) {
  meta = meta || {};
  const page = meta.page === 'invupload' ? 'invupload' : 'transactions'; // the upload page or the transactions-page dialog
  const user = auth_(token, page);
  requireAction_(user, 'add', page);
  if (post && !check) requireAction_(user, 'post', page);
  if (!Array.isArray(rows) || !rows.length) throw new Error('REQUIRED_FIELDS');
  if (rows.length > 5000) throw new Error('TOO_MANY_ROWS');
  if (['dmy', 'mdy', 'auto'].indexOf(meta.dateOrder) > -1) DATE_ORDER = meta.dateOrder; // text dates in the file
  const run = function () {
    const cmap = {};
    visibleCustomers_(user).forEach(function (c) { cmap[c.account] = c; });
    const fx = fx_();
    const rates = {};
    readTable('Currencies').forEach(function (c) { if (c.code && c.rate > 0) rates[String(c.code).toUpperCase()] = c.rate; });
    if (fx.base) rates[fx.base] = 1;
    const taken = {};
    readTable('Transactions').forEach(function (t) { if (!t.isDeleted) taken[String(t.voucher).trim().toUpperCase() + '|' + t.account] = true; });
    const fmt = function (d) { return d ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : ''; };
    // Empty invoice number + template option "auto number" → UPI-000001… (each line its own invoice).
    let autoNo = 0;
    if (meta.autoVoucher) readTable('Transactions').forEach(function (t) { const m = String(t.voucher || '').match(/^UPI-(\d+)$/); if (m) autoNo = Math.max(autoNo, +m[1]); });
    const first = Math.max(1, Math.round(+meta.headerRow || 1)) + 1; // sheet row of the first data line
    const out = rows.map(function (r, n) {
      const acc = String(r.account == null ? '' : r.account).trim(), c = cmap[acc];
      let voucher = String(r.voucher == null ? '' : r.voucher).trim(), auto = false;
      if (!voucher && meta.autoVoucher && acc) { voucher = 'UPI-' + ('00000' + (++autoNo)).slice(-6); auto = true; }
      const date = toDate_(r.date), due = toDate_(r.dueDate), dlv = toDate_(r.deliveryDate);
      const amount = Math.abs(toNum_(r.amount));
      const cur = String(r.currency || (c && c.currency) || fx.local || '').trim().toUpperCase();
      let ex = toNum_(r.exchange);
      if (!(ex > 0)) ex = cur === fx.local ? 1 : rates[cur] && rates[fx.local] ? rates[cur] / rates[fx.local] : 0;
      const key = voucher.toUpperCase() + '|' + acc;
      const errs = [];
      if (!acc) errs.push('noAccount'); else if (!c) errs.push('unknownCustomer');
      if (!voucher) errs.push('noVoucher');
      else if (taken[key]) errs.push('voucherExists');
      if (!date) errs.push('badDate');
      if ((r.dueDate && !due) || (r.deliveryDate && !dlv)) errs.push('badDate');
      if (!(amount > 0)) errs.push('noAmount');
      if (!(ex > 0)) errs.push('noRate');
      return {
        line: n + first, key: voucher ? key : '', auto: auto, account: acc, name: c ? c.name : '', voucher: voucher, date: fmt(date), dueDate: fmt(due), deliveryDate: fmt(dlv),
        amount: amount, currency: cur, exchange: Math.round(ex * 1e6) / 1e6, local: round2_(amount * ex),
        description: String(r.description == null ? '' : r.description).trim(), errors: errs.filter(function (e, k, a) { return a.indexOf(e) === k; })
      };
    });
    // Several lines with the same customer + invoice number:
    //  serial (default) → each line is its own invoice numbered <no>-01, <no>-02 … (continuing after serials already saved)
    //  merge            → one invoice (amounts added) when date, currency and rate agree
    const groups = {};
    out.forEach(function (r) { if (r.key) (groups[r.key] = groups[r.key] || []).push(r); });
    let merged = 0, serials = 0;
    const serialMode = meta.repeatMode !== 'merge';
    if (serialMode) {
      const pad = function (n) { return n < 10 ? '0' + n : String(n); };
      Object.keys(groups).forEach(function (k) {
        const g = groups[k];
        if (g.length < 2) return;
        const base = g[0].voucher, acc = g[0].account, prefix = base.toUpperCase() + '-';
        let n = 0;
        Object.keys(taken).forEach(function (tk) {
          const bar = tk.lastIndexOf('|');
          if (tk.slice(bar + 1) !== acc || tk.slice(0, prefix.length) !== prefix) return;
          const m = tk.slice(prefix.length, bar).match(/^(\d+)$/);
          if (m) n = Math.max(n, +m[1]);
        });
        g.forEach(function (r) {
          r.errors = r.errors.filter(function (e) { return e !== 'voucherExists'; }); // the base number may exist; the serials are new
          r.serialOf = base;
          r.voucher = base + '-' + pad(++n);
          if (taken[r.voucher.toUpperCase() + '|' + acc]) r.errors.push('voucherExists');
          serials++;
        });
      });
    }
    Object.keys(groups).forEach(function (k) {
      const g = groups[k];
      if (serialMode || g.length < 2) return;
      const head = g[0];
      g.slice(1).forEach(function (r) {
        if (r.date !== head.date || r.currency !== head.currency || r.exchange !== head.exchange) r.errors.push('repeatMismatch');
      });
      if (g.some(function (r) { return r.errors.length; })) {
        g.forEach(function (r) { if (!r.errors.length) r.errors.push('invoiceLineError'); });
        return;
      }
      const descs = [];
      g.forEach(function (r) { if (r.description && descs.indexOf(r.description) < 0) descs.push(r.description); });
      head.lines = g.length;
      head.invAmount = round2_(sum_(g, 'amount'));
      head.invLocal = round2_(sum_(g, 'local'));
      head.invDescription = descs.join(' / ').slice(0, 500);
      head.dueDate = head.dueDate || (g.filter(function (r) { return r.dueDate; })[0] || {}).dueDate || '';
      head.deliveryDate = head.deliveryDate || (g.filter(function (r) { return r.deliveryDate; })[0] || {}).deliveryDate || '';
      g.slice(1).forEach(function (r) { r.mergedInto = head.line; });
      merged += g.length - 1;
    });
    out.forEach(function (r) { delete r.key; });
    const ok = out.filter(function (r) { return !r.errors.length && !r.mergedInto; });
    ok.forEach(function (r) { if (!r.lines) { r.invAmount = r.amount; r.invLocal = r.local; r.invDescription = r.description; } });
    const badLines = out.filter(function (r) { return r.errors.length; }).length;
    if (check) return { rows: out, valid: ok.length, invalid: badLines, merged: merged, serials: serials, total: round2_(sum_(ok, 'invLocal')), local: fx.local };
    const now = new Date(), who = user.fullName || user.username;
    let uploadId = '';
    if (page === 'invupload' && ok.length) {
      uploadId = nextUploadNo_();
      appendRows('InvoiceUploads', [{ id: uploadId, date: now, user: who, template: String(meta.template || '').slice(0, 100),
        fileName: String(meta.fileName || '').slice(0, 200), count: ok.length, total: round2_(sum_(ok, 'invLocal')),
        status: post ? 'Posted' : 'Draft', createdAt: now }]);
    }
    appendRows('Transactions', ok.map(function (r) {
      return {
        uploadId: uploadId, voucher: r.voucher, type: 'Invoice', account: r.account, date: r.date, dueDate: r.dueDate, deliveryDate: r.deliveryDate,
        description: r.invDescription, currency: r.currency, exchange: r.exchange, amountCur: -r.invAmount, debitMST: r.invLocal, creditMST: 0,
        rowId: Utilities.getUuid(), userAdd: user.username, createdById: user.userId, createdByName: who, createdAt: now,
        updatedByName: who, updatedAt: now, isDeleted: false,
        postStatus: post ? 'Posted' : 'Draft', postedBy: post ? who : '', postedAt: post ? now : ''
      };
    }));
    return { saved: ok.length, skipped: badLines, merged: merged, serials: serials, posted: post ? ok.length : 0, uploadId: uploadId,
      errors: out.filter(function (r) { return r.errors.length; }).map(function (r) { return { line: r.line, voucher: r.voucher, errors: r.errors }; }) };
  };
  return check ? run() : withLock_(run);
}

// ───────────────────────────── Bulk invoice upload page ─────────────────────────────
function nextUploadNo_() {
  let max = 0;
  readTable('InvoiceUploads').forEach(function (u) { const m = String(u.id || '').match(/^UP-(\d+)$/); if (m) max = Math.max(max, +m[1]); });
  return 'UP-' + ('00000' + (max + 1)).slice(-6);
}
const UPLOAD_FIELDS = ['account', 'voucher', 'date', 'dueDate', 'deliveryDate', 'amount', 'currency', 'exchange', 'description'];

/** Saved upload templates + the upload log (with the live state of each batch's invoices). */
function getInvoiceUploadPage(token) {
  const user = auth_(token, 'invupload');
  const parse = function (v) { try { return v ? JSON.parse(v) : {}; } catch (e) { return {}; } };
  const templates = readTable('UploadTemplates').map(function (x) {
    return { id: x.id, name: x.name, mapping: parse(x.mapping), options: parse(x.options), updatedBy: x.updatedBy, updatedAt: x.updatedAt };
  }).sort(function (a, b) { return String(a.name).localeCompare(String(b.name)); });
  const visible = {};
  visibleCustomers_(user).forEach(function (c) { visible[c.account] = true; });
  const live = {};
  readTable('Transactions').forEach(function (t) {
    if (!t.uploadId) return;
    const x = live[t.uploadId] = live[t.uploadId] || { active: 0, posted: 0, draft: 0, hidden: 0 };
    if (t.isDeleted) return;
    x.active++; if (t.postStatus === 'Posted') x.posted++; else x.draft++;
    if (!visible[t.account]) x.hidden++;
  });
  const uploads = readTable('InvoiceUploads').map(function (u) {
    const x = live[u.id] || { active: 0, posted: 0, draft: 0, hidden: 0 };
    return { id: u.id, date: u.createdAt || u.date, user: u.user, template: u.template, fileName: u.fileName, count: u.count, total: u.total,
      active: x.active, posted: x.posted, draft: x.draft, status: !x.active ? 'Deleted' : !x.draft ? 'Posted' : x.posted ? 'Partial' : 'Draft' };
  }).filter(function (u) { return user.isAdmin || !(live[u.id] && live[u.id].hidden); })
    .sort(function (a, b) { return String(a.id) < String(b.id) ? 1 : -1; }).slice(0, 200);
  return { templates: templates, uploads: uploads };
}

function saveUploadTemplate(token, tpl) {
  const user = auth_(token, 'invupload');
  requireAction_(user, 'add', 'invupload');
  const name = String(tpl && tpl.name || '').trim();
  if (!name) throw new Error('REQUIRED_FIELDS');
  const mapping = {};
  UPLOAD_FIELDS.forEach(function (f) { const v = String((tpl.mapping || {})[f] || '').trim(); if (v) mapping[f] = v.slice(0, 120); });
  const o = tpl.options || {};
  ['account', 'voucher', 'date', 'amount'].forEach(function (f) { if (!mapping[f] && !(f === 'voucher' && o.autoVoucher)) throw new Error('TEMPLATE_REQUIRED: ' + f); });
  const options = {
    headerRow: Math.max(1, Math.min(50, Math.round(+o.headerRow || 1))),
    dateOrder: ['dmy', 'mdy', 'auto'].indexOf(o.dateOrder) > -1 ? o.dateOrder : 'auto',
    currency: String(o.currency || '').trim().toUpperCase().slice(0, 10),
    deliveryDefault: o.deliveryDefault === 'date' ? 'date' : '',
    autoVoucher: !!o.autoVoucher,
    repeatMode: o.repeatMode === 'merge' ? 'merge' : 'serial',
    description: String(o.description || '').trim().slice(0, 200)
  };
  return withLock_(function () {
    const all = readTable('UploadTemplates');
    if (all.some(function (x) { return x.id !== tpl.id && String(x.name).trim().toLowerCase() === name.toLowerCase(); })) throw new Error('DUPLICATE_ID');
    const rec = { name: name, mapping: JSON.stringify(mapping), options: JSON.stringify(options), updatedBy: user.fullName || user.username, updatedAt: new Date() };
    const row = tpl.id ? findRow_('UploadTemplates', tpl.id) : -1;
    if (row > -1) { updateRow_('UploadTemplates', row, rec); rec.id = tpl.id; }
    else { rec.id = Utilities.getUuid(); appendRows('UploadTemplates', [rec]); }
    return rec.id;
  });
}

function deleteUploadTemplate(token, id) {
  const user = auth_(token, 'invupload');
  requireAction_(user, 'delete', 'invupload');
  return withLock_(function () {
    const row = findRow_('UploadTemplates', id);
    if (row < 0) throw new Error('NOT_FOUND');
    invalidate_(); sheet_('UploadTemplates').deleteRow(row);
    return true;
  });
}

/** Applies the same patch to many Transactions rows (by rowId) with one read and one write. */
function patchTransactions_(ids, patch) {
  if (!ids.length) return;
  const set = {};
  ids.forEach(function (id) { set[id] = true; });
  invalidate_();
  const sh = sheet_('Transactions'), hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
  const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length), values = range.getValues();
  values.forEach(function (row) {
    if (!set[String(row[idx.rowId])]) return;
    for (const k in patch) if (idx[k] !== undefined) row[idx[k]] = toSheetValue_(k, patch[k]);
  });
  range.setValues(values);
}

/** Rows of an upload batch the user may act on (every customer must be visible to them). */
function uploadRows_(user, id) {
  const rows = readTable('Transactions').filter(function (t) { return t.uploadId === id && !t.isDeleted; });
  rows.forEach(function (t) { assertCustomerVisible_(user, t.account); });
  return rows;
}

/** Deletes a whole upload (wrong file, wrong template). Posted invoices block it unless an admin. */
function deleteInvoiceUpload(token, id) {
  const user = auth_(token, 'invupload');
  requireAction_(user, 'delete', 'invupload');
  return withLock_(function () {
    const rows = uploadRows_(user, id);
    if (!user.isAdmin && rows.some(function (t) { return t.postStatus === 'Posted'; })) throw new Error('POSTED_LOCKED');
    const paid = allocationsByPayment_(), vouchers = {};
    rows.forEach(function (t) { vouchers[t.account + '|' + t.voucher] = true; });
    const linked = Object.keys(paid).some(function (k) { return paid[k].some(function (a) { return vouchers[a.account + '|' + a.invoiceVoucher]; }); });
    if (linked) throw new Error('UPLOAD_HAS_RECEIPTS');
    if (readTable('Transactions').some(function (t) { return !t.isDeleted && isInvAdj_(t) && vouchers[t.account + '|' + t.refInvoice]; })) throw new Error('UPLOAD_HAS_ADJ');
    const now = new Date(), who = user.fullName || user.username;
    patchTransactions_(rows.map(function (t) { return t.rowId; }), { isDeleted: true, updatedByName: who, updatedAt: now });
    const r = findRow_('InvoiceUploads', id);
    if (r > -1) updateRow_('InvoiceUploads', r, { status: 'Deleted' });
    return rows.length;
  });
}

/** Posts every draft invoice of an upload. */
function postInvoiceUpload(token, id) {
  const user = auth_(token, 'invupload');
  requireAction_(user, 'post', 'invupload');
  return withLock_(function () {
    const rows = uploadRows_(user, id).filter(function (t) { return t.postStatus === 'Draft'; });
    const now = new Date(), who = user.fullName || user.username;
    patchTransactions_(rows.map(function (t) { return t.rowId; }), { postStatus: 'Posted', postedBy: who, postedAt: now });
    const r = findRow_('InvoiceUploads', id);
    if (r > -1) updateRow_('InvoiceUploads', r, { status: 'Posted' });
    return rows.length;
  });
}

/** "account|voucher" of invoices that collection receipts or invoice adjustments depend on. */
function linkedInvoices_() {
  const tx = readTable('Transactions'), live = {}, out = {};
  tx.forEach(function (t) { if (!t.isDeleted) live[t.rowId] = true; });
  readTable('Allocations').forEach(function (a) { if (live[a.paymentRowId]) out[a.account + '|' + a.invoiceVoucher] = true; });
  tx.forEach(function (t) { if (!t.isDeleted && isInvAdj_(t)) out[t.account + '|' + t.refInvoice] = true; });
  return out;
}

/**
 * Bulk delete / unpost of selected transactions (or of an upload batch).
 * Rows that cannot be changed are skipped and counted by reason:
 *   batch  – lines of an account adjustment (handled on its own page)
 *   posted – a posted row can be deleted by the admin only
 *   linked – an invoice used by collection receipts or invoice adjustments
 *   state  – unpost of a row that is not posted
 * A multi-customer receipt is always handled as a whole (all its lines or none).
 */
function bulkTransactions(token, ids, action, page) {
  page = ['transactions', 'receipts', 'invupload'].indexOf(page) > -1 ? page : 'transactions';
  const user = auth_(token, page);
  if (action !== 'delete' && action !== 'unpost') throw new Error('NO_PERMISSION');
  requireAction_(user, action, page);
  if (!Array.isArray(ids) || !ids.length) throw new Error('REQUIRED_FIELDS');
  if (ids.length > 5000) throw new Error('TOO_MANY_ROWS');
  return withLock_(function () { return bulkTx_(user, ids, action); });
}
function bulkTx_(user, ids, action) {
  const set = {}, allowed = {};
  withReceiptGroups_(ids).forEach(function (id) { set[id] = true; });
  visibleCustomers_(user).forEach(function (c) { allowed[c.account] = true; });
  const linked = linkedInvoices_();
  const skipped = { batch: 0, posted: 0, linked: 0, state: 0 };
  const rows = readTable('Transactions').filter(function (t) { return set[t.rowId] && !t.isDeleted && allowed[t.account]; });
  const why = function (t) {
    if (t.batchId) return 'batch';
    if (action === 'unpost' && t.postStatus !== 'Posted') return 'state';
    if (action === 'delete' && t.postStatus === 'Posted' && !user.isAdmin) return 'posted';
    if ((isInvoice_(t) || isOpening_(t)) && linked[t.account + '|' + t.voucher]) return 'linked';
    return '';
  };
  const reason = {}, blockedGroup = {};
  rows.forEach(function (t) { reason[t.rowId] = why(t); if (reason[t.rowId] && reason[t.rowId] !== 'state' && t.receiptGroup) blockedGroup[t.receiptGroup] = reason[t.rowId]; });
  const ok = [];
  rows.forEach(function (t) {
    const r = reason[t.rowId] || (t.receiptGroup && blockedGroup[t.receiptGroup]) || '';
    if (r) skipped[r]++; else ok.push(t.rowId);
  });
  const now = new Date(), who = user.fullName || user.username;
  patchTransactions_(ok, action === 'delete'
    ? { isDeleted: true, updatedByName: who, updatedAt: now }
    : { postStatus: 'Draft', postedBy: '', postedAt: '', updatedByName: who, updatedAt: now });
  return { done: ok.length, skipped: skipped };
}

/** Unposts every posted invoice of an upload (back to draft, e.g. to correct and post again). */
function unpostInvoiceUpload(token, id) {
  const user = auth_(token, 'invupload');
  requireAction_(user, 'unpost', 'invupload');
  return withLock_(function () {
    const res = bulkTx_(user, uploadRows_(user, id).map(function (t) { return t.rowId; }), 'unpost');
    const r = findRow_('InvoiceUploads', id);
    if (r > -1 && res.done) updateRow_('InvoiceUploads', r, { status: 'Draft' });
    return res;
  });
}

function postTransactions(token, ids, unpost, page) {
  const user = auth_(token);
  // Posting is allowed from the page it is done on (transactions or receipts).
  const pages = (page === 'transactions' || page === 'receipts') ? [page] : ['transactions', 'receipts'];
  if (!pages.some(function (p) { return (user.isAdmin || user.pageList.indexOf(p) > -1) && hasAction_(user, 'post', p); })) throw new Error('NO_PERMISSION');
  if (unpost) return bulkTransactions(token, ids, 'unpost', page).done;
  return withLock_(function () {
    const set = {};
    withReceiptGroups_(ids).forEach(function (id) { set[id] = true; });
    const sh = sheet_('Transactions');
    const hm = headerMap_(sh);
    const idx = fieldIndex_('Transactions', hm);
    const last = sh.getLastRow();
    if (last < 2) return 0;
    const range = sh.getRange(2, 1, last - 1, hm.headers.length);
    const values = range.getValues();
    const allowed = {};
    visibleCustomers_(user).forEach(function (c) { allowed[c.account] = true; });
    let n = 0;
    const now = new Date(), who = user.fullName || user.username;
    const told = {};
    values.forEach(function (row) {
      if (!set[String(row[idx.rowId])] || !allowed[String(row[idx.account]).trim()]) return;
      if (idx.batchId !== undefined && String(row[idx.batchId] || '')) return; // posted with its adjustment
      if (row[idx.postStatus] === 'Posted' || toBool_(row[idx.isDeleted])) return; // already posted / deleted
      row[idx.postStatus] = unpost ? 'Draft' : 'Posted';
      row[idx.postedBy] = unpost ? '' : who;
      row[idx.postedAt] = unpost ? '' : now;
      const by = idx.collectedBy !== undefined ? String(row[idx.collectedBy] || '') : '';
      if (!unpost && by && by !== user.username) (told[by] = told[by] || []).push(String(row[idx.voucher]));
      n++;
    });
    range.setValues(values);
    Object.keys(told).forEach(function (u) {
      notify_([u], 'RECEIPT_POSTED', told[u].join(', ') + ' — ' + who, '');
    });
    return n;
  });
}

// ───────────────────────────── Import ─────────────────────────────
/**
 * Import rows parsed client-side (Excel/CSV from Dynamics 365).
 * rows: array of objects keyed by the file's headers. mode: 'append' | 'replace' | 'upsert'.
 */
const IMPORT_ENTITIES = ['Customers', 'Transactions', 'CustomerGroups', 'Currencies'];
const IMPORT_ALIASES = {
  account: ['customeraccount', 'account', 'custaccount', 'accountnum', 'رقمالعميل', 'حسابالعميل'],
  name: ['name', 'customername', 'اسمالعميل', 'الاسم'],
  group: ['customergroup', 'group', 'custgroup', 'groupid'],
  phone: ['contactnumber', 'phone', 'telephone', 'primarycontactphone'],
  email: ['email', 'primarycontactemail', 'emailaddress'],
  type: ['transactiontype', 'transtype', 'type'],
  amountCur: ['amountintransactioncurrency', 'amountcur', 'amount'],
  exchange: ['excange', 'exchange', 'exchangerate', 'exchrate'],
  creditMST: ['creditinlocalcurrency', 'creditmst', 'credit'],
  debitMST: ['debitinlocalcurrency', 'debitmst', 'debit'],
  createdAt: ['createddateandtime', 'createdat', 'createddatetime'],
  dueDate: ['duedate', 'due'],
  deliveryDate: ['deliverydate', 'delivery', 'deliveredon', 'تاريخالتسليم', 'التسليم'],
  groupName: ['groupname', 'description'],
  custName: ['name', 'customername', 'اسمالعميل']   // transactions only: used to create missing customers
};
const importNorm_ = function (s) { return String(s).toLowerCase().replace(/[^a-z0-9؀-ۿ]/g, ''); };

/** Returns header → field mapper for an entity (exact names, aliases, then prefix match). */
function importMapper_(entity) {
  const fieldFor = {};
  SCHEMA[entity].forEach(function (f) {
    fieldFor[importNorm_(f[1])] = f[0];
    fieldFor[importNorm_(f[0])] = f[0];
  });
  Object.keys(IMPORT_ALIASES).forEach(function (k) {
    const own = SCHEMA[entity].some(function (f) { return f[0] === k; }) || (k === 'custName' && entity === 'Transactions');
    if (own) IMPORT_ALIASES[k].forEach(function (a) { if (!fieldFor[a]) fieldFor[a] = k; });
  });
  return function (h) {
    const n = importNorm_(h);
    if (fieldFor[n]) return fieldFor[n];
    const hit = Object.keys(fieldFor).filter(function (a) { return a.length >= 6 && n.indexOf(a) === 0; })
      .sort(function (a, b) { return b.length - a.length; })[0]; // e.g. "Amount in transaction currency (- if Debit)"
    return hit ? fieldFor[hit] : '';
  };
}

/** Column mapping of the file for every table + the table that fits best. */
function previewImport(token, headers) {
  auth_(token, 'import');
  const out = {};
  let best = '', bestScore = -1;
  IMPORT_ENTITIES.forEach(function (e) {
    const map = importMapper_(e);
    const pairs = headers.map(function (h) { return [h, map(h)]; });
    const fields = {};
    pairs.forEach(function (p) { if (p[1]) fields[p[1]] = true; });
    const hasId = !!fields[ID_FIELD[e] === 'rowId' ? 'account' : ID_FIELD[e]] && (e !== 'Transactions' || !!fields.date || (!!fields.voucher && !!fields.deliveryDate));
    const score = hasId ? Object.keys(fields).length : 0;
    out[e] = { pairs: pairs, matched: Object.keys(fields).length, hasId: hasId, score: score };
    if (score > bestScore) { bestScore = score; best = e; }
  });
  return { entities: out, best: bestScore > 0 ? best : '' };
}

function txKey_(o) {
  const d = toDate_(o.date);
  return [String(o.voucher || '').trim(), String(o.account || '').trim(), d ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : '',
    round2_(toNum_(o.debitMST)), round2_(toNum_(o.creditMST)), String(o.type || '').trim().toLowerCase()].join('|');
}

/**
 * Import rows parsed client-side (Excel/CSV from Dynamics 365).
 * rows: objects keyed by the file's headers. mode: 'append' | 'upsert' | 'replace'.
 * opts: { dateOrder: 'auto'|'dmy'|'mdy', sign: 'auto'|'posDebit'|'negDebit', createCustomers, skipDuplicates }
 */
function importRows(token, entity, rows, mode, opts) {
  const user = auth_(token, 'import');
  opts = opts || {};
  requireAction_(user, 'add', 'import');
  if (mode === 'replace') requireAction_(user, 'delete', 'import');
  if (IMPORT_ENTITIES.indexOf(entity) === -1) throw new Error('Unknown entity');
  DATE_ORDER = opts.dateOrder || 'auto';
  const skipDup = opts.skipDuplicates !== false;
  const map = importMapper_(entity);
  const headerField = {};
  const now = new Date(), who = user.fullName || user.username;
  const mapped = rows.map(function (src) {
    const o = {};
    Object.keys(src).forEach(function (h) {
      const k = headerField[h] !== undefined ? headerField[h] : (headerField[h] = map(h));
      if (k && (o[k] === undefined || o[k] === '')) o[k] = typeof src[h] === 'string' ? src[h].trim() : src[h];
    });
    return o;
  }).filter(function (o) {
    return entity === 'Transactions' ? (o.account !== undefined && o.account !== '' && (mode === 'delivery' ? (o.voucher !== undefined && o.voucher !== '') : toDate_(o.date))) : (o[ID_FIELD[entity]] !== undefined && o[ID_FIELD[entity]] !== '');
  });
  const noId = rows.length - mapped.length;

  const creditRe = /pay|receipt|credit|settle|سداد|دفع|تحصيل|قبض|دائن/i, debitRe = /invoice|debit|فاتور|مدين/i, openRe = /opening|افتتاح/i;
  mapped.forEach(function (o) {
    if (entity === 'Transactions') {
      o.account = String(o.account).trim();
      o.rowId = Utilities.getUuid();
      o.isDeleted = toBool_(o.isDeleted);
      o.postStatus = 'Posted'; // data coming from D365 is already posted
      o.createdByName = o.createdByName || ('Import · ' + who);
      o.createdAt = o.createdAt || now;
      delete o.createdById; // marks the row as imported (re-import "replace" only removes imported rows)
      if (o.date) o.date = toDate_(o.date);
      if (o.dueDate) o.dueDate = toDate_(o.dueDate) || '';
      if (o.deliveryDate) o.deliveryDate = toDate_(o.deliveryDate) || '';
      let d = toNum_(o.debitMST), c = toNum_(o.creditMST);
      // Local debit/credit columns missing or empty → use the signed transaction amount.
      if (!d && !c && o.amountCur !== undefined && o.amountCur !== '') {
        const amt = toNum_(o.amountCur) * (toNum_(o.exchange) || 1);
        let isDebit;
        if (opts.sign === 'posDebit') isDebit = amt > 0;
        else if (opts.sign === 'negDebit') isDebit = amt < 0;
        else if (openRe.test(o.type || '')) isDebit = amt > 0;              // opening balance keeps its sign
        else if (creditRe.test(o.type || '')) isDebit = false;              // payments / credit notes
        else if (debitRe.test(o.type || '')) isDebit = true;                // invoices / debit notes
        else isDebit = amt > 0;                                             // Dynamics convention
        if (isDebit) d = Math.abs(amt); else c = Math.abs(amt);
      }
      if (d < 0) { c -= d; d = 0; } // a negative debit is really a credit (and vice versa)
      if (c < 0) { d -= c; c = 0; }
      o.debitMST = d; o.creditMST = c;
      if (o.currency) o.currency = String(o.currency).trim().toUpperCase();
    } else {
      o[ID_FIELD[entity]] = String(o[ID_FIELD[entity]]).trim();
      if (entity === 'Currencies') { o.code = o.code.toUpperCase(); o.active = o.active === undefined || o.active === '' ? true : o.active; }
      if (entity === 'Customers') { o.status = o.status || 'Active'; o.updatedBy = who; o.updatedAt = now; }
    }
  });

  if (entity === 'Transactions' && mode === 'delivery') return withLock_(function () {
    const want = {};
    mapped.forEach(function (o) { if (o.voucher && o.deliveryDate) want[String(o.voucher).trim() + '|' + o.account] = o.deliveryDate; });
    const sh = sheet_('Transactions');
    const hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
    const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length);
    const values = range.getValues();
    const seen = {};
    let updated = 0;
    values.forEach(function (row) {
      const k = String(row[idx.voucher]).trim() + '|' + String(row[idx.account]).trim();
      if (!want[k] || toBool_(row[idx.isDeleted])) return;
      row[idx.deliveryDate] = toDate_(want[k]); row[idx.updatedByName] = who; row[idx.updatedAt] = now;
      seen[k] = true; updated++;
    });
    if (updated) { invalidate_(); range.setValues(values); }
    return { inserted: 0, updated: updated, skipped: noId + Object.keys(want).filter(function (k) { return !seen[k]; }).length,
      duplicates: 0, createdCustomers: 0, unknownAccounts: 0 };
  });
  return withLock_(function () {
    const sh = sheet_(entity);
    let inserted = 0, updated = 0, duplicates = 0, createdCustomers = 0;
    if (mode === 'replace' && sh.getLastRow() > 1) {
      if (entity === 'Transactions') { // keep what was entered in the app (receipts, manual entries)
        const hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
        const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length);
        const keep = range.getValues().filter(function (r) { return String(r[idx.createdById] || '') !== ''; });
        range.clearContent();
        if (keep.length) sh.getRange(2, 1, keep.length, hm.headers.length).setValues(keep);
      } else {
        sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
      }
      invalidate_();
    }
    if (entity === 'Transactions') {
      let list = mapped;
      if (skipDup) {
        const seen = {};
        readTable('Transactions').forEach(function (t) { if (!t.isDeleted) seen[txKey_(t)] = true; });
        list = mapped.filter(function (o) { const k = txKey_(o); if (seen[k]) { duplicates++; return false; } seen[k] = true; return true; });
      }
      // Customers that don't exist yet would make these rows invisible everywhere.
      const known = {};
      readTable('Customers').forEach(function (c) { known[c.account] = true; });
      const missing = {};
      list.forEach(function (o) { if (!known[o.account] && !missing[o.account]) missing[o.account] = { account: o.account, name: o.custName || o.account, currency: o.currency || '' }; });
      const missingList = Object.keys(missing).map(function (k) { return missing[k]; });
      if (opts.createCustomers !== false && missingList.length) {
        appendRows('Customers', missingList.map(function (m) {
          return { account: m.account, name: m.name, currency: m.currency, status: 'Active', notes: 'Created by import', createdAt: now, updatedBy: who, updatedAt: now };
        }));
        createdCustomers = missingList.length;
      }
      list.forEach(function (o) { delete o.custName; });
      appendRows('Transactions', list); inserted = list.length;
      return { inserted: inserted, updated: 0, skipped: noId, duplicates: duplicates, createdCustomers: createdCustomers,
        unknownAccounts: opts.createCustomers === false ? missingList.length : 0 };
    }
    // Master data: one row per ID (within the file and against the sheet).
    const idKey = ID_FIELD[entity];
    const uniq = {}, rowsU = [];
    mapped.forEach(function (o) { if (uniq[o[idKey]]) { duplicates++; return; } uniq[o[idKey]] = true; rowsU.push(o); });
    const pos = {};
    let values = null, range = null, idx = null;
    if (sh.getLastRow() > 1) {
      const hm = headerMap_(sh); idx = fieldIndex_(entity, hm);
      range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length);
      values = range.getValues();
      values.forEach(function (row, i) { const id = String(row[idx[idKey]]).trim(); if (id && pos[id] === undefined) pos[id] = i; });
    }
    const fresh = [];
    rowsU.forEach(function (o) {
      const i = pos[o[idKey]];
      if (i === undefined) { fresh.push(o); return; }
      if (mode !== 'upsert') { duplicates++; return; }     // append never creates a second row for the same ID
      for (const k in o) if (idx[k] !== undefined && o[k] !== '' && o[k] !== undefined) values[i][idx[k]] = toSheetValue_(k, o[k]);
      updated++;
    });
    if (updated) range.setValues(values);
    appendRows(entity, fresh); inserted = fresh.length;
    return { inserted: inserted, updated: updated, skipped: noId, duplicates: duplicates, createdCustomers: 0, unknownAccounts: 0 };
  });
}

/**
 * Removes repeated customer rows (same account), keeping the first one and filling its empty
 * fields from the repeats — fixes files imported twice or into the wrong table.
 */
function removeDuplicateCustomers(token) {
  const user = auth_(token, 'import');
  if (!user.isAdmin) throw new Error('NO_PERMISSION');
  return withLock_(function () {
    const sh = sheet_('Customers');
    if (sh.getLastRow() < 2) return { removed: 0 };
    const hm = headerMap_(sh), idx = fieldIndex_('Customers', hm);
    const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length);
    const values = range.getValues();
    const first = {}, keep = [];
    let removed = 0;
    values.forEach(function (row) {
      const id = String(row[idx.account]).trim();
      if (!id) return;
      if (first[id] === undefined) { first[id] = keep.length; keep.push(row); return; }
      const base = keep[first[id]];
      row.forEach(function (v, c) { if ((base[c] === '' || base[c] === null) && v !== '' && v !== null) base[c] = v; });
      removed++;
    });
    if (removed) {
      range.clearContent();
      sh.getRange(2, 1, keep.length, hm.headers.length).setValues(keep);
    }
    return { removed: removed };
  });
}

/** Fills row_id for transaction rows pasted straight into the sheet so they can be edited. */
function ensureRowIds_() {
  const sh = sheet_('Transactions');
  const last = sh.getLastRow();
  if (last < 2) return;
  const col = fieldIndex_('Transactions', headerMap_(sh)).rowId + 1;
  const range = sh.getRange(2, col, last - 1, 1);
  const ids = range.getValues();
  let changed = false;
  ids.forEach(function (r) { if (!r[0]) { r[0] = Utilities.getUuid(); changed = true; } });
  if (changed) withLock_(function () { range.setValues(ids); });
}

function getTemplateHeaders(token, entity) {
  auth_(token, 'import');
  const system = ['rowId', 'createdById', 'createdAt', 'updatedByName', 'updatedAt', 'postStatus', 'postedBy', 'postedAt', 'updatedBy'];
  return SCHEMA[entity].filter(function (f) { return system.indexOf(f[0]) === -1; }).map(function (f) { return f[1]; });
}

function saveSettings(token, values) {
  const user = auth_(token, 'users');
  if (!user.isAdmin) throw new Error('NO_PERMISSION');
  if (values.CompanyLogo !== undefined) { // small data:image URL that fits in one sheet cell
    const v = String(values.CompanyLogo || '');
    if (v && (!/^data:image\/(png|jpeg|webp|gif|svg\+xml);base64,/.test(v) || v.length > 49000)) throw new Error('LOGO_INVALID');
  }
  return withLock_(function () {
    const rows = readTable('Settings');
    Object.keys(values).forEach(function (k) {
      const r = rows.filter(function (x) { return x.key === k; })[0];
      if (r) updateRow_('Settings', r._row, { value: values[k] });
      else appendRows('Settings', [{ key: k, value: values[k] }]);
    });
    return getSettings_();
  });
}

// ───────────────────────────── Currencies ─────────────────────────────
/**
 * Currency converter. Rates in the Currencies sheet = value of 1 unit in the
 * reporting (base) currency, so the base currency always has rate 1.
 * `display` = currency the numbers are shown in (defaults to the base).
 */
function fx_(display) {
  const s = getSettings_();
  const local = String(s.LocalCurrency || '').trim().toUpperCase();
  const base = String(s.ReportCurrency || local).trim().toUpperCase();
  const rates = {};
  readTable('Currencies').forEach(function (c) { if (c.code && c.rate > 0) rates[String(c.code).toUpperCase()] = c.rate; });
  if (base) rates[base] = 1;
  const disp = String(display || base).trim().toUpperCase();
  const missing = {};
  function rate(c) {
    c = String(c || local).trim().toUpperCase();
    if (rates[c]) return rates[c];
    missing[c] = true;
    return 1;
  }
  const fx = {
    local: local, base: base, display: disp, basis: s.ConversionBasis || 'local', missing: missing, rate: rate,
    /** amount in currency c → display currency */
    conv: function (a, c) { c = String(c || local).trim().toUpperCase(); return !a || c === disp ? a : a * rate(c) / rate(disp); },
    /** amount in display currency → currency c */
    to: function (a, c) { c = String(c || local).trim().toUpperCase(); return !a || c === disp ? a : a * rate(disp) / rate(c); }
  };
  fx.fromLocal = function (a) { return fx.conv(a, local); };
  return fx;
}

/** Debit / credit of a transaction in the display currency. Negative D365 amounts flip side. */
function txAmounts_(t, fx) {
  let dr = +t.debitMST || 0, cr = +t.creditMST || 0;
  if (dr < 0) { cr -= dr; dr = 0; }
  if (cr < 0) { dr -= cr; cr = 0; }
  if (fx.basis === 'transaction' && +t.amountCur && t.currency) {
    const isDebit = (dr || cr) ? dr > cr : +t.amountCur < 0;
    const v = fx.conv(Math.abs(+t.amountCur), t.currency);
    return isDebit ? { dr: v, cr: 0 } : { dr: 0, cr: v };
  }
  return { dr: fx.fromLocal(dr), cr: fx.fromLocal(cr) };
}

function fxInfo_(fx) {
  return { currency: fx.display, base: fx.base, local: fx.local, missingRates: Object.keys(fx.missing), dupCustomers: MEMO.dupCustomers || 0,
    noDate: dateHints_().missing };
}

// ───────────────────────────── Data check (missing dates, clean-up) ─────────────────────────────
const D_RE = /(\d{4})-(\d{1,2})-(\d{1,2})|(\d{1,2})[-\/.](\d{1,2})[-\/.](20\d{2})/;
function ymd_(y, m, d) { return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); }
/** Where a transaction row without a date can take its date from (best source first). */
function dateHints_() {
  if (MEMO.dateHints) return MEMO.dateHints;
  const tx = readTable('Transactions');
  const byVoucher = {}, alloc = {}, adj = {};
  let first = '', missing = 0;
  tx.forEach(function (t) {
    if (t.isDeleted) return;
    if (!t.date) { if (t.postStatus !== 'Draft') missing++; return; }
    const k = String(t.voucher) + '|' + t.type;
    if (!byVoucher[k] || t.date < byVoucher[k]) byVoucher[k] = t.date;
    if (!first || t.date < first) first = t.date;
  });
  if (missing) {
    readTable('Allocations').forEach(function (a) { if (a.date && (!alloc[a.paymentRowId] || a.date < alloc[a.paymentRowId])) alloc[a.paymentRowId] = a.date; });
    readTable('Adjustments').forEach(function (h) { if (h.date) adj[h.id] = h.date; });
  }
  // Voucher numbers run in time order (JBN-038848 → JBN-038944): known dates per prefix for the "nearest number" guess.
  const seq = {};
  if (missing) tx.forEach(function (t) {
    if (t.isDeleted) return;
    const d = t.date || alloc[t.rowId], m = String(t.voucher).match(/^(.*?)(\d{3,})$/);
    if (d && m) (seq[m[1]] = seq[m[1]] || []).push([+m[2], d]);
  });
  Object.keys(seq).forEach(function (k) { seq[k].sort(function (a, b) { return a[0] - b[0]; }); });
  return (MEMO.dateHints = { byVoucher: byVoucher, alloc: alloc, adj: adj, seq: seq, first: first || '1900-01-01', missing: missing });
}
function suggestDate_(t) {
  const h = dateHints_();
  if (h.alloc[t.rowId]) return { date: h.alloc[t.rowId], source: 'alloc' };
  if (t.batchId && h.adj[t.batchId]) return { date: h.adj[t.batchId], source: 'adj' };
  const v = h.byVoucher[String(t.voucher) + '|' + t.type];
  if (v) return { date: v, source: 'voucher' };
  const m = String(t.description || '').match(D_RE);
  if (m) {
    const d = m[1] ? ymd_(m[1], m[2], m[3]) : ymd_(m[6], m[5], m[4]); // text dates in descriptions are day-month-year
    if (!isNaN(new Date(d)) && +d.slice(5, 7) >= 1 && +d.slice(5, 7) <= 12 && +d.slice(8) <= 31) {
      return { date: isOpening_(t) ? addDays_(d, -1) : d, source: 'desc' }; // "opening balance on 01-09" = balance at the end of 31-08
    }
  }
  if (t.createdById && t.createdAt) return { date: String(t.createdAt).slice(0, 10), source: 'created' };
  const sm = String(t.voucher).match(/^(.*?)(\d{3,})$/), list = sm && h.seq[sm[1]];
  if (list && list.length) { // between the nearest lower and higher voucher numbers that have a date
    const n = +sm[2];
    let lo = null, hi = null;
    list.forEach(function (x) { if (x[0] <= n) lo = x; if (x[0] >= n && !hi) hi = x; });
    let d = (lo || hi)[1];
    if (lo && hi && hi[0] > lo[0] && hi[1] > lo[1]) d = addDays_(lo[1], Math.round(daysBetween_(lo[1], hi[1]) * (n - lo[0]) / (hi[0] - lo[0])));
    return { date: d, source: 'seq' };
  }
  return { date: '', source: '' };
}
function undatedDate_(t) { return suggestDate_(t).date || dateHints_().first; }

/** Admin: rows without a date (with a suggested date and its source) and clean-up figures. */
function getDataCheck(token) {
  const user = auth_(token);
  if (!user.isAdmin) throw new Error('NO_PERMISSION');
  const names = {};
  readTable('Customers').forEach(function (c) { names[c.account] = c.name; });
  const tx = readTable('Transactions');
  const rows = tx.filter(function (t) { return !t.isDeleted && !t.date; }).map(function (t) {
    const s = suggestDate_(t);
    return { rowId: t.rowId, voucher: t.voucher, type: t.type, account: t.account, name: names[t.account] || '', status: t.postStatus,
      description: t.description, amount: round2_((+t.debitMST || 0) - (+t.creditMST || 0)), suggested: s.date, source: s.source };
  });
  const live = {};
  tx.forEach(function (t) { if (!t.isDeleted) live[t.rowId] = true; });
  return {
    rows: rows, total: tx.length, deleted: tx.filter(function (t) { return t.isDeleted; }).length,
    orphanAlloc: readTable('Allocations').filter(function (a) { return !live[a.paymentRowId]; }).length,
    unknownAccounts: tx.filter(function (t) { return !t.isDeleted && !names[t.account]; }).length,
    dupCustomers: (readTable('Customers'), MEMO.dupCustomers || 0)
  };
}

/** Admin: writes the chosen dates into the rows that have none ([{rowId, date}]). */
function fixMissingDates(token, items) {
  const user = auth_(token);
  if (!user.isAdmin) throw new Error('NO_PERMISSION');
  const want = {};
  (items || []).forEach(function (i) { if (i && i.rowId && /^\d{4}-\d{2}-\d{2}$/.test(String(i.date))) want[i.rowId] = i.date; });
  return withLock_(function () {
    const sh = sheet_('Transactions'), hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
    const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length), values = range.getValues();
    const now = new Date(), who = user.fullName || user.username;
    let n = 0;
    values.forEach(function (row) {
      const d = want[String(row[idx.rowId])];
      if (!d || toDate_(row[idx.date])) return; // never overwrite a date that is there
      row[idx.date] = toDate_(d);
      if (idx.updatedByName !== undefined) row[idx.updatedByName] = who;
      if (idx.updatedAt !== undefined) row[idx.updatedAt] = now;
      n++;
    });
    if (n) { range.setValues(values); invalidate_(); }
    return { fixed: n };
  });
}

/**
 * Admin: moves deleted transaction rows (and the invoice links of deleted/missing receipts) to archive sheets.
 * Nothing is lost — the rows stay in "Archive_Transactions" / "Archive_Allocations" — but every read gets smaller.
 */
function archiveDeleted(token) {
  const user = auth_(token);
  if (!user.isAdmin) throw new Error('NO_PERMISSION');
  return withLock_(function () {
    const move = function (name, isOld) {
      const sh = sheet_(name);
      if (sh.getLastRow() < 2) return 0;
      const hm = headerMap_(sh), idx = fieldIndex_(name, hm);
      const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length), values = range.getValues();
      const keep = [], gone = [];
      values.forEach(function (row) { if (row.join('') === '') return; (isOld(row, idx) ? gone : keep).push(row); });
      if (!gone.length) return 0;
      const ss = SpreadsheetApp.getActive(), an = 'Archive_' + name;
      let ar = ss.getSheetByName(an);
      if (!ar) { ar = ss.insertSheet(an); ar.getRange(1, 1, 1, hm.headers.length).setValues([hm.headers]); ar.setFrozenRows(1); }
      ar.getRange(ar.getLastRow() + 1, 1, gone.length, hm.headers.length).setValues(gone);
      range.clearContent();
      if (keep.length) sh.getRange(2, 1, keep.length, hm.headers.length).setValues(keep);
      const extra = sh.getMaxRows() - (keep.length + 1);
      if (extra > 50) sh.deleteRows(keep.length + 2, extra - 50); // drop the empty tail, keep a few spare rows
      return gone.length;
    };
    const tx = move('Transactions', function (row, idx) { return toBool_(row[idx.isDeleted]); });
    invalidate_();
    const live = {};
    readTable('Transactions').forEach(function (t) { live[t.rowId] = true; });
    const al = move('Allocations', function (row, idx) { return !live[String(row[idx.paymentRowId])]; });
    invalidate_();
    return { transactions: tx, allocations: al };
  });
}

/** Currencies used in customers / transactions that have no rate yet. */
function getCurrencyStatus(token) {
  auth_(token, 'currencies');
  const s = getSettings_();
  const base = String(s.ReportCurrency || s.LocalCurrency || '').toUpperCase();
  const known = {};
  readTable('Currencies').forEach(function (c) { if (c.rate > 0) known[String(c.code).toUpperCase()] = true; });
  known[base] = true;
  const used = {};
  readTable('Customers').forEach(function (c) { if (c.currency) used[String(c.currency).toUpperCase()] = true; });
  readTable('Transactions').forEach(function (t) { if (t.currency) used[String(t.currency).toUpperCase()] = true; });
  if (s.LocalCurrency) used[String(s.LocalCurrency).toUpperCase()] = true;
  return {
    settings: { ReportCurrency: s.ReportCurrency || '', LocalCurrency: s.LocalCurrency || '', ConversionBasis: s.ConversionBasis || 'local' },
    missing: Object.keys(used).filter(function (c) { return !known[c]; })
  };
}

/** Saves reporting / local currency. Changing the reporting currency re-bases every rate. */
function saveCurrencySettings(token, vals) {
  const user = auth_(token, 'currencies');
  requireAction_(user, 'edit', 'currencies');
  return withLock_(function () {
    const s = getSettings_();
    const oldBase = String(s.ReportCurrency || s.LocalCurrency || '').toUpperCase();
    const newBase = String(vals.ReportCurrency || '').trim().toUpperCase();
    const cur = readTable('Currencies');
    if (newBase && newBase !== oldBase) {
      const nb = cur.filter(function (c) { return String(c.code).toUpperCase() === newBase; })[0];
      const factor = nb && nb.rate > 0 ? nb.rate : 0;
      if (!factor) throw new Error('RATE_REQUIRED');
      cur.forEach(function (c) { if (c.rate > 0) updateRow_('Currencies', c._row, { rate: c.rate / factor, updatedAt: new Date() }); });
      if (oldBase && !cur.some(function (c) { return String(c.code).toUpperCase() === oldBase; })) {
        appendRows('Currencies', [{ code: oldBase, name: oldBase, rate: 1 / factor, active: true, updatedAt: new Date() }]);
      }
    }
    const rows = readTable('Settings');
    ['ReportCurrency', 'LocalCurrency', 'ConversionBasis'].forEach(function (k) {
      if (vals[k] === undefined) return;
      const v = k === 'ConversionBasis' ? vals[k] : String(vals[k]).trim().toUpperCase();
      const r = rows.filter(function (x) { return x.key === k; })[0];
      if (r) updateRow_('Settings', r._row, { value: v }); else appendRows('Settings', [{ key: k, value: v }]);
    });
    return getSettings_();
  });
}

// ───────────────────────────── Collections (receipts ↔ invoices) ─────────────────────────────
/** paymentRowId → [{invoiceVoucher, amount}] */
function allocationsByPayment_() {
  if (MEMO.alloc) return MEMO.alloc;
  const out = {};
  readTable('Allocations').forEach(function (a) { (out[a.paymentRowId] = out[a.paymentRowId] || []).push(a); });
  return (MEMO.alloc = out);
}

/** Open (unpaid) invoices of a customer in local currency, minus amounts held by draft receipts. */
function openInvoices_(user, account, excludeRowId) {
  const L = ledger_(user, '9999-12-31', getSettings_().LocalCurrency);
  const drafts = {};
  readTable('Transactions').forEach(function (t) {
    if (t.account === account && !t.isDeleted && t.postStatus === 'Draft' && t.rowId !== excludeRowId) drafts[t.rowId] = true;
  });
  const pending = {};
  readTable('Allocations').forEach(function (a) {
    if (drafts[a.paymentRowId]) pending[a.invoiceVoucher] = round2_((pending[a.invoiceVoucher] || 0) + a.amount);
  });
  const today = today_();
  const rows = [];
  L.invoices.filter(function (i) { return i.account === account && i.remaining > 0.005; }).forEach(function (i) {
    const hold = Math.min(pending[i.voucher] || 0, i.remaining);
    if (hold) pending[i.voucher] = round2_(pending[i.voucher] - hold);
    const left = round2_(i.remaining - hold);
    if (left > 0.005) rows.push({ voucher: i.voucher, date: i.date, dueDate: i.dueDate, deliveryDate: i.deliveryDate, expDate: expOut_(i.expDate),
      amount: i.amount, remaining: left, pending: hold, days: Math.max(0, daysBetween_(i.expDate, today)) });
  });
  return { invoices: rows, currency: L.fx.local, customer: L.cmap[account] };
}

function getOpenInvoices(token, account, excludeRowId) {
  const user = auth_(token, 'receipts');
  assertCustomerVisible_(user, account);
  return openInvoices_(user, account, excludeRowId || '');
}

/** Removes the invoice links of a receipt (used when the receipt is edited). */
function deleteAllocations_(rowId) {
  const sh = sheet_('Allocations');
  const last = sh.getLastRow();
  if (last < 2) return;
  const hm = headerMap_(sh), idx = fieldIndex_('Allocations', hm);
  const range = sh.getRange(2, 1, last - 1, hm.headers.length);
  const values = range.getValues();
  const keep = values.filter(function (row) { return String(row[idx.paymentRowId]) !== String(rowId); });
  if (keep.length === values.length) return;
  invalidate_();
  range.clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, hm.headers.length).setValues(keep);
  invalidate_();
}

function nextReceiptNo_() {
  const rows = readTable('Settings');
  const r = rows.filter(function (x) { return x.key === 'ReceiptSeq'; })[0];
  const n = (r ? +r.value || 0 : 0) + 1;
  if (r) updateRow_('Settings', r._row, { value: n }); else appendRows('Settings', [{ key: 'ReceiptSeq', value: n }]);
  return 'RC-' + ('00000' + n).slice(-6);
}

/**
 * Records a collection: one payment transaction (credit) + links to the invoices it pays.
 * r: {account, date, voucher?, payMethod, chequeNo, chequeDate, bankName, payRef, currency, exchange,
 *     description, post, onAccount, allocations: [{voucher, amount}]}  — amounts in local currency.
 */
/**
 * Collection receipt — one customer, or several customers under the same receipt number.
 * r: { rowId | groupId (edit), date, voucher, payMethod, chequeNo, chequeDate, bankName, payRef, currency, exchange,
 *      description, post, lines: [{ account, description, allocations: [{ voucher, amount }], onAccount }] }
 * Each line may carry its own description (shown on that customer's statement); otherwise the receipt's description is used.
 * (the old single form { account, allocations, onAccount } is still accepted).
 * Each customer is stored as its own Payment row; rows of a multi-customer receipt share voucher + receiptGroup.
 */
function saveReceipt(token, r) {
  const user = auth_(token, 'receipts');
  const editing = !!(r.rowId || r.groupId);
  requireAction_(user, editing ? 'edit' : 'add', 'receipts');
  if (PAY_METHODS.indexOf(r.payMethod) === -1) throw new Error('REQUIRED_FIELDS');
  if (r.payMethod === 'Cheque' && !String(r.chequeNo || '').trim()) throw new Error('CHEQUE_REQUIRED');
  if (!r.date) throw new Error('REQUIRED_FIELDS');
  const lines = (r.lines && r.lines.length ? r.lines : [{ account: r.account, allocations: r.allocations, onAccount: r.onAccount }])
    .map(function (l) {
      return {
        account: String(l.account || '').trim(),
        description: String(l.description || '').trim(),
        allocs: (l.allocations || []).map(function (a) { return { voucher: String(a.voucher), amount: round2_(toNum_(a.amount)) }; })
          .filter(function (a) { return a.voucher && a.amount > 0; }),
        onAccount: round2_(Math.max(0, toNum_(l.onAccount)))
      };
    }).filter(function (l) { return l.account; });
  if (!lines.length) throw new Error('REQUIRED_FIELDS');
  const seenAcc = {};
  lines.forEach(function (l) {
    if (seenAcc[l.account]) throw new Error('DUPLICATE_CUSTOMER: ' + l.account);
    seenAcc[l.account] = true;
    assertCustomerVisible_(user, l.account);
  });
  return withLock_(function () {
    let old = [];
    if (editing) { // only unposted receipts can be changed
      old = r.groupId
        ? readTable('Transactions').filter(function (t) { return t.receiptGroup === r.groupId && !t.isDeleted && t.payMethod; })
        : [getById_('Transactions', r.rowId)];
      if (!old.length || old.some(function (o) { return o.isDeleted || !o.payMethod; })) throw new Error('NOT_FOUND');
      old.forEach(function (o) {
        if (o.postStatus !== 'Draft') throw new Error('POSTED_LOCKED');
        assertCustomerVisible_(user, o.account);
      });
    }
    const oldByAcc = {}, oldIds = {};
    old.forEach(function (o) { oldByAcc[o.account] = o; oldIds[o.rowId] = true; });
    let currency = '';
    lines.forEach(function (l) {
      const open = openInvoices_(user, l.account, oldByAcc[l.account] ? oldByAcc[l.account].rowId : '');
      currency = currency || open.currency;
      // An advance payment (onAccount) may be part of any receipt, with or without invoices paid in the same receipt.
      if (!l.allocs.length && !(l.onAccount > 0)) throw new Error('INVOICE_REQUIRED: ' + l.account);
      const left = {};
      open.invoices.forEach(function (i) { left[i.voucher] = round2_((left[i.voucher] || 0) + i.remaining); });
      l.allocs.forEach(function (a) {
        if (left[a.voucher] === undefined || a.amount > left[a.voucher] + 0.01) throw new Error('OVER_ALLOCATED: ' + a.voucher);
        left[a.voucher] = round2_(left[a.voucher] - a.amount);
      });
      l.total = round2_(l.allocs.reduce(function (s, a) { return s + a.amount; }, 0) + l.onAccount);
    });
    const voucher = String(r.voucher || '').trim() || (old.length ? old[0].voucher : nextReceiptNo_());
    if (readTable('Transactions').some(function (t) { return !t.isDeleted && t.payMethod && String(t.voucher) === voucher && !oldIds[t.rowId]; })) throw new Error('DUPLICATE_ID');
    const group = lines.length > 1 ? (r.groupId || (old[0] && old[0].receiptGroup) || Utilities.getUuid()) : '';
    const now = new Date(), who = user.fullName || user.username;
    const exchange = toNum_(r.exchange) || 1;
    const post = !!r.post && hasAction_(user, 'post', 'receipts');
    const cur = String(r.currency || currency || '').toUpperCase();
    const used = {}, newAllocs = [], out = [];
    lines.forEach(function (l, k) {
      const tx = {
        voucher: voucher, type: 'Payment', account: l.account, date: r.date, description: l.description || r.description || ('Collection - ' + r.payMethod),
        amountCur: round2_(l.total / exchange), currency: cur, exchange: exchange,
        creditMST: l.total, debitMST: 0, userAdd: user.username, createdById: user.userId, createdByName: who, createdAt: now,
        updatedByName: who, updatedAt: now, isDeleted: false, postStatus: post ? 'Posted' : 'Draft',
        postedBy: post ? who : '', postedAt: post ? now : '', rowId: Utilities.getUuid(),
        payMethod: r.payMethod, chequeNo: r.chequeNo || '', chequeDate: r.chequeDate || '', bankName: r.bankName || '',
        payRef: r.payRef || '', collectedBy: user.username, receiptGroup: group, lineNo: group ? k + 1 : '', advance: l.onAccount || 0
      };
      const ex = oldByAcc[l.account];
      if (ex) { // keep identity and audit fields, replace the rest and the invoice links
        ['rowId', 'userAdd', 'createdById', 'createdByName', 'createdAt', 'collectedBy'].forEach(function (f) { tx[f] = ex[f]; });
        updateRow_('Transactions', ex._row, tx);
        deleteAllocations_(tx.rowId);
        used[ex.rowId] = true;
      } else {
        appendRows('Transactions', [tx]);
      }
      l.allocs.forEach(function (a) {
        newAllocs.push({ id: Utilities.getUuid(), paymentRowId: tx.rowId, paymentVoucher: voucher, account: l.account,
          invoiceVoucher: a.voucher, amount: a.amount, date: r.date, createdBy: who, createdAt: now });
      });
      out.push(tx.rowId);
    });
    old.forEach(function (o) { // customers removed from the receipt
      if (used[o.rowId]) return;
      const row = findRow_('Transactions', o.rowId);
      if (row > -1) updateRow_('Transactions', row, { isDeleted: true, updatedByName: who, updatedAt: now });
      deleteAllocations_(o.rowId);
    });
    appendRows('Allocations', newAllocs);
    const total = round2_(lines.reduce(function (s, l) { return s + l.total; }, 0));
    if (!post && !editing) {
      const posters = readTable('Users').filter(function (u) {
        return u.active && u.username !== user.username && (u.role === 'Admin' || hasAction_(u, 'post', 'receipts'));
      }).map(function (u) { return u.username; });
      notify_(posters, 'RECEIPT_PENDING', voucher + ' — ' + fmtInt_(total) + ' — ' + who, lines[0].account);
    }
    return { rowId: out[0], rowIds: out, voucher: voucher, total: total, customers: lines.length, groupId: group, postStatus: post ? 'Posted' : 'Draft' };
  });
}

// ───────────────────────────── Invoice adjustments ─────────────────────────────
/**
 * Posted invoices of a customer with their original amount, adjustments so far, net, paid and remaining (local currency),
 * plus the adjustment history of each — for the "Invoice adjustment" form.
 */
function getInvoicesForAdjustment(token, account, excludeRowId) {
  const user = auth_(token, 'transactions');
  assertCustomerVisible_(user, account);
  const L = ledger_(user, '9999-12-31', getSettings_().LocalCurrency);
  const hist = {}, pendingDec = {};
  readTable('Transactions').forEach(function (t) {
    if (t.isDeleted || t.account !== account || !isInvAdj_(t)) return;
    const net = round2_((+t.debitMST || 0) - (+t.creditMST || 0));
    (hist[t.refInvoice] = hist[t.refInvoice] || []).push({ rowId: t.rowId, voucher: t.voucher, date: t.date, amount: net,
      description: t.description, postStatus: t.postStatus });
    if (t.postStatus === 'Draft' && t.rowId !== excludeRowId) pendingDec[t.refInvoice] = round2_((pendingDec[t.refInvoice] || 0) + net);
  });
  const rows = L.invoices.filter(function (i) { return i.account === account && isInvoice_(i); }).map(function (i) {
    return { voucher: i.voucher, date: i.date, deliveryDate: i.deliveryDate, dueDate: i.dueDate, description: i.description,
      original: round2_(i.amount - (i.adjusted || 0)), adjusted: i.adjusted || 0, net: i.amount, paid: round2_(i.amount - i.remaining),
      remaining: i.remaining, pending: pendingDec[i.voucher] || 0, history: (hist[i.voucher] || []).sort(function (a, b) { return a.date < b.date ? -1 : 1; }) };
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  return { invoices: rows, currency: L.fx.local, customer: L.cmap[account] };
}

function nextInvAdjNo_() {
  let max = 0;
  readTable('Transactions').forEach(function (t) {
    const m = String(t.voucher || '').match(/^IA-(\d+)$/);
    if (m) max = Math.max(max, +m[1]);
  });
  return 'IA-' + ('00000' + (max + 1)).slice(-6);
}

/**
 * Invoice adjustment: increases (debit) or decreases (credit) a previous invoice, e.g. services rejected after review.
 * a: { rowId (edit a draft), account, invoice, date, voucher, direction: 'increase'|'decrease', amount (local currency), description, post }
 */
function saveInvoiceAdjustment(token, a) {
  const user = auth_(token, 'transactions');
  const editing = !!a.rowId;
  requireAction_(user, editing ? 'edit' : 'add', 'transactions');
  const post = !!a.post;
  if (post) requireAction_(user, 'post', 'transactions');
  const amount = round2_(Math.abs(toNum_(a.amount)));
  if (!a.account || !a.invoice || !a.date || !(amount > 0) || ['increase', 'decrease'].indexOf(a.direction) < 0) throw new Error('REQUIRED_FIELDS');
  if (!String(a.description || '').trim()) throw new Error('REASON_REQUIRED');
  assertCustomerVisible_(user, a.account);
  return withLock_(function () {
    let existing = null;
    if (editing) {
      existing = getById_('Transactions', a.rowId);
      if (existing.isDeleted || !isInvAdj_(existing)) throw new Error('NOT_FOUND');
      if (existing.postStatus !== 'Draft') throw new Error('POSTED_LOCKED');
      assertCustomerVisible_(user, existing.account);
    }
    const info = getInvoicesForAdjustment(token, a.account, editing ? a.rowId : '');
    const inv = info.invoices.filter(function (i) { return String(i.voucher) === String(a.invoice); })[0];
    if (!inv) throw new Error('INVOICE_NOT_FOUND');
    // A decrease cannot take the invoice below zero (counting other unposted adjustments of it).
    if (a.direction === 'decrease' && amount > round2_(inv.net + inv.pending) + 0.005) throw new Error('ADJ_TOO_BIG: ' + fmtInt_(inv.net + inv.pending));
    const src = readTable('Transactions').filter(function (t) { return !t.isDeleted && t.account === a.account && String(t.voucher) === String(a.invoice) && isInvoice_(t); })[0] || {};
    const voucher = String(a.voucher || '').trim() || (existing ? existing.voucher : nextInvAdjNo_());
    if (readTable('Transactions').some(function (t) { return !t.isDeleted && String(t.voucher) === voucher && t.rowId !== a.rowId; })) throw new Error('DUPLICATE_ID');
    const now = new Date(), who = user.fullName || user.username;
    const exchange = +src.exchange || 1, inc = a.direction === 'increase';
    const tx = {
      voucher: voucher, type: INV_ADJ, account: a.account, date: a.date, description: String(a.description).trim(), refInvoice: String(a.invoice),
      dueDate: src.dueDate || '', deliveryDate: src.deliveryDate || '', currency: src.currency || info.currency, exchange: exchange,
      amountCur: round2_((inc ? -amount : amount) / exchange), debitMST: inc ? amount : 0, creditMST: inc ? 0 : amount,
      updatedByName: who, updatedAt: now, isDeleted: false, postStatus: post ? 'Posted' : 'Draft', postedBy: post ? who : '', postedAt: post ? now : ''
    };
    if (existing) updateRow_('Transactions', existing._row, tx);
    else {
      Object.assign(tx, { rowId: Utilities.getUuid(), userAdd: user.username, createdById: user.userId, createdByName: who, createdAt: now });
      appendRows('Transactions', [tx]);
    }
    return { rowId: existing ? existing.rowId : tx.rowId, voucher: voucher, newNet: round2_(inv.net + inv.pending + (inc ? amount : -amount)), postStatus: tx.postStatus };
  });
}

/** Data for printing an invoice adjustment notice. */
function getInvoiceAdjustment(token, rowId) {
  const user = auth_(token, 'transactions');
  const t = getById_('Transactions', rowId);
  if (!isInvAdj_(t)) throw new Error('NOT_FOUND');
  assertCustomerVisible_(user, t.account);
  const info = getInvoicesForAdjustment(token, t.account, '');
  return { tx: t, customer: info.customer, invoice: info.invoices.filter(function (i) { return String(i.voucher) === String(t.refInvoice); })[0] || null,
    currency: info.currency, settings: publicSettings_() };
}

/** Everything needed to print / edit a receipt voucher (all customers of a multi-customer receipt). */
function getReceipt(token, rowId) {
  const user = auth_(token, 'receipts');
  const t = getById_('Transactions', rowId);
  assertCustomerVisible_(user, t.account);
  const custs = {};
  visibleCustomers_(user).forEach(function (x) { custs[x.account] = x; });
  const alloc = allocationsByPayment_();
  let group = null;
  if (t.receiptGroup) {
    group = readTable('Transactions').filter(function (x) { return x.receiptGroup === t.receiptGroup && !x.isDeleted && x.payMethod; })
      .sort(function (a, b) { return (+a.lineNo || 0) - (+b.lineNo || 0); })
      .map(function (x) {
        if (!custs[x.account]) throw new Error('NO_PERMISSION');
        return { tx: x, customer: custs[x.account], allocations: alloc[x.rowId] || [] };
      });
  }
  return { tx: t, customer: custs[t.account], allocations: alloc[rowId] || [], group: group, settings: publicSettings_() };
}

/** Row ids of every line of the multi-customer receipts the given rows belong to. */
function withReceiptGroups_(ids) {
  const set = {}, groups = {};
  ids.forEach(function (id) { set[id] = true; });
  const tx = readTable('Transactions');
  tx.forEach(function (t) { if (set[t.rowId] && t.receiptGroup) groups[t.receiptGroup] = true; });
  tx.forEach(function (t) { if (t.receiptGroup && groups[t.receiptGroup] && !t.isDeleted) set[t.rowId] = true; });
  return Object.keys(set);
}

/** Link to the Google Sheet behind the app (admin only). Opening it still needs the sheet's own Google sharing access. */
function getSpreadsheetUrl(token) {
  const user = auth_(token);
  if (!user.isAdmin) throw new Error('NO_PERMISSION');
  return SpreadsheetApp.getActive().getUrl();
}

function publicSettings_() {
  const s = getSettings_();
  const out = {};
  ['AppName', 'CompanyName', 'CompanyAddress', 'CompanyPhone', 'CompanyEmail', 'BankDetails', 'StatementNote',
    'LocalCurrency', 'ReportCurrency', 'CompanyLogo'].forEach(function (k) { out[k] = s[k] || ''; });
  return out;
}

// ───────────────────────────── Delivery dates ─────────────────────────────
/**
 * Sets the delivery date of transactions (posted ones too: it does not change any amount).
 * sameVoucher: also every non-deleted line with the same voucher and customer.
 */
function setDeliveryDate(token, rowIds, date, sameVoucher) {
  const user = auth_(token, 'transactions');
  requireAction_(user, 'edit', 'transactions');
  const d = date ? toDate_(date) : '';
  if (date && !d) throw new Error('REQUIRED_FIELDS');
  return withLock_(function () {
    const sh = sheet_('Transactions');
    const hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
    const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length);
    const values = range.getValues();
    const allowed = {};
    visibleCustomers_(user).forEach(function (c) { allowed[c.account] = true; });
    const ids = {}, keys = {};
    rowIds.forEach(function (i) { ids[i] = true; });
    if (sameVoucher) values.forEach(function (row) {
      if (ids[String(row[idx.rowId])]) keys[String(row[idx.voucher]) + '|' + String(row[idx.account]).trim()] = true;
    });
    let n = 0;
    const now = new Date(), who = user.fullName || user.username;
    values.forEach(function (row) {
      const acc = String(row[idx.account]).trim();
      const hit = ids[String(row[idx.rowId])] || (sameVoucher && keys[String(row[idx.voucher]) + '|' + acc]);
      if (!hit || !allowed[acc] || toBool_(row[idx.isDeleted])) return;
      row[idx.deliveryDate] = d; row[idx.updatedByName] = who; row[idx.updatedAt] = now;
      n++;
    });
    if (n) { invalidate_(); range.setValues(values); }
    return n;
  });
}

// ───────────────────────────── Customer-accounts adjustments ─────────────────────────────
function nextAdjNo_() {
  const r = readTable('Settings').filter(function (x) { return x.key === 'AdjSeq'; })[0];
  const n = (r ? +r.value || 0 : 0) + 1;
  if (r) updateRow_('Settings', r._row, { value: n }); else appendRows('Settings', [{ key: 'AdjSeq', value: n }]);
  return 'ADJ-' + ('00000' + n).slice(-6);
}

/** Removes (hard) the transaction rows of an adjustment — only used while it is a draft. */
function deleteAdjLines_(id) {
  const sh = sheet_('Transactions');
  const last = sh.getLastRow();
  if (last < 2) return;
  const hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
  const range = sh.getRange(2, 1, last - 1, hm.headers.length);
  const values = range.getValues();
  const keep = values.filter(function (row) { return String(row[idx.batchId] || '') !== String(id); });
  if (keep.length === values.length) return;
  invalidate_();
  range.clearContent();
  if (keep.length) sh.getRange(2, 1, keep.length, hm.headers.length).setValues(keep);
  invalidate_();
}

function adjLines_(id) {
  const names = {};
  readTable('Customers').forEach(function (c) { names[c.account] = c.name; });
  return readTable('Transactions').filter(function (t) { return String(t.batchId) === String(id) && !t.isDeleted; })
    .sort(function (a, b) { return (+a.lineNo || 0) - (+b.lineNo || 0); })
    .map(function (t) {
      const ex = toNum_(t.exchange) || 1;
      return { lineNo: t.lineNo, account: t.account, name: names[t.account] || '', currency: t.currency, description: t.description,
        debit: round2_((+t.debitMST || 0) / ex), credit: round2_((+t.creditMST || 0) / ex),
        debitLocal: +t.debitMST || 0, creditLocal: +t.creditMST || 0, exchange: ex, rowId: t.rowId };
    });
}

function getAdjustment(token, id) {
  const user = auth_(token, 'adjustments');
  const h = getById_('Adjustments', id);
  const lines = adjLines_(id);
  lines.forEach(function (l) { assertCustomerVisible_(user, l.account); });
  return { header: h, lines: lines, settings: publicSettings_() };
}

/**
 * Saves an adjustment (new or draft edit).
 * a: { id?, date, description, post, lines: [{account, currency, description, debit, credit}] } — amounts in the line currency.
 */
function saveAdjustment(token, a) {
  const user = auth_(token, 'adjustments');
  const editing = !!a.id && a.existing;
  requireAction_(user, editing ? 'edit' : 'add', 'adjustments');
  if (!a.date) throw new Error('REQUIRED_FIELDS');
  const fx = fx_();
  const local = fx.local;
  const lines = (a.lines || []).map(function (l) {
    return { account: String(l.account || '').trim(), currency: String(l.currency || '').trim().toUpperCase(), description: String(l.description || '').trim(),
      debit: round2_(Math.max(0, toNum_(l.debit))), credit: round2_(Math.max(0, toNum_(l.credit))) };
  }).filter(function (l) { return l.account || l.debit || l.credit; });
  if (!lines.length) throw new Error('LINES_REQUIRED');
  lines.forEach(function (l, i) {
    if (!l.account) throw new Error('LINE_ACCOUNT: ' + (i + 1));
    if ((l.debit > 0) === (l.credit > 0)) throw new Error('LINE_AMOUNT: ' + (i + 1)); // exactly one side
    assertCustomerVisible_(user, l.account);
  });
  return withLock_(function () {
    let existing = null;
    if (editing) {
      existing = getById_('Adjustments', a.id);
      if (existing.status !== 'Draft') throw new Error('POSTED_LOCKED');
    }
    const id = existing ? existing.id : (String(a.id || '').trim() || nextAdjNo_());
    if (!existing && readTable('Adjustments').some(function (x) { return String(x.id) === id; })) throw new Error('DUPLICATE_ID');
    const custCur = {};
    readTable('Customers').forEach(function (c) { custCur[c.account] = String(c.currency || '').toUpperCase(); });
    const now = new Date(), who = user.fullName || user.username;
    const post = !!a.post && hasAction_(user, 'post', 'adjustments');
    const status = post ? 'Posted' : 'Draft';
    let tDr = 0, tCr = 0;
    const rows = lines.map(function (l, i) {
      const cur = l.currency || custCur[l.account] || local;
      const ex = cur === local ? 1 : (fx.rate(cur) / fx.rate(local)) || 1; // line currency → local
      const dr = round2_(l.debit * ex), cr = round2_(l.credit * ex);
      tDr += dr; tCr += cr;
      return { voucher: id, type: 'Adjustment', account: l.account, date: a.date, description: l.description || a.description || '',
        currency: cur, exchange: ex, amountCur: round2_(l.credit - l.debit), debitMST: dr, creditMST: cr,
        userAdd: user.username, createdById: user.userId, createdByName: who, createdAt: existing ? existing.createdAt : now,
        updatedByName: who, updatedAt: now, isDeleted: false, postStatus: status, postedBy: post ? who : '', postedAt: post ? now : '',
        rowId: Utilities.getUuid(), batchId: id, lineNo: i + 1 };
    });
    if (existing) deleteAdjLines_(id);
    appendRows('Transactions', rows);
    const head = { id: id, date: a.date, description: a.description || '', status: status, lines: rows.length,
      debit: round2_(tDr), credit: round2_(tCr), updatedBy: who, updatedAt: now, postedBy: post ? who : '', postedAt: post ? now : '' };
    if (existing) updateRow_('Adjustments', existing._row, head);
    else appendRows('Adjustments', [Object.assign(head, { createdBy: who, createdAt: now })]);
    return { id: id, status: status, lines: rows.length, missingRates: Object.keys(fx.missing) };
  });
}

/** Posts (or, for admins, un-posts) an adjustment with all its lines. */
function postAdjustment(token, id, unpost) {
  const user = auth_(token, 'adjustments');
  requireAction_(user, 'post', 'adjustments');
  if (unpost && !user.isAdmin) throw new Error('NO_PERMISSION');
  return withLock_(function () {
    const h = getById_('Adjustments', id);
    if (!unpost && h.status !== 'Draft') throw new Error('POSTED_LOCKED');
    const now = new Date(), who = user.fullName || user.username;
    const sh = sheet_('Transactions');
    const hm = headerMap_(sh), idx = fieldIndex_('Transactions', hm);
    const range = sh.getRange(2, 1, sh.getLastRow() - 1, hm.headers.length);
    const values = range.getValues();
    values.forEach(function (row) {
      if (String(row[idx.batchId] || '') !== String(id)) return;
      row[idx.postStatus] = unpost ? 'Draft' : 'Posted';
      row[idx.postedBy] = unpost ? '' : who;
      row[idx.postedAt] = unpost ? '' : now;
    });
    range.setValues(values);
    updateRow_('Adjustments', h._row, { status: unpost ? 'Draft' : 'Posted', postedBy: unpost ? '' : who, postedAt: unpost ? '' : now });
    return true;
  });
}

/** Deletes a draft adjustment and its lines. */
function deleteAdjustment(token, id) {
  const user = auth_(token, 'adjustments');
  requireAction_(user, 'delete', 'adjustments');
  return withLock_(function () {
    const h = getById_('Adjustments', id);
    if (h.status !== 'Draft') throw new Error('POSTED_LOCKED');
    deleteAdjLines_(id);
    const rn = findRow_('Adjustments', id);
    if (rn > 0) { invalidate_(); sheet_('Adjustments').deleteRow(rn); }
    return true;
  });
}

// ───────────────────────────── Statement sending ─────────────────────────────
function pdfFromHtml_(html, name) {
  return Utilities.newBlob(html, 'text/html', 'statement.html').getAs('application/pdf').setName(name.replace(/[\\/:*?"<>|]/g, '_') + '.pdf');
}

function logContact_(user, account, type, note) {
  appendRows('FollowUps', [{ id: Utilities.getUuid(), account: account, actionDate: new Date(), actionType: type, note: note,
    status: 'Done', createdBy: user.fullName || user.username, createdAt: new Date() }]);
}

/** Emails the statement (PDF attachment built from the page's printable HTML). */
function sendStatementEmail(token, account, o) {
  const user = auth_(token, 'statement');
  assertCustomerVisible_(user, account);
  const to = String(o.to || '').trim();
  if (!to) throw new Error('EMAIL_REQUIRED');
  const s = getSettings_();
  const esc = function (v) { return String(v || '').replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const mail = {
    to: to, subject: o.subject || 'Statement of account', name: s.CompanyName || s.AppName || 'CRM',
    htmlBody: '<div dir="' + (o.rtl ? 'rtl' : 'ltr') + '" style="font-family:Tahoma,Arial,sans-serif;font-size:14px;line-height:1.7">' +
      esc(o.message).replace(/\n/g, '<br>') + '</div>',
    attachments: [pdfFromHtml_(o.html, o.fileName || ('Statement_' + account))]
  };
  if (o.cc) mail.cc = o.cc;
  if (s.CompanyEmail) mail.replyTo = s.CompanyEmail;
  MailApp.sendEmail(mail);
  withLock_(function () { logContact_(user, account, 'Email', 'Statement sent to ' + to); });
  return { quota: MailApp.getRemainingDailyQuota() };
}

// ───────────────────────────── Messages & notifications ─────────────────────────────
function listHas_(csv, v) { return String(csv || '').split(',').map(function (x) { return x.trim(); }).indexOf(v) > -1; }
function msgToMe_(m, u) { return m.to === 'ALL' || listHas_(m.to, u); }
function msgVisible_(m, u) { return !listHas_(m.deletedBy, u) && (m.from === u || msgToMe_(m, u)); }

/** System notification (from "system"); subject is a code the client translates. */
function notify_(users, subject, body, account) {
  users = (users || []).filter(String);
  if (!users.length) return;
  appendRows('Messages', [{ id: Utilities.getUuid(), from: 'system', to: users.join(','), subject: subject, body: body || '',
    type: 'notification', account: account || '', replyTo: '', createdAt: new Date(), readBy: '', deletedBy: '' }]);
}

/** Payment promises due (today or earlier) on customers this user follows — computed live. */
function promiseAlerts_(user) {
  const today = today_();
  const mine = {};
  visibleCustomers_(user).forEach(function (c) { if (user.isAdmin || c.collector === user.username || user.scope !== 'own') mine[c.account] = c.name; });
  const own = {};
  visibleCustomers_(user).forEach(function (c) { if (c.collector === user.username) own[c.account] = true; });
  const hasOwn = Object.keys(own).length > 0;
  return readTable('FollowUps').filter(function (f) {
    return f.status === 'Open' && f.promiseDate && f.promiseDate <= today && mine[f.account] !== undefined && (!hasOwn || own[f.account]);
  }).map(function (f) {
    return { id: 'promise_' + f.id, from: 'system', subject: 'PROMISE_DUE', body: f.promiseDate + ' — ' + fmtInt_(f.promiseAmount) + (f.note ? ' — ' + f.note : ''),
      account: f.account, customerName: mine[f.account], type: 'alert', createdAt: f.promiseDate, unread: true };
  });
}

/** box: inbox | sent | alerts */
function getMessages(token, box) {
  const user = auth_(token);
  const u = user.username;
  const names = { system: 'system' };
  readTable('Users').forEach(function (x) { names[x.username] = x.fullName || x.username; });
  const cust = {};
  readTable('Customers').forEach(function (c) { cust[c.account] = c.name; });
  let rows = readTable('Messages').filter(function (m) { return msgVisible_(m, u); });
  if (box === 'sent') rows = rows.filter(function (m) { return m.from === u; });
  else if (box === 'alerts') rows = rows.filter(function (m) { return m.type === 'notification' && msgToMe_(m, u); });
  else rows = rows.filter(function (m) { return m.type !== 'notification' && m.from !== u && msgToMe_(m, u); });
  rows = rows.map(function (m) {
    return { id: m.id, from: m.from, fromName: names[m.from] || m.from, to: m.to,
      toName: m.to === 'ALL' ? 'ALL' : m.to.split(',').map(function (x) { return names[x.trim()] || x; }).join('، '),
      subject: m.subject, body: m.body, type: m.type, account: m.account, customerName: cust[m.account] || '',
      replyTo: m.replyTo, createdAt: m.createdAt, unread: m.from !== u && !listHas_(m.readBy, u) };
  });
  if (box === 'alerts') rows = promiseAlerts_(user).concat(rows);
  rows.sort(function (a, b) { return a.createdAt < b.createdAt ? 1 : -1; });
  return rows.slice(0, 500);
}

/** Whole conversation for a message; marks it read for the current user. */
function getThread(token, id) {
  const user = auth_(token);
  const u = user.username;
  const all = readTable('Messages');
  const msg = all.filter(function (m) { return m.id === id; })[0];
  if (!msg || !msgVisible_(msg, u)) throw new Error('NOT_FOUND');
  const root = msg.replyTo || msg.id;
  const names = { system: 'system' };
  readTable('Users').forEach(function (x) { names[x.username] = x.fullName || x.username; });
  const thread = all.filter(function (m) { return (m.id === root || m.replyTo === root) && msgVisible_(m, u); })
    .sort(function (a, b) { return a.createdAt < b.createdAt ? -1 : 1; })
    .map(function (m) { return { id: m.id, from: m.from, fromName: names[m.from] || m.from, to: m.to, subject: m.subject, body: m.body,
      type: m.type, account: m.account, createdAt: m.createdAt, mine: m.from === u }; });
  markRead_(u, thread.map(function (m) { return m.id; }));
  const c = readTable('Customers').filter(function (x) { return x.account === (thread[0] && thread[0].account); })[0];
  return { root: root, thread: thread, customerName: c ? c.name : '' };
}

/** Patches many message rows with one read + one write. */
function patchMessages_(fn) {
  withLock_(function () {
    const sh = sheet_('Messages');
    const last = sh.getLastRow();
    if (last < 2) return;
    const hm = headerMap_(sh), idx = fieldIndex_('Messages', hm);
    const range = sh.getRange(2, 1, last - 1, hm.headers.length);
    const values = range.getValues();
    let changed = false;
    values.forEach(function (row) { if (fn(row, idx)) changed = true; });
    if (changed) range.setValues(values);
  });
}

function markRead_(u, ids) {
  const set = {};
  ids.forEach(function (i) { set[i] = true; });
  patchMessages_(function (row, idx) {
    if (!set[String(row[idx.id])] || listHas_(row[idx.readBy], u)) return false;
    row[idx.readBy] = row[idx.readBy] ? row[idx.readBy] + ',' + u : u;
    return true;
  });
}

function markMessagesRead(token, ids) {
  const user = auth_(token);
  if (ids === 'ALL') ids = readTable('Messages').filter(function (m) { return msgToMe_(m, user.username); }).map(function (m) { return m.id; });
  markRead_(user.username, ids);
  return true;
}

function deleteMessage(token, id) {
  const u = auth_(token).username;
  patchMessages_(function (row, idx) {
    if (String(row[idx.id]) !== id || listHas_(row[idx.deletedBy], u)) return false;
    row[idx.deletedBy] = row[idx.deletedBy] ? row[idx.deletedBy] + ',' + u : u;
    return true;
  });
  return true;
}

/** m: {to: [usernames] | ['ALL'], subject, body, account, replyTo} */
function sendMessage(token, m) {
  const user = auth_(token);
  const u = user.username;
  const body = String(m.body || '').trim().slice(0, 5000);
  if (!body) throw new Error('REQUIRED_FIELDS');
  let to = (m.to || []).map(String).filter(String);
  let subject = String(m.subject || '').trim().slice(0, 200);
  let account = m.account || '';
  if (m.replyTo) { // reply goes to everyone in the conversation except me
    const all = readTable('Messages');
    const root = all.filter(function (x) { return x.id === m.replyTo; })[0];
    if (!root || !msgVisible_(root, u)) throw new Error('NOT_FOUND');
    const people = {};
    all.filter(function (x) { return x.id === root.id || x.replyTo === root.id; }).forEach(function (x) {
      people[x.from] = true;
      if (x.to === 'ALL') people.ALL = true; else x.to.split(',').forEach(function (p) { people[p.trim()] = true; });
    });
    delete people[u]; delete people.system;
    to = people.ALL ? ['ALL'] : Object.keys(people);
    subject = subject || ('Re: ' + root.subject);
    account = account || root.account;
  }
  if (!to.length) throw new Error('REQUIRED_FIELDS');
  if (to.indexOf('ALL') > -1) to = ['ALL'];
  const msg = { id: Utilities.getUuid(), from: u, to: to.join(','), subject: subject, body: body, type: 'message',
    account: account, replyTo: m.replyTo || '', createdAt: new Date(), readBy: u, deletedBy: '' };
  withLock_(function () { appendRows('Messages', [msg]); });
  return { id: msg.id };
}

/** Lightweight poll for the unread badge; does not extend an idle session. */
function getUnreadCount(token) {
  const user = auth_(token, null, true);
  const u = user.username;
  let messages = 0, alerts = 0;
  readTable('Messages').forEach(function (m) {
    if (m.from === u || !msgToMe_(m, u) || listHas_(m.readBy, u) || listHas_(m.deletedBy, u)) return;
    if (m.type === 'notification') alerts++; else messages++;
  });
  return { messages: messages, alerts: alerts + promiseAlerts_(user).length };
}

// ───────────────────────────── Ledger engine ─────────────────────────────
/**
 * Loads posted, non-deleted transactions for visible customers (amounts converted to
 * the display currency as t.dr / t.cr) and settles credits against debits FIFO
 * (oldest invoice first) to get open amounts, paid dates and aging.
 */
function ledger_(user, asOf, display) {
  const fx = fx_(display);
  const custs = visibleCustomers_(user);
  const cmap = {};
  custs.forEach(function (c) { cmap[c.account] = c; });
  const tx = [];
  readTable('Transactions').forEach(function (t0) {
    if (t0.isDeleted || t0.postStatus === 'Draft' || !cmap[t0.account]) return;
    const date = t0.date || undatedDate_(t0); // rows whose date was cleared in the sheet still count (best guess, flagged)
    if (asOf && date > asOf) return;
    const t = Object.assign({}, t0);
    if (!t0.date) { t.date = date; t.noDate = true; }
    const a = txAmounts_(t, fx);
    t.dr = a.dr; t.cr = a.cr;
    tx.push(t);
  });
  const byCust = {};
  tx.forEach(function (t) { (byCust[t.account] = byCust[t.account] || []).push(t); });
  const links = allocationsByPayment_();
  const st = getSettings_();
  const lateRule = { terms: true, fallback: st.LateFallback === 'none' ? 'none' : 'due' };
  const invoices = [], unapplied = {};
  Object.keys(byCust).forEach(function (acc) {
    const list = byCust[acc].sort(function (a, b) {
      return a.date < b.date ? -1 : a.date > b.date ? 1 : (b.dr - a.dr);
    });
    const terms = +cmap[acc].termsDays || 0;
    const invs = [], credits = [], adjs = [];
    list.forEach(function (t) {
      const net = round2_(t.dr - t.cr);
      if (isInvAdj_(t)) { adjs.push(t); return; } // applied to the original invoice below
      if (net > 0) {
        const ex = expectedDate_(t, terms, lateRule);
        invs.push({
          account: acc, voucher: t.voucher, type: t.type, date: t.date, description: t.description,
          dueDate: t.dueDate || '', deliveryDate: t.deliveryDate || '', expDate: ex.date, basis: ex.basis,
          amount: net, remaining: net, paidDate: '', lastPaymentDate: '', payments: []
        });
      } else if (net < 0) credits.push({ t: t, total: -net, left: -net });
    });
    // Invoice adjustments change the original invoice's amount (increase or decrease) before any payment is applied.
    adjs.forEach(function (t) {
      const net = round2_(t.dr - t.cr);
      const inv = invs.filter(function (i) { return String(i.voucher) === String(t.refInvoice); })[0];
      if (!inv) { // original not found (deleted / not posted): behaves like a normal debit or credit
        if (net > 0) {
          const ex = expectedDate_(Object.assign({}, t, { type: 'Invoice' }), terms, lateRule);
          invs.push({ account: acc, voucher: t.voucher, type: t.type, date: t.date, description: t.description, dueDate: t.dueDate || '',
            deliveryDate: t.deliveryDate || '', expDate: ex.date, basis: ex.basis, amount: net, remaining: net, paidDate: '', lastPaymentDate: '', payments: [] });
        } else if (net < 0) credits.push({ t: t, total: -net, left: -net });
        return;
      }
      inv.adjusted = round2_((inv.adjusted || 0) + net);
      inv.amount = round2_(inv.amount + net); inv.remaining = round2_(inv.remaining + net);
      if (inv.amount < 0) { // reduced below zero: the extra is a credit for the customer
        const extra = -inv.amount;
        inv.amount = 0; inv.remaining = 0;
        credits.push({ t: t, total: extra, left: extra });
      }
    });
    const apply = function (inv, c, a, linked) {
      a = round2_(a);
      if (a <= 0) return 0;
      inv.remaining = round2_(inv.remaining - a); c.left = round2_(c.left - a);
      const d = c.t.date > inv.date ? c.t.date : inv.date;
      if (d > inv.lastPaymentDate) inv.lastPaymentDate = d;
      inv.payments.push({ voucher: c.t.voucher, date: c.t.date, amount: a, method: c.t.payMethod || '', linked: linked });
      if (inv.remaining <= 0.005) { inv.remaining = 0; if (d > inv.paidDate) inv.paidDate = d; }
      return a;
    };
    // 1) Receipts linked to specific invoices (collection form).
    credits.forEach(function (c) {
      const al = links[c.t.rowId];
      if (!al) return;
      const localCr = Math.abs((+c.t.creditMST || 0) - (+c.t.debitMST || 0)) || c.total;
      al.forEach(function (a) {
        let amt = Math.min(c.left, a.amount * c.total / localCr);
        invs.forEach(function (inv) {
          if (amt > 0.005 && inv.remaining > 0.005 && String(inv.voucher) === String(a.invoiceVoucher)) {
            amt -= apply(inv, c, Math.min(amt, inv.remaining), true);
          }
        });
      });
    });
    // 2) Everything else: oldest invoice first (FIFO).
    credits.forEach(function (c) {
      invs.forEach(function (inv) {
        if (c.left > 0.005 && inv.remaining > 0.005) apply(inv, c, Math.min(c.left, inv.remaining), false);
      });
    });
    Array.prototype.push.apply(invoices, invs);
    credits.forEach(function (c) { if (c.t.rowId) unapplied[c.t.rowId] = c.left; }); // credit not used by any invoice yet
  });
  const balance = {};
  tx.forEach(function (t) { balance[t.account] = (balance[t.account] || 0) + t.dr - t.cr; });
  return { customers: custs, cmap: cmap, tx: tx, invoices: invoices, balance: balance, fx: fx, unapplied: unapplied };
}

/**
 * Expected collection date of an invoice — the date lateness is measured from:
 * delivery date + the customer's payment days (days late = report date − delivery date − payment days); without a delivery date
 * either the due date / date + terms (LateFallback = due) or never late (LateFallback = none).
 */
const NEVER = '9999-12-31';
function expectedDate_(t, terms, rule) {
  if (!isInvoice_(t)) return { date: NEVER, basis: 'other' }; // only invoices can be late
  if (t.deliveryDate) return { date: rule.terms ? addDays_(t.deliveryDate, terms) : t.deliveryDate, basis: 'delivery' };
  if (rule.fallback === 'none') return { date: NEVER, basis: 'none' };
  return { date: t.dueDate || addDays_(t.date, terms), basis: 'due' };
}
const expOut_ = function (d) { return d === NEVER ? '' : d; };

/** Customer transactions are invoices, payments or adjustments (plus Opening balance). Lateness applies to invoices only. */
const TX_TYPES = ['Invoice', 'Payment', 'Adjustment', 'Opening balance', 'Invoice adjustment'];
const INV_ADJ = 'Invoice adjustment';
function isInvAdj_(t) { return t.type === INV_ADJ && !!t.refInvoice; }
function isInvoice_(t) { return !t.batchId && !isOpening_(t) && /invoice|فاتور/i.test(String(t.type || '')); }

/** Transactions of type "Opening balance" always feed the opening balance column. */
function isOpening_(t) { return /opening|افتتاح/i.test(String(t.type || '')); }

/** Payments = credit lines whose type looks like a payment; falls back to all credits. */
function paymentTest_(tx) {
  const re = /pay|receipt|دفع|سداد|تحصيل|قبض/i;
  const any = tx.some(function (t) { return t.cr > 0 && re.test(t.type); });
  return function (t) { return t.cr > 0 && (!any || re.test(t.type)); };
}

function addDays_(ymd, days) {
  const d = toDate_(ymd);
  d.setDate(d.getDate() + days);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

function daysBetween_(fromYmd, toYmd) {
  return Math.round((toDate_(toYmd) - toDate_(fromYmd)) / 86400000);
}

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }

function customerFilter_(c, f) {
  if (!c) return false;
  if (f.group && c.group !== f.group) return false;
  if (f.collector === '__none') { if (c.collector) return false; } // unassigned customers
  else if (f.collector && c.collector !== f.collector) return false;
  if (f.account && c.account !== f.account) return false;
  if (f.status && c.status !== f.status) return false;
  if (f.custCurrency && String(c.currency).toUpperCase() !== String(f.custCurrency).toUpperCase()) return false;
  return true;
}

function bucket_(days) {
  return days <= 30 ? 'b1' : days <= 60 ? 'b2' : days <= 90 ? 'b3' : 'b4';
}

// ───────────────────────────── Reports ─────────────────────────────
/** Opening balance, period debit/credit and closing balance per customer. */
function reportBalances(token, f) {
  const user = auth_(token, 'balances');
  f = f || {};
  const from = f.dateFrom || '1900-01-01', to = f.dateTo || today_();
  const L = ledger_(user, to, f.currency);
  const agg = {};
  L.tx.forEach(function (t) {
    const a = agg[t.account] = agg[t.account] || { opening: 0, debit: 0, credit: 0 };
    if (t.date < from || isOpening_(t)) a.opening += t.dr - t.cr;
    else { a.debit += t.dr; a.credit += t.cr; }
  });
  const rows = L.customers.filter(function (c) { return customerFilter_(c, f); }).map(function (c) {
    const a = agg[c.account] || { opening: 0, debit: 0, credit: 0 };
    return {
      account: c.account, name: c.name, group: c.group, collector: c.collector, custCurrency: c.currency,
      opening: round2_(a.opening), debit: round2_(a.debit), credit: round2_(a.credit),
      closing: round2_(a.opening + a.debit - a.credit)
    };
  }).filter(function (r) { return !f.hideZero || r.opening || r.debit || r.credit || r.closing; })
    .sort(function (a, b) { return b.closing - a.closing; });
  return Object.assign(fxInfo_(L.fx), {
    rows: rows, from: from, to: to,
    totals: { opening: sum_(rows, 'opening'), debit: sum_(rows, 'debit'), credit: sum_(rows, 'credit'), closing: sum_(rows, 'closing') }
  });
}

/** Customer statement of account with running balance. */
function customerStatement(token, account, dateFrom, dateTo, currency) {
  const user = auth_(token);
  const pages = ['customers', 'balances', 'paid', 'overdue', 'opening', 'followup', 'collection', 'dashboard', 'credit', 'transactions', 'statement', 'receipts'];
  if (!pages.some(function (p) { return user.pageList.indexOf(p) > -1; })) throw new Error('NO_PERMISSION');
  assertCustomerVisible_(user, account);
  const from = dateFrom || '1900-01-01', to = dateTo || today_();
  const L = ledger_(user, to, currency || getSettings_().LocalCurrency);
  const cust = L.cmap[account];
  let opening = 0;
  const lines = [];
  L.tx.filter(function (t) { return t.account === account; })
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; })
    .forEach(function (t) {
      if (t.date < from || isOpening_(t)) { opening += t.dr - t.cr; return; }
      lines.push({ date: t.date, voucher: t.voucher, type: t.type, description: t.description, dueDate: t.dueDate, deliveryDate: t.deliveryDate || '',
        currency: t.currency, amountCur: t.amountCur, debit: round2_(t.dr), credit: round2_(t.cr),
        payMethod: t.payMethod || '', chequeNo: t.chequeNo || '', payRef: t.payRef || '', noDate: !!t.noDate });
    });
  let run = opening;
  lines.forEach(function (l) { run = round2_(run + l.debit - l.credit); l.balance = run; });
  // Advance payments: the amount a receipt recorded as "advance" (Advance amount column), and any other credit
  // that no invoice has used yet (e.g. a payment larger than the open invoices) — how much was used and what is left.
  const advances = [];
  L.tx.filter(function (t) { return t.account === account && t.cr > t.dr; }).forEach(function (t) {
    const crLocal = (+t.creditMST || 0) - (+t.debitMST || 0), ratio = crLocal > 0 ? (t.cr - t.dr) / crLocal : 1;
    const adv = round2_(Math.min(+t.advance || 0, crLocal) * ratio);
    const left = round2_(L.unapplied[t.rowId] || 0);
    if (adv < 0.005 && left < 0.005) return;
    const amount = adv > 0.005 ? adv : left;
    advances.push({ date: t.date, voucher: t.voucher, type: t.type, description: t.description, payMethod: t.payMethod || '',
      receipt: round2_(t.cr - t.dr), amount: amount, used: round2_(Math.max(0, amount - left)), left: Math.min(left, amount),
      kind: adv > 0.005 ? 'advance' : 'credit' });
  });
  advances.sort(function (a, b) { return a.date < b.date ? -1 : 1; });
  const advMap = {};
  advances.forEach(function (a) { advMap[a.voucher + '|' + a.date] = a.amount; });
  advances.forEach(function (a) { if (a.kind !== 'advance') delete advMap[a.voucher + '|' + a.date]; });
  lines.forEach(function (l) { const v = advMap[l.voucher + '|' + l.date]; if (v && l.credit > 0) l.advance = v; });
  const today = to < today_() ? to : today_();
  const open = L.invoices.filter(function (i) { return i.account === account && i.remaining > 0; });
  const overdue = open.filter(function (i) { return i.expDate < today; });
  const aging = { current: 0, b1: 0, b2: 0, b3: 0, b4: 0 };
  const openInvoices = open.map(function (i) {
    const days = Math.max(0, daysBetween_(i.expDate, today));
    const k = i.expDate < today ? bucket_(days) : 'current';
    aging[k] = round2_(aging[k] + i.remaining);
    return { voucher: i.voucher, date: i.date, dueDate: i.dueDate, deliveryDate: i.deliveryDate, expDate: expOut_(i.expDate),
      amount: i.amount, paid: round2_(i.amount - i.remaining), remaining: i.remaining, days: i.expDate < today ? days : 0,
      payments: i.payments.map(function (p) { return p.voucher; }).join('، ') };
  });
  return Object.assign(fxInfo_(L.fx), {
    customer: cust, from: dateFrom || '', to: to, opening: round2_(opening), closing: round2_(run), lines: lines,
    periodDebit: sum_(lines, 'debit'), periodCredit: sum_(lines, 'credit'),
    aging: aging, openInvoices: openInvoices, settings: publicSettings_(), advances: advances,
    advanceTotal: round2_(sum_(advances, 'amount')), advanceLeft: round2_(sum_(advances, 'left')),
    openAmount: sum_(open, 'remaining'), overdueAmount: sum_(overdue, 'remaining'),
    maxDays: overdue.reduce(function (m, i) { return Math.max(m, daysBetween_(i.expDate, today)); }, 0),
    followUps: readTable('FollowUps').filter(function (x) { return x.account === account; })
      .sort(function (a, b) { return a.actionDate < b.actionDate ? 1 : -1; }).slice(0, 20)
  });
}

/** Invoices fully settled within the period. */
function reportPaidInvoices(token, f) {
  const user = auth_(token, 'paid');
  f = f || {};
  const from = f.dateFrom || '1900-01-01', to = f.dateTo || today_();
  const L = ledger_(user, to, f.currency);
  const rows = L.invoices.filter(function (i) {
    return i.paidDate && i.paidDate >= from && i.paidDate <= to && customerFilter_(L.cmap[i.account], f);
  }).map(function (i) {
    const c = L.cmap[i.account];
    return {
      account: i.account, name: c.name, collector: c.collector, voucher: i.voucher, date: i.date,
      dueDate: i.dueDate, deliveryDate: i.deliveryDate, expDate: expOut_(i.expDate), paidDate: i.paidDate, amount: i.amount,
      lateDays: i.basis === 'none' || i.basis === 'other' ? 0 : Math.max(0, daysBetween_(i.expDate, i.paidDate)),
      payVouchers: i.payments.map(function (p) { return p.voucher; }).join('، '),
      methods: i.payments.map(function (p) { return p.method; }).filter(function (m, k, a) { return m && a.indexOf(m) === k; }).join('، '),
      linked: i.payments.some(function (p) { return p.linked; })
    };
  }).sort(function (a, b) { return a.paidDate < b.paidDate ? 1 : -1; });
  const onTime = rows.filter(function (r) { return r.lateDays === 0; }).length;
  return Object.assign(fxInfo_(L.fx), { rows: rows, totals: { amount: sum_(rows, 'amount'), count: rows.length, onTime: onTime, late: rows.length - onTime } });
}

/**
 * Invoice delivery performance — compares, for each posted invoice of the period, the DUE DATE with the DELIVERY DATE:
 *   delivery days = delivery date − due date (negative = delivered before the due date; undelivered: until the report date).
 *   Invoices without a due date fall back to the invoice date (flagged noDue). The period filter uses the same base date.
 * Statuses: onTime (delivered ≤ target days after the due date), lateDlv (delivered later), pending (not delivered, still within target),
 *           overdueDlv (not delivered, past target). "afterDue" = delivered after the due date.
 * Grouped by collector to evaluate the collection team.
 */
function reportDelivery(token, f) {
  const user = auth_(token, 'delivery');
  return delivery_(user, f || {});
}
function delivery_(user, f, L) {
  const from = f.dateFrom || today_().slice(0, 4) + '-01-01', to = f.dateTo || today_(), asOf = today_() < to ? today_() : to;
  const target = Math.max(0, Math.round(+f.target >= 0 && f.target !== '' && f.target != null ? +f.target : +(getSettings_().DeliveryTargetDays || 7)));
  L = L || ledger_(user, to, f.currency);
  const band = function (r) {
    if (!r.deliveryDate) return 'bNone';
    const d = r.dlvDays;
    return d < 0 ? 'bEarly' : d <= 3 ? 'b0' : d <= 7 ? 'b1' : d <= 15 ? 'b2' : d <= 30 ? 'b3' : 'b4';
  };
  const baseOf = function (i) { return i.dueDate || i.date; };
  let rows = L.invoices.filter(function (i) {
    const b = baseOf(i);
    return !isOpening_(i) && b >= from && b <= to && customerFilter_(L.cmap[i.account], f);
  }).map(function (i) {
    const c = L.cmap[i.account], delivered = !!i.deliveryDate, base = baseOf(i);
    const dlvDays = daysBetween_(base, delivered ? i.deliveryDate : asOf); // signed: < 0 = before the due date
    const status = delivered ? (dlvDays <= target ? 'onTime' : 'lateDlv') : (dlvDays <= target ? 'pending' : 'overdueDlv');
    const paid = i.remaining <= 0.005 && !!i.paidDate, exp = expOut_(i.expDate);
    const lateBasis = i.basis !== 'none' && i.basis !== 'other' && exp;
    const r = {
      account: i.account, name: c.name, collector: c.collector, voucher: i.voucher, amount: i.amount, remaining: i.remaining,
      date: i.date, deliveryDate: i.deliveryDate || '', dueDate: i.dueDate || '', expDate: exp, paidDate: paid ? i.paidDate : '',
      base: base, noDue: !i.dueDate, dlvDays: dlvDays, status: status, afterDue: delivered && i.dueDate && dlvDays > 0 ? dlvDays : 0,
      payDays: delivered && paid ? Math.max(0, daysBetween_(i.deliveryDate, i.paidDate)) : '',
      payLate: lateBasis ? Math.max(0, daysBetween_(exp, paid ? i.paidDate : asOf)) : 0
    };
    r.band = band(r);
    return r;
  });
  if (f.dlvStatus === 'delivered') rows = rows.filter(function (r) { return r.deliveryDate; });
  else if (f.dlvStatus === 'undelivered') rows = rows.filter(function (r) { return !r.deliveryDate; });
  else if (f.dlvStatus === 'afterDue') rows = rows.filter(function (r) { return r.afterDue > 0; });
  else if (f.dlvStatus) rows = rows.filter(function (r) { return r.status === f.dlvStatus; });
  rows.sort(function (a, b) { return a.base < b.base ? 1 : a.base > b.base ? -1 : String(a.voucher) < String(b.voucher) ? 1 : -1; });
  const agg = function (list) {
    const dl = list.filter(function (r) { return r.deliveryDate; }), pd = list.filter(function (r) { return r.payDays !== ''; });
    const avg = function (a, k) { return a.length ? Math.round(sum_(a, k) / a.length * 10) / 10 : 0; };
    const cnt = function (st) { return list.filter(function (r) { return r.status === st; }).length; };
    const o = {
      count: list.length, amount: round2_(sum_(list, 'amount')), delivered: dl.length, undelivered: list.length - dl.length,
      onTime: cnt('onTime'), lateDlv: cnt('lateDlv'), pending: cnt('pending'), overdueDlv: cnt('overdueDlv'),
      afterDue: list.filter(function (r) { return r.afterDue > 0; }).length,
      early: list.filter(function (r) { return r.deliveryDate && r.dlvDays < 0; }).length,
      noDue: list.filter(function (r) { return r.noDue; }).length,
      undeliveredAmt: round2_(sum_(list.filter(function (r) { return !r.deliveryDate; }), 'amount')),
      avgDlv: avg(dl, 'dlvDays'), maxDlv: list.reduce(function (m, r) { return Math.max(m, r.dlvDays); }, 0),
      paid: pd.length, avgPay: avg(pd, 'payDays'), paidOnTime: pd.filter(function (r) { return r.payLate === 0; }).length
    };
    o.onTimeRate = list.length ? Math.round(o.onTime / list.length * 1000) / 10 : 0;
    return o;
  };
  const byCol = {};
  rows.forEach(function (r) { (byCol[r.collector || ''] = byCol[r.collector || ''] || []).push(r); });
  const collectors = Object.keys(byCol).map(function (k) { return Object.assign({ collector: k }, agg(byCol[k])); })
    .sort(function (a, b) { return a.onTimeRate - b.onTimeRate || b.count - a.count; });
  const bands = { bEarly: 0, b0: 0, b1: 0, b2: 0, b3: 0, b4: 0, bNone: 0 };
  rows.forEach(function (r) { bands[r.band]++; });
  return Object.assign(fxInfo_(L.fx), { from: from, to: to, asOf: asOf, target: target, rows: rows, collectors: collectors, bands: bands, totals: agg(rows) });
}

/**
 * Opening-balance collection delay — follows each debit "Opening balance" across the years:
 * how much was collected from it (oldest-first settlement), in which year, what is left and for how long.
 * Age = report date − opening balance date (or until it was fully paid).
 */
function reportOpeningAging(token, f) {
  const user = auth_(token, 'opening');
  return openingAging_(user, f || {});
}
function openingAging_(user, f, L) {
  const asOf = f.asOf || today_();
  const status = f.obStatus === undefined ? 'open' : f.obStatus; // f.status is the customer status filter
  L = L || ledger_(user, asOf, f.currency);
  const all = L.invoices.filter(function (i) {
    return isOpening_(i) && customerFilter_(L.cmap[i.account], f) && (!f.year || String(i.date).slice(0, 4) === String(f.year));
  });
  const band = function (d) { return d <= 365 ? 'y1' : d <= 730 ? 'y2' : d <= 1095 ? 'y3' : 'y4'; };
  const rows = all.map(function (i) {
    const c = L.cmap[i.account];
    const open = i.remaining > 0.005;
    const days = Math.max(0, daysBetween_(i.date, open ? asOf : i.paidDate));
    return {
      account: i.account, name: c.name, group: c.group, collector: c.collector, phone: c.phone,
      voucher: i.voucher, date: i.date, year: String(i.date).slice(0, 4), amount: i.amount,
      collected: round2_(i.amount - i.remaining), remaining: open ? i.remaining : 0,
      rate: i.amount ? Math.round((i.amount - i.remaining) / i.amount * 100) : 0,
      lastPaymentDate: i.lastPaymentDate, paidDate: open ? '' : i.paidDate, days: days,
      years: Math.round(days / 365 * 10) / 10, band: band(days), status: open ? 'open' : 'paid', payments: i.payments
    };
  });
  // year of the opening balance × year the money came in
  const payYears = {}, byYear = {};
  rows.forEach(function (r) {
    const y = byYear[r.year] = byYear[r.year] || { year: r.year, count: 0, customers: {}, amount: 0, collected: 0, remaining: 0, open: 0, byPayYear: {} };
    y.count++; y.customers[r.account] = true;
    y.amount = round2_(y.amount + r.amount); y.collected = round2_(y.collected + r.collected); y.remaining = round2_(y.remaining + r.remaining);
    if (r.status === 'open') y.open++;
    r.payments.forEach(function (p) {
      const py = String(p.date).slice(0, 4);
      payYears[py] = true;
      y.byPayYear[py] = round2_((y.byPayYear[py] || 0) + p.amount);
    });
  });
  const years = Object.keys(byYear).sort().map(function (k) {
    const y = byYear[k];
    return { year: y.year, count: y.count, customers: Object.keys(y.customers).length, open: y.open, amount: y.amount, collected: y.collected,
      remaining: y.remaining, rate: y.amount ? Math.round(y.collected / y.amount * 100) : 0, byPayYear: y.byPayYear };
  });
  const listed = rows.filter(function (r) { return !status || r.status === status; })
    .sort(function (a, b) { return b.remaining - a.remaining || b.days - a.days; });
  listed.forEach(function (r) { delete r.payments; });
  const bands = { y1: 0, y2: 0, y3: 0, y4: 0 };
  rows.forEach(function (r) { if (r.remaining) bands[r.band] = round2_(bands[r.band] + r.remaining); });
  const openRows = rows.filter(function (r) { return r.status === 'open'; });
  return Object.assign(fxInfo_(L.fx), {
    asOf: asOf, rows: listed, years: years, payYears: Object.keys(payYears).sort(), bands: bands,
    totals: { amount: sum_(rows, 'amount'), collected: sum_(rows, 'collected'), remaining: sum_(rows, 'remaining'),
      rate: sum_(rows, 'amount') ? Math.round(sum_(rows, 'collected') / sum_(rows, 'amount') * 100) : 0,
      count: rows.length, open: openRows.length,
      avgYears: openRows.length ? Math.round(openRows.reduce(function (a, r) { return a + r.days; }, 0) / openRows.length / 365 * 10) / 10 : 0 }
  });
}

/** Open invoices past their expected collection (due) date. */
function reportOverdue(token, f) {
  const user = auth_(token, 'overdue');
  return overdue_(user, f || {});
}

function overdue_(user, f, L) {
  const asOf = f.asOf || today_();
  L = L || ledger_(user, asOf, f.currency);
  const minDays = +f.minDays || 1;
  const lastFollow = {};
  readTable('FollowUps').forEach(function (x) {
    if (!lastFollow[x.account] || x.actionDate > lastFollow[x.account].actionDate) lastFollow[x.account] = x;
  });
  const rows = L.invoices.filter(function (i) {
    return i.remaining > 0 && i.expDate < asOf && customerFilter_(L.cmap[i.account], f);
  }).map(function (i) {
    const c = L.cmap[i.account];
    const days = daysBetween_(i.expDate, asOf);
    return {
      account: i.account, name: c.name, group: c.group, collector: c.collector, phone: c.phone, email: c.email,
      voucher: i.voucher, date: i.date, dueDate: i.dueDate, deliveryDate: i.deliveryDate, expDate: i.expDate, basis: i.basis,
      amount: i.amount, remaining: i.remaining,
      days: days, bucket: bucket_(days), lastPaymentDate: i.lastPaymentDate,
      lastFollowUp: lastFollow[i.account] ? lastFollow[i.account].actionDate : '',
      promiseDate: lastFollow[i.account] ? lastFollow[i.account].promiseDate : ''
    };
  }).filter(function (r) { return r.days >= minDays && (!f.voucher || String(r.voucher).toLowerCase().indexOf(String(f.voucher).toLowerCase()) > -1); })
    .sort(function (a, b) { return b.days - a.days; });
  const buckets = { b1: 0, b2: 0, b3: 0, b4: 0 };
  rows.forEach(function (r) { buckets[r.bucket] = round2_(buckets[r.bucket] + r.remaining); });
  const byCust = {};
  rows.forEach(function (r) {
    const s = byCust[r.account] = byCust[r.account] || {
      account: r.account, name: r.name, collector: r.collector, phone: r.phone, email: r.email,
      count: 0, remaining: 0, maxDays: 0, lastFollowUp: r.lastFollowUp, promiseDate: r.promiseDate
    };
    s.count++; s.remaining = round2_(s.remaining + r.remaining); s.maxDays = Math.max(s.maxDays, r.days);
  });
  const customers = Object.keys(byCust).map(function (k) { return byCust[k]; })
    .sort(function (a, b) { return b.remaining - a.remaining; });
  return Object.assign(fxInfo_(L.fx), {
    asOf: asOf, rows: rows, customers: customers, buckets: buckets,
    noDelivery: L.invoices.filter(function (i) { return i.remaining > 0 && i.basis !== 'other' && !i.deliveryDate && customerFilter_(L.cmap[i.account], f); }).length,
    totals: { remaining: sum_(rows, 'remaining'), count: rows.length, customers: customers.length,
      avgDays: rows.length ? Math.round(rows.reduce(function (s, r) { return s + r.days; }, 0) / rows.length) : 0 }
  });
}

/** Follow-up page: overdue customers + promises due. */
function getFollowUpBoard(token, f) {
  const user = auth_(token, 'followup');
  const od = overdue_(user, f || {});
  const today = today_();
  const due = readTable('FollowUps').filter(function (x) { return x.status === 'Open' && x.promiseDate && x.promiseDate <= today; });
  return Object.assign(fxInfo_(fx_(f && f.currency)), { customers: od.customers, totals: od.totals, promisesDue: due.length });
}

/** Collection team dashboard: per collector → companies, overdue, days late. */
function reportCollection(token, f) {
  const user = auth_(token, 'collection');
  f = f || {};
  const asOf = f.asOf || today_();
  const L = ledger_(user, asOf, f.currency);
  const od = overdue_(user, { asOf: asOf, group: f.group }, L);
  const users = {};
  readTable('Users').forEach(function (u) { users[u.username] = u.fullName || u.username; });
  const monthStart = asOf.slice(0, 8) + '01';
  const isPay = paymentTest_(L.tx);
  const collected = {};
  L.tx.forEach(function (t) { if (t.date >= monthStart && isPay(t)) collected[t.account] = (collected[t.account] || 0) + t.cr; });
  const team = {};
  L.customers.filter(function (c) { return !f.group || c.group === f.group; }).forEach(function (c) {
    const key = c.collector || '';
    const m = team[key] = team[key] || {
      collector: key, name: key ? (users[key] || key) : '', customers: 0, balance: 0, overdue: 0,
      overdueInvoices: 0, overdueCustomers: 0, maxDays: 0, sumDays: 0, collectedMTD: 0, companies: []
    };
    m.customers++;
    m.balance = round2_(m.balance + (L.balance[c.account] || 0));
    m.collectedMTD = round2_(m.collectedMTD + (collected[c.account] || 0));
  });
  od.customers.forEach(function (oc) {
    const m = team[oc.collector || ''];
    if (!m) return;
    m.overdue = round2_(m.overdue + oc.remaining);
    m.overdueInvoices += oc.count;
    m.overdueCustomers++;
    m.maxDays = Math.max(m.maxDays, oc.maxDays);
    m.companies.push({ account: oc.account, name: oc.name, remaining: oc.remaining, maxDays: oc.maxDays, count: oc.count,
      lastFollowUp: oc.lastFollowUp, balance: round2_(L.balance[oc.account] || 0) });
  });
  od.rows.forEach(function (r) { const m = team[r.collector || '']; if (m) m.sumDays += r.days; });
  const rows = Object.keys(team).map(function (k) {
    const m = team[k];
    m.avgDays = m.overdueInvoices ? Math.round(m.sumDays / m.overdueInvoices) : 0;
    m.companies.sort(function (a, b) { return b.maxDays - a.maxDays; });
    delete m.sumDays;
    return m;
  }).filter(function (m) { return !f.collector || m.collector === f.collector; })
    .sort(function (a, b) { return b.overdue - a.overdue; });
  return Object.assign(fxInfo_(L.fx), { rows: rows, buckets: od.buckets,
    totals: { overdue: sum_(rows, 'overdue'), balance: sum_(rows, 'balance'), collectedMTD: sum_(rows, 'collectedMTD') } });
}

/** Customers whose balance (in the customer's own currency) exceeds the credit limit. */
function reportCreditLimit(token, f) {
  const user = auth_(token, 'credit');
  f = f || {};
  const asOf = f.asOf || today_();
  // Work from local-currency amounts (exact for local-currency customers, one conversion for others).
  const L = ledger_(user, asOf, getSettings_().LocalCurrency);
  const fb = fx_();
  const od = overdue_(user, { asOf: asOf }, L);
  const odMap = {};
  od.customers.forEach(function (c) { odMap[c.account] = c; });
  const threshold = f.threshold === '' || f.threshold === undefined ? 100 : +f.threshold;
  const rows = L.customers.filter(function (c) { return customerFilter_(c, f) && (+c.creditLimit > 0 || f.includeNoLimit); }).map(function (c) {
    const ccy = String(c.currency || L.fx.local).toUpperCase();
    const bal = round2_(L.fx.to(L.balance[c.account] || 0, ccy));
    const limit = +c.creditLimit || 0;
    const o = odMap[c.account];
    return {
      account: c.account, name: c.name, group: c.group, collector: c.collector, currency: ccy, creditLimit: limit,
      balance: bal, excess: round2_(Math.max(0, bal - limit)), available: round2_(limit - bal),
      pct: limit ? Math.round(bal / limit * 100) : (bal > 0 ? 999 : 0),
      overdue: o ? round2_(L.fx.to(o.remaining, ccy)) : 0, maxDays: o ? o.maxDays : 0, status: c.status
    };
  }).filter(function (r) { return r.pct >= threshold; })
    .sort(function (a, b) { return b.pct - a.pct; });
  const byCcy = {};
  rows.forEach(function (r) {
    const x = byCcy[r.currency] = byCcy[r.currency] || { currency: r.currency, customers: 0, excess: 0, limit: 0, balance: 0 };
    x.customers++; x.excess = round2_(x.excess + r.excess); x.limit = round2_(x.limit + r.creditLimit); x.balance = round2_(x.balance + r.balance);
  });
  const excessBase = round2_(rows.reduce(function (s, r) { return s + fb.conv(r.excess, r.currency); }, 0));
  const info = fxInfo_(fb);
  info.missingRates = Object.keys(Object.assign({}, L.fx.missing, fb.missing));
  return Object.assign(info, {
    rows: rows, byCurrency: Object.keys(byCcy).map(function (k) { return byCcy[k]; }),
    totals: { customers: rows.length, exceeded: rows.filter(function (r) { return r.excess > 0; }).length, excessBase: excessBase }
  });
}

/**
 * Collections in a period by payment method and collector.
 * Collector = user who recorded the receipt; for imported D365 payments = the customer's collector.
 */
function reportCollections(token, f) {
  return collections_(auth_(token, 'collections'), f || {});
}

function collections_(user, f, L) {
  const from = f.dateFrom || today_().slice(0, 8) + '01', to = f.dateTo || today_();
  L = L || ledger_(user, to, f.currency);
  const isPay = paymentTest_(L.tx);
  const names = {};
  readTable('Users').forEach(function (u) { names[u.username] = u.fullName || u.username; });
  const rows = L.tx.filter(function (t) {
    return t.date >= from && t.date <= to && isPay(t) && customerFilter_(L.cmap[t.account], { group: f.group, account: f.account });
  }).map(function (t) {
    const c = L.cmap[t.account];
    return { voucher: t.voucher, date: t.date, account: t.account, name: c.name, group: c.group,
      collector: t.collectedBy || c.collector || '', method: PAY_METHODS.indexOf(t.payMethod) > -1 ? t.payMethod : 'Other',
      amount: round2_(t.cr), chequeNo: t.chequeNo || '', chequeDate: t.chequeDate || '', bankName: t.bankName || '', payRef: t.payRef || '' };
  }).filter(function (r) {
    return (!f.collector || r.collector === f.collector) && (!f.method || r.method === f.method);
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  const byCol = {}, byMethod = { Cash: 0, Cheque: 0, Transfer: 0, Other: 0 };
  rows.forEach(function (r) {
    const x = byCol[r.collector] = byCol[r.collector] || { collector: r.collector, name: r.collector ? (names[r.collector] || r.collector) : '',
      Cash: 0, Cheque: 0, Transfer: 0, Other: 0, total: 0, count: 0, customers: {} };
    x[r.method] = round2_(x[r.method] + r.amount);
    x.total = round2_(x.total + r.amount);
    x.count++;
    x.customers[r.account] = true;
    byMethod[r.method] = round2_(byMethod[r.method] + r.amount);
  });
  const collectors = Object.keys(byCol).map(function (k) {
    const x = byCol[k]; x.customers = Object.keys(x.customers).length; return x;
  }).sort(function (a, b) { return b.total - a.total; });
  return Object.assign(fxInfo_(L.fx), { from: from, to: to, rows: rows, collectors: collectors, byMethod: byMethod,
    totals: { total: sum_(rows, 'amount'), count: rows.length } });
}

/**
 * Collector performance over a period (customers grouped by their assigned collector):
 * opening balance + period invoices = due; collected (payments); other credits; remaining = closing balance.
 */
function reportPerformance(token, f) {
  return performance_(auth_(token, 'performance'), f || {});
}

function performance_(user, f, L, od) {
  const from = f.dateFrom || today_().slice(0, 8) + '01', to = f.dateTo || today_();
  L = L || ledger_(user, to, f.currency);
  const isPay = paymentTest_(L.tx);
  od = od || overdue_(user, { asOf: to }, L);
  const odMap = {};
  od.customers.forEach(function (c) { odMap[c.account] = c; });
  const names = {};
  readTable('Users').forEach(function (u) { names[u.username] = u.fullName || u.username; });
  const agg = {};
  L.tx.forEach(function (t) {
    const a = agg[t.account] = agg[t.account] || { opening: 0, invoiced: 0, collected: 0, otherCredits: 0 };
    if (t.date < from || isOpening_(t)) { a.opening += t.dr - t.cr; return; }
    a.invoiced += t.dr;
    if (isPay(t)) a.collected += t.cr; else a.otherCredits += t.cr;
  });
  const team = {};
  L.customers.filter(function (c) { return customerFilter_(c, { group: f.group, collector: f.collector }); }).forEach(function (c) {
    const k = c.collector || '';
    const m = team[k] = team[k] || { collector: k, name: k ? (names[k] || k) : '', companies: 0, activeCompanies: 0, opening: 0, invoiced: 0,
      due: 0, collected: 0, otherCredits: 0, remaining: 0, overdue: 0, overdueCustomers: 0, maxDays: 0, list: [] };
    const a = agg[c.account] || { opening: 0, invoiced: 0, collected: 0, otherCredits: 0 };
    const due = a.opening + a.invoiced, rem = due - a.collected - a.otherCredits;
    const o = odMap[c.account];
    m.companies++;
    if (a.opening || a.invoiced || a.collected || a.otherCredits) m.activeCompanies++;
    m.opening += a.opening; m.invoiced += a.invoiced; m.due += due; m.collected += a.collected;
    m.otherCredits += a.otherCredits; m.remaining += rem;
    if (o) { m.overdue += o.remaining; m.overdueCustomers++; m.maxDays = Math.max(m.maxDays, o.maxDays); }
    if (due || a.collected || rem) m.list.push({ account: c.account, name: c.name, opening: round2_(a.opening), invoiced: round2_(a.invoiced),
      due: round2_(due), collected: round2_(a.collected), otherCredits: round2_(a.otherCredits), remaining: round2_(rem),
      overdue: o ? o.remaining : 0, maxDays: o ? o.maxDays : 0, rate: due > 0 ? Math.round(a.collected / due * 100) : 0 });
  });
  const rows = Object.keys(team).map(function (k) {
    const m = team[k];
    ['opening', 'invoiced', 'due', 'collected', 'otherCredits', 'remaining', 'overdue'].forEach(function (x) { m[x] = round2_(m[x]); });
    m.rate = m.due > 0 ? Math.round(m.collected / m.due * 100) : 0;
    m.list.sort(function (a, b) { return b.remaining - a.remaining; });
    return m;
  }).sort(function (a, b) { return b.collected - a.collected; });
  const T = {};
  ['companies', 'opening', 'invoiced', 'due', 'collected', 'otherCredits', 'remaining', 'overdue'].forEach(function (x) { T[x] = round2_(rows.reduce(function (s, r) { return s + r[x]; }, 0)); });
  T.rate = T.due > 0 ? Math.round(T.collected / T.due * 100) : 0;
  return Object.assign(fxInfo_(L.fx), { from: from, to: to, rows: rows, totals: T });
}

/** Main dashboard KPIs (display currency) + cards per customer currency. */
function getDashboard(token, currency) {
  const user = auth_(token, 'dashboard');
  const today = today_();
  const L = ledger_(user, today, currency);
  const od = overdue_(user, { asOf: today }, L);
  const receivable = Object.keys(L.balance).reduce(function (s, a) { return s + L.balance[a]; }, 0);
  const monthStart = today.slice(0, 8) + '01';
  const months = [];
  const base = toDate_(monthStart);
  for (let i = 5; i >= 0; i--) {
    const d = new Date(base.getFullYear(), base.getMonth() - i, 1);
    months.push({ key: Utilities.formatDate(d, TZ, 'yyyy-MM'), label: Utilities.formatDate(d, TZ, 'MMM'), debit: 0, credit: 0 });
  }
  const mIdx = {};
  months.forEach(function (m, i) { mIdx[m.key] = i; });
  const isPay = paymentTest_(L.tx);
  let collectedMTD = 0;
  L.tx.forEach(function (t) {
    const i = mIdx[t.date.slice(0, 7)];
    if (i !== undefined && !isOpening_(t)) { months[i].debit += t.dr; if (isPay(t)) months[i].credit += t.cr; }
    if (t.date >= monthStart && isPay(t)) collectedMTD += t.cr;
  });
  months.forEach(function (m) { m.debit = round2_(m.debit); m.credit = round2_(m.credit); });
  const drafts = readTable('Transactions').filter(function (t) { return !t.isDeleted && t.postStatus === 'Draft' && L.cmap[t.account]; }).length;
  const odMap = {};
  od.customers.forEach(function (x) { odMap[x.account] = x; });
  const top = Object.keys(L.balance).map(function (a) {
    const c = L.cmap[a], o = odMap[a];
    return { account: a, name: c.name, collector: c.collector, group: c.group, custCurrency: c.currency, balance: round2_(L.balance[a]),
      overdue: o ? o.remaining : 0, maxDays: o ? o.maxDays : 0 };
  }).sort(function (a, b) { return b.balance - a.balance; }).slice(0, 10);
  // Cards per customer currency: balances shown in each customer's own currency,
  // converted from local-currency amounts to avoid double-conversion rounding.
  const LL = L.fx.display === L.fx.local ? L : ledger_(user, today, L.fx.local);
  const odL = LL === L ? odMap : {};
  if (LL !== L) overdue_(user, { asOf: today }, LL).customers.forEach(function (x) { odL[x.account] = x; });
  const byCcy = {};
  LL.customers.forEach(function (c) {
    const ccy = String(c.currency || LL.fx.local || LL.fx.base).toUpperCase();
    const x = byCcy[ccy] = byCcy[ccy] || { currency: ccy, customers: 0, balance: 0, overdue: 0, overdueCustomers: 0, creditOver: 0 };
    const bal = LL.fx.to(LL.balance[c.account] || 0, ccy);
    x.customers++;
    x.balance += bal;
    if (odL[c.account]) { x.overdue += LL.fx.to(odL[c.account].remaining, ccy); x.overdueCustomers++; }
    if (+c.creditLimit > 0 && bal > +c.creditLimit) x.creditOver++;
  });
  const byCurrency = Object.keys(byCcy).map(function (k) {
    const x = byCcy[k]; x.balance = round2_(x.balance); x.overdue = round2_(x.overdue); return x;
  }).sort(function (a, b) { return b.customers - a.customers; });
  return Object.assign(fxInfo_(L.fx), {
    kpi: {
      customers: L.customers.length,
      active: L.customers.filter(function (c) { return c.status !== 'Blocked' && c.status !== 'Inactive'; }).length,
      receivable: round2_(receivable), overdue: od.totals.remaining, overdueCustomers: od.totals.customers,
      collectedMTD: round2_(collectedMTD), drafts: drafts, avgDays: od.totals.avgDays,
      creditOver: byCurrency.reduce(function (s, x) { return s + x.creditOver; }, 0)
    },
    months: months, buckets: od.buckets, top: top, byCurrency: byCurrency,
    // Month-to-date collections by method / collector and collector performance.
    collections: (function () { const c = collections_(user, { dateFrom: monthStart, dateTo: today }, L);
      return { byMethod: c.byMethod, collectors: c.collectors, totals: c.totals }; })(),
    performance: (function () { const pf = performance_(user, { dateFrom: monthStart, dateTo: today }, L, od);
      return { rows: pf.rows.map(function (r) { const o = Object.assign({}, r); delete o.list; return o; }), totals: pf.totals }; })(),
    // Opening-balance collection delay (all years): totals, age bands, per-year summary, top unpaid.
    opening: (function () { const o = openingAging_(user, { asOf: today, obStatus: 'open' }, L);
      return { totals: o.totals, bands: o.bands, years: o.years.map(function (y) { return { year: y.year, count: y.count, open: y.open, amount: y.amount,
        collected: y.collected, remaining: y.remaining, rate: y.rate }; }), top: o.rows.slice(0, 5) }; })(),
    // Invoice delivery performance, current year: totals, day bands, collectors, oldest undelivered.
    delivery: (function () { const v = delivery_(user, { dateFrom: today.slice(0, 4) + '-01-01', dateTo: today }, L);
      return { from: v.from, to: v.to, target: v.target, totals: v.totals, bands: v.bands, collectors: v.collectors,
        pending: v.rows.filter(function (r) { return !r.deliveryDate; }).sort(function (a, b) { return b.dlvDays - a.dlvDays; }).slice(0, 5) }; })()
  });
}

// ───────────────────────────── Demo data ─────────────────────────────
function loadDemoData() {
  setup();
  const groups = [{ groupId: 'CORP', groupName: 'Corporate' }, { groupId: 'GOV', groupName: 'Government' }, { groupId: 'RET', groupName: 'Retail' }];
  appendRows('CustomerGroups', groups);
  appendRows('Currencies', [{ code: 'SAR', name: 'Saudi Riyal', rate: 1, active: true }, { code: 'USD', name: 'US Dollar', rate: 3.75, active: true },
    { code: 'EUR', name: 'Euro', rate: 4.05, active: true }]);
  const salt = Utilities.getUuid();
  appendRows('Users', [{
    userId: Utilities.getUuid(), username: 'collector1', fullName: 'Ahmed Collector', email: '',
    passwordHash: hash_('collector123', salt), salt: salt, role: 'User',
    pages: 'dashboard,customers,overdue,followup,collection', canAdd: true, canEdit: true,
    canDelete: false, canPost: false, isCollector: true, scope: 'own', active: true, createdAt: new Date()
  }]);
  const names = ['Al Noor Trading', 'Gulf Steel Co.', 'Riyadh Medical', 'Desert Foods', 'Blue Sea Logistics', 'Najd Contracting', 'Ministry Supplies', 'Smart Retail'];
  const custs = names.map(function (n, i) {
    return {
      account: 'C' + (1001 + i), name: n, group: groups[i % 3].groupId, currency: ['SAR', 'SAR', 'USD'][i % 3], contactPerson: 'Contact ' + (i + 1),
      phone: '05' + (50000000 + i * 1111), email: 'ar' + (i + 1) + '@example.com', address: 'Street ' + (i + 10),
      city: ['Riyadh', 'Jeddah', 'Dammam'][i % 3], country: 'SA', creditLimit: 100000, termsDays: 30,
      collector: i % 2 ? 'collector1' : 'admin', status: 'Active', createdAt: new Date(2025, 0, 1 + i)
    };
  });
  appendRows('Customers', custs);
  const tx = [];
  const now = new Date();
  custs.forEach(function (c, ci) {
    for (let k = 0; k < 8; k++) {
      const d = new Date(now.getFullYear(), now.getMonth() - 7 + k, 3 + ci);
      const amt = 5000 + ((ci * 37 + k * 53) % 20) * 1000;
      tx.push({ voucher: 'INV-' + c.account + '-' + k, type: 'Invoice', account: c.account, date: d, description: 'Sales invoice',
        dueDate: new Date(d.getTime() + 30 * 86400000), amountCur: -amt, currency: 'SAR', exchange: 1, debitMST: amt, creditMST: 0 });
      if (k < 8 - (ci % 4) - 1) {
        const p = new Date(d.getTime() + (20 + ci * 6) * 86400000);
        if (p < now) tx.push({ voucher: 'PAY-' + c.account + '-' + k, type: 'Payment', account: c.account, date: p, description: 'Customer payment',
          amountCur: amt, currency: 'SAR', exchange: 1, debitMST: 0, creditMST: amt });
      }
    }
  });
  tx.forEach(function (t) {
    t.rowId = Utilities.getUuid(); t.postStatus = 'Posted'; t.isDeleted = false;
    t.createdByName = 'D365 import'; t.createdAt = new Date(); t.userAdd = 'admin';
  });
  appendRows('Transactions', tx);
  return 'Demo data loaded';
}
