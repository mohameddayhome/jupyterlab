/**
 * نظام تخطيط وإدارة المهام والمشروعات - الإدارة المالية
 * المرحلة الأولى: التهيئة + الدخول + المهام + المشروعات + تقرير الإنجاز
 */

/* ===================== الإعدادات العامة ===================== */
const APP = {
  NAME: 'نظام تخطيط وإدارة المهام - الإدارة المالية',
  SESSION_SECONDS: 6 * 60 * 60,   // مدة الجلسة: 6 ساعات (الحد الأقصى للـ Cache)
  MAX_ATTEMPTS: 5,                // محاولات الدخول قبل القفل
  LOCK_SECONDS: 15 * 60,          // مدة القفل بعد تجاوز المحاولات
  DATA_ROWS: 1000                 // عدد الصفوف المجهزة بالتنسيق والتحقق
};

const SH = {
  USERS: 'المستخدمين',
  TASKS: 'المهام',
  PROJECTS: 'المشروعات',
  LISTS: 'القوائم',
  LOG: 'سجل_النشاط',
  REPORT: 'تقرير_الإنجاز',
  SUBTASKS: 'المهام_الفرعية',
  PHASES: 'مراحل_المشروعات',
  EMPLOYEES: 'الموظفون',
  EMP_REPORT: 'تقرير_الموظفين'
};

const SCHEMA = {
  USERS: ['اسم المستخدم', 'كلمة المرور (مشفرة)', 'الملح', 'الاسم الكامل', 'البريد الإلكتروني', 'الدور', 'نشط', 'آخر دخول'],
  TASKS: ['المعرف', 'المهمة', 'تاريخ البداية', 'تاريخ النهاية', 'الفترة بالأيام', 'المكلف بالمهمة', 'المتبقي (يوم)', 'نسبة الإنجاز', 'الحالة', 'ملاحظات', 'أنشئ بواسطة', 'تاريخ الإنشاء', 'تاريخ الإنجاز الفعلي', 'المدة الفعلية (يوم)', 'الفرق عن المقدر (يوم)'],
  PROJECTS: ['المعرف', 'اسم المشروع', 'تبويب المشروع', 'التكلفة التقديرية', 'تاريخ البدء', 'تاريخ الانتهاء', 'المدة الكلية (يوم)', 'الفترة المتبقية (يوم)', 'الموظف المسئول', 'نسبة الإنجاز', 'الحالة', 'أنشئ بواسطة', 'تاريخ الإنشاء', 'تاريخ الإنجاز الفعلي', 'المدة الفعلية (يوم)', 'الفرق عن المقدر (يوم)'],
  SUBTASKS: ['المعرف', 'معرف المهمة', 'المهمة الفرعية', 'الوزن النسبي', 'تاريخ البداية', 'تاريخ النهاية', 'المكلف', 'نسبة الإنجاز', 'الحالة', 'الترتيب', 'ملاحظات', 'تاريخ الإنجاز الفعلي'],
  PHASES: ['المعرف', 'معرف المشروع', 'اسم المرحلة', 'الوزن النسبي', 'تاريخ البدء', 'تاريخ الانتهاء', 'المسئول', 'نسبة الإنجاز', 'الحالة', 'الترتيب', 'التكلفة التقديرية', 'تاريخ الإنجاز الفعلي'],
  EMPLOYEES: ['الكود', 'اسم الموظف', 'الوظيفة', 'القسم', 'البريد الإلكتروني', 'الهاتف', 'نشط'],
  LISTS: ['تبويب المشروعات', 'الأدوار', 'الحالات'],
  LOG: ['التاريخ', 'اسم المستخدم', 'الحدث', 'التفاصيل']
};

// ألوان مستوحاة من Dynamics 365
const C = {
  header: '#002050', headerText: '#FFFFFF', band: '#F3F6FB', line: '#E1DFDD',
  done: '#0078D4', plan: '#C7E0F4', behind: '#FFD966', late: '#F1A7A9', today: '#FFB900'
};

const ROLES = ['admin', 'editor', 'viewer'];

// العناصر الفرعية: المهام الفرعية للمهمة، والمراحل للمشروع
const CHILD = {
  tasks: { sheet: SH.SUBTASKS, schema: 'SUBTASKS', prefix: 'SUB', extra: 'notes', one: 'المهمة الفرعية', many: 'المهام الفرعية', parent: 'المهمة' },
  projects: { sheet: SH.PHASES, schema: 'PHASES', prefix: 'PH', extra: 'cost', one: 'المرحلة', many: 'المراحل', parent: 'المشروع' }
};
const AR_MONTHS = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];

/* ===================== تطبيق الويب ===================== */
function doGet() {
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(APP.NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/* ===================== قائمة الشيت ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚙️ نظام المهام')
    .addItem('1) تهيئة النظام (إنشاء الشيتات والحقول)', 'setupApp')
    .addItem('2) إضافة بيانات تجريبية', 'seedSampleData')
    .addSeparator()
    .addItem('تقرير الإنجاز - أسبوعي', 'buildGanttWeekly')
    .addItem('تقرير الإنجاز - شهري', 'buildGanttMonthly')
    .addItem('تقرير الإنجاز - ربع سنوي', 'buildGanttQuarterly')
    .addItem('تقرير المهام الفرعية حسب الموظف', 'buildEmpReportMenu')
    .addSeparator()
    .addItem('رابط التطبيق', 'showAppUrl')
    .addItem('إعادة تعيين حساب admin', 'resetAdmin')
    .addToUi();
}

function showAppUrl() {
  const url = ScriptApp.getService().getUrl();
  uiAlert_(url ? 'رابط التطبيق:\n' + url : 'لم يتم نشر التطبيق بعد. من المحرر: نشر ← نشر جديد ← تطبيق ويب.');
}

/* ===================== التهيئة: إنشاء الشيتات والحقول والجداول ===================== */
function setupApp() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) ss = SpreadsheetApp.create(APP.NAME);
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());

  const users = ensureSheet_(ss, SH.USERS, SCHEMA.USERS);
  const tasks = ensureSheet_(ss, SH.TASKS, SCHEMA.TASKS);
  const projects = ensureSheet_(ss, SH.PROJECTS, SCHEMA.PROJECTS);
  const lists = ensureSheet_(ss, SH.LISTS, SCHEMA.LISTS);
  const subtasks = ensureSheet_(ss, SH.SUBTASKS, SCHEMA.SUBTASKS);
  const phases = ensureSheet_(ss, SH.PHASES, SCHEMA.PHASES);
  const log = ensureSheet_(ss, SH.LOG, SCHEMA.LOG);
  const emps = ensureSheet_(ss, SH.EMPLOYEES, SCHEMA.EMPLOYEES);
  if (!ss.getSheetByName(SH.REPORT)) ss.insertSheet(SH.REPORT).setRightToLeft(true);

  seedLists_(lists);
  formatUsers_(users);
  formatEmployees_(emps);
  formatTasks_(tasks, emps);
  formatProjects_(projects, emps, lists);
  formatChildren_(subtasks, emps, false);
  formatChildren_(phases, emps, true);
  formatSheet_(lists, [200, 140, 140]);
  formatSheet_(log, [160, 140, 160, 360]);
  log.getRange('A2:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');

  // إنشاء مدير النظام الافتراضي
  if (findRow_(users, 'admin', false) < 0) {
    createUser_({ username: 'admin', password: 'Admin@123', fullName: 'مدير النظام', email: '', role: 'admin', active: true });
  }

  // تكويد الموظفين مبدئيًا من المستخدمين الحاليين
  if (lastDataRow_(emps) < 2) {
    const names = readUsers_().filter(u => u.active).map(u => u.fullName).filter(String);
    if (names.length) emps.getRange(2, 1, names.length, 7).setValues(names.map((n, i) => ['EMP-' + ('000' + (i + 1)).slice(-3), n, '', 'الإدارة المالية', '', '', true]));
  }

  // حذف الورقة الافتراضية الفارغة
  ['Sheet1', 'ورقة1', 'الورقة1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  ss.setActiveSheet(tasks);
  log_('system', 'تهيئة النظام', 'تم إنشاء/تحديث الشيتات');
  uiAlert_('تمت تهيئة النظام بنجاح ✅\n\nبيانات الدخول الافتراضية:\nاسم المستخدم: admin\nكلمة المرور: Admin@123\n\nغيّر كلمة المرور بعد أول دخول.');
}

function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  cols_(sh, headers.length);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

function formatSheet_(sh, widths) {
  const n = widths.length, rows = APP.DATA_ROWS;
  sh.setRightToLeft(true);
  sh.setFrozenRows(1);
  if (sh.getMaxRows() < rows) sh.insertRowsAfter(sh.getMaxRows(), rows - sh.getMaxRows());
  if (sh.getMaxColumns() > n) sh.deleteColumns(n + 1, sh.getMaxColumns() - n);
  widths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  sh.getBandings().forEach(b => b.remove());
  sh.getRange(1, 1, rows, n).applyRowBanding(SpreadsheetApp.BandingTheme.BLUE, true, false)
    .setHeaderRowColor(C.header).setFirstRowColor('#FFFFFF').setSecondRowColor(C.band);

  sh.getRange(1, 1, 1, n).setFontColor(C.headerText).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 38);
  sh.getRange(2, 1, rows - 1, n).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('middle');
}

/** التأكد من وجود عدد كافٍ من الأعمدة (للترقية من إصدار سابق) */
function cols_(sh, n) {
  if (sh.getMaxColumns() < n) sh.insertColumnsAfter(sh.getMaxColumns(), n - sh.getMaxColumns());
  return sh;
}

function formatEmployees_(sh) {
  formatSheet_(sh, [100, 220, 180, 180, 220, 130, 70]);
  sh.getRange('G2:G').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  sh.getRange('A2:A').setFontColor('#605E5C').setHorizontalAlignment('center');
  sh.getRange('B2:B').setFontColor('#0078D4').setFontWeight('bold');
}

function varianceRules_(sh, a1) {
  const r = sh.getRange(a1);
  return [
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#FDE7E9').setFontColor('#A4262C').setBold(true).setRanges([r]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThanOrEqualTo(0).setBackground('#DFF6DD').setFontColor('#107C10').setBold(true).setRanges([r]).build()
  ];
}

function formatUsers_(sh) {
  formatSheet_(sh, [140, 120, 120, 200, 220, 110, 70, 160]);
  sh.hideColumns(2, 2); // إخفاء كلمة المرور والملح
  sh.getRange('F2:F').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(ROLES, true).setAllowInvalid(false).build());
  // مسح أي قيم مربعات اختيار في الصفوف الفارغة (من إصدار سابق) ثم تطبيق تحقق المربع فقط
  const g = sh.getRange(2, 1, APP.DATA_ROWS - 1, 7).getValues();
  g.forEach((r, i) => { if (!r[0] && r[6] !== '') sh.getRange(i + 2, 7).clearContent(); });
  sh.getRange('G2:G').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
  sh.getRange('H2:H').setNumberFormat('yyyy-mm-dd hh:mm');
  protectWarning_(sh, 'بيانات المستخدمين - يفضل التعديل من التطبيق');
}

function formatTasks_(sh, emps) {
  formatSheet_(sh, [95, 300, 110, 110, 95, 170, 95, 95, 110, 250, 140, 140, 120, 100, 110]);
  const dv = () => SpreadsheetApp.newDataValidation();
  sh.getRange('C2:D').setDataValidation(dv().requireDate().setAllowInvalid(false).setHelpText('أدخل تاريخًا صحيحًا').build());
  sh.getRange('H2:H').setDataValidation(dv().requireNumberBetween(0, 1).setAllowInvalid(false).setHelpText('من 0% إلى 100%').build());
  sh.getRange('F2:F').setDataValidation(dv().requireValueInRange(emps.getRange('B2:B'), true).setAllowInvalid(true).build());
  sh.getRange('M2:M').setDataValidation(dv().requireDate().setAllowInvalid(false).build()).setNumberFormat('yyyy-mm-dd');
  sh.getRange('N2:O').setNumberFormat('0').setHorizontalAlignment('center');
  sh.getRange('C2:D').setNumberFormat('yyyy-mm-dd');
  sh.getRange('E2:E').setNumberFormat('0');
  sh.getRange('G2:G').setNumberFormat('0');
  sh.getRange('H2:H').setNumberFormat('0%');
  sh.getRange('L2:L').setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange('A2:A').setFontColor('#605E5C');
  sh.getRange('B2:B').setFontColor('#0078D4').setFontWeight('bold');
  sh.getRange('C2:I').setHorizontalAlignment('center');
  sh.setConditionalFormatRules(statusRules_(sh, 'I2:I', 'H2:H').concat(varianceRules_(sh, 'O2:O')));
}

function formatProjects_(sh, emps, lists) {
  formatSheet_(sh, [95, 280, 150, 140, 110, 110, 100, 110, 170, 95, 110, 140, 140, 120, 100, 110]);
  const dv = () => SpreadsheetApp.newDataValidation();
  sh.getRange('C2:C').setDataValidation(dv().requireValueInRange(lists.getRange('A2:A'), true).setAllowInvalid(false).build());
  sh.getRange('D2:D').setDataValidation(dv().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).build());
  sh.getRange('E2:F').setDataValidation(dv().requireDate().setAllowInvalid(false).build());
  sh.getRange('I2:I').setDataValidation(dv().requireValueInRange(emps.getRange('B2:B'), true).setAllowInvalid(true).build());
  sh.getRange('N2:N').setDataValidation(dv().requireDate().setAllowInvalid(false).build()).setNumberFormat('yyyy-mm-dd');
  sh.getRange('O2:P').setNumberFormat('0').setHorizontalAlignment('center');
  sh.getRange('J2:J').setDataValidation(dv().requireNumberBetween(0, 1).setAllowInvalid(false).build());
  sh.getRange('D2:D').setNumberFormat('#,##0.00');
  sh.getRange('E2:F').setNumberFormat('yyyy-mm-dd');
  sh.getRange('G2:H').setNumberFormat('0');
  sh.getRange('J2:J').setNumberFormat('0%');
  sh.getRange('M2:M').setNumberFormat('yyyy-mm-dd hh:mm');
  sh.getRange('A2:A').setFontColor('#605E5C');
  sh.getRange('B2:B').setFontColor('#0078D4').setFontWeight('bold');
  sh.getRange('E2:K').setHorizontalAlignment('center');
  sh.setConditionalFormatRules(statusRules_(sh, 'K2:K', 'J2:J').concat(varianceRules_(sh, 'P2:P')));
}

function formatChildren_(sh, emps, isPhase) {
  formatSheet_(sh, [100, 100, 280, 95, 110, 110, 170, 95, 110, 70, isPhase ? 140 : 250, 120]);
  const dv = () => SpreadsheetApp.newDataValidation();
  sh.getRange('D2:D').setDataValidation(dv().requireNumberBetween(0, 1).setAllowInvalid(false).setHelpText('الوزن من 0% إلى 100%').build());
  sh.getRange('E2:F').setDataValidation(dv().requireDate().setAllowInvalid(false).build());
  sh.getRange('G2:G').setDataValidation(dv().requireValueInRange(emps.getRange('B2:B'), true).setAllowInvalid(true).build());
  sh.getRange('L2:L').setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('center');
  sh.getRange('H2:H').setDataValidation(dv().requireNumberBetween(0, 1).setAllowInvalid(false).build());
  sh.getRange('D2:D').setNumberFormat('0%');
  sh.getRange('H2:H').setNumberFormat('0%');
  sh.getRange('E2:F').setNumberFormat('yyyy-mm-dd');
  sh.getRange('J2:J').setNumberFormat('0');
  if (isPhase) sh.getRange('K2:K').setNumberFormat('#,##0.00');
  sh.getRange('A2:B').setFontColor('#605E5C');
  sh.getRange('C2:C').setFontColor('#0078D4').setFontWeight('bold');
  sh.getRange('D2:J').setHorizontalAlignment('center');
  sh.setConditionalFormatRules(statusRules_(sh, 'I2:I', 'H2:H'));
  protectWarning_(sh, 'يُفضّل التعديل من التطبيق حتى تُحسب نسبة الإنجاز تلقائيًا');
}

function statusRules_(sh, statusA1, progressA1) {
  const r = sh.getRange(statusA1);
  const rule = (txt, bg, fg) => SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(txt).setBackground(bg).setFontColor(fg).setBold(true).setRanges([r]).build();
  return [
    rule('مكتملة', '#DFF6DD', '#107C10'),
    rule('متأخرة', '#FDE7E9', '#A4262C'),
    rule('قيد التنفيذ', '#DEECF9', '#005A9E'),
    rule('لم تبدأ', '#F3F2F1', '#605E5C'),
    SpreadsheetApp.newConditionalFormatRule().setRanges([sh.getRange(progressA1)])
      .setGradientMinpointWithValue('#FFFFFF', SpreadsheetApp.InterpolationType.NUMBER, '0')
      .setGradientMaxpointWithValue('#9FD89F', SpreadsheetApp.InterpolationType.NUMBER, '1').build()
  ];
}

function seedLists_(sh) {
  if (lastDataRow_(sh) > 1) return;
  const cats = ['موازنة', 'حسابات عامة', 'خزينة', 'مراجعة داخلية', 'ضرائب', 'مشتريات', 'تحول رقمي', 'أخرى'];
  const roles = ['admin', 'editor', 'viewer'];
  const stats = ['لم تبدأ', 'قيد التنفيذ', 'متأخرة', 'مكتملة'];
  const rows = cats.map((c, i) => [c, roles[i] || '', stats[i] || '']);
  sh.getRange(2, 1, rows.length, 3).setValues(rows);
}

function protectWarning_(sh, desc) {
  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  sh.protect().setDescription(desc).setWarningOnly(true);
}

/* ===================== بيانات تجريبية ===================== */
function seedSampleData() {
  const t = today_();
  const d = n => fmtDate_(new Date(t.getFullYear(), t.getMonth(), t.getDate() + n));
  const me = 'مدير النظام';
  saveTaskFull_({ name: 'إعداد تقرير فائض شهر 12', start: d(-10), end: d(10), assignee: me, progress: 0, notes: '' }, [
    { name: 'قيد الرواتب', weight: 30, owner: me, start: d(-10), end: d(-5), progress: 100 },
    { name: 'قيد الإيراد', weight: 20, owner: me, start: d(-6), end: d(0), progress: 100 },
    { name: 'قيد المصروفات', weight: 30, owner: me, start: d(-2), end: d(6), progress: 40 },
    { name: 'مراجعة التقرير واعتماده', weight: 20, owner: me, start: d(6), end: d(10), progress: 0 }
  ], me);
  saveProjectFull_({ name: 'بناء مدرسة', category: 'أخرى', cost: 5000000, start: d(-60), end: d(240), responsible: me, progress: 0 }, [
    { name: 'مرحلة الحفر', weight: 30, owner: me, start: d(-60), end: d(-20), progress: 100, extra: 900000 },
    { name: 'مرحلة الردم', weight: 10, owner: me, start: d(-20), end: d(10), progress: 60, extra: 300000 },
    { name: 'مرحلة الإنشاءات الخرسانية', weight: 40, owner: me, start: d(10), end: d(160), progress: 0, extra: 2600000 },
    { name: 'مرحلة التشطيبات', weight: 20, owner: me, start: d(160), end: d(240), progress: 0, extra: 1200000 }
  ], me);

  [
    ['إعداد الموازنة التقديرية للعام القادم', -40, 20, 'مدير النظام', 60],
    ['مطابقة كشوف الحسابات البنكية', -10, 5, 'مدير النظام', 80],
    ['إقفال الحسابات الشهرية', -5, 3, 'مدير النظام', 40],
    ['مراجعة مستندات الصرف', -30, -3, 'مدير النظام', 70],
    ['إعداد الإقرار الضريبي الربع سنوي', 5, 25, 'مدير النظام', 0],
    ['تحديث سجل الأصول الثابتة', -60, -15, 'مدير النظام', 100]
  ].forEach(r => upsertTask_({ name: r[0], start: d(r[1]), end: d(r[2]), assignee: r[3], progress: r[4], notes: '' }, me));

  [
    ['تطبيق نظام ERP للحسابات', 'تحول رقمي', 1500000, -90, 120, 35],
    ['تطوير منظومة التحصيل الإلكتروني', 'خزينة', 450000, -30, 60, 20],
    ['حوكمة إجراءات المشتريات', 'مشتريات', 120000, -120, -10, 85],
    ['أتمتة تقارير الموازنة', 'موازنة', 250000, 15, 150, 0]
  ].forEach(r => upsertProject_({ name: r[0], category: r[1], cost: r[2], start: d(r[3]), end: d(r[4]), responsible: me, progress: r[5] }, me));

  uiAlert_('تمت إضافة بيانات تجريبية ✅');
}

/* ===================== الدخول والجلسات ===================== */
function login(username, password) {
  username = String(username || '').trim().toLowerCase();
  if (!username || !password) throw new Error('أدخل اسم المستخدم وكلمة المرور');

  const cache = CacheService.getScriptCache();
  const attemptsKey = 'att_' + username;
  const attempts = Number(cache.get(attemptsKey) || 0);
  if (attempts >= APP.MAX_ATTEMPTS) throw new Error('تم قفل الحساب مؤقتًا بسبب محاولات خاطئة متكررة. حاول بعد 15 دقيقة.');

  const sh = sheet_(SH.USERS);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (String(r[0]).trim().toLowerCase() !== username) continue;
    if (r[6] !== true) throw new Error('هذا الحساب غير مفعل. تواصل مع مدير النظام.');
    if (hash_(password, r[2]) !== r[1]) break;

    cache.remove(attemptsKey);
    sh.getRange(i + 1, 8).setValue(new Date());
    const user = { username: r[0], fullName: r[3], email: r[4], role: r[5] };
    const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
    cache.put('s_' + token, JSON.stringify(user), APP.SESSION_SECONDS);
    log_(user.username, 'تسجيل دخول', '');
    return { token: token, user: user };
  }
  cache.put(attemptsKey, String(attempts + 1), APP.LOCK_SECONDS);
  log_(username, 'محاولة دخول فاشلة', '');
  throw new Error('اسم المستخدم أو كلمة المرور غير صحيحة');
}

function logout(token) {
  try {
    const u = session_(token);
    log_(u.username, 'تسجيل خروج', '');
  } catch (e) { /* الجلسة منتهية بالفعل */ }
  CacheService.getScriptCache().remove('s_' + token);
  return true;
}

function changePassword(token, oldPass, newPass) {
  const u = session_(token);
  checkPassword_(newPass);
  const sh = sheet_(SH.USERS);
  const row = findRow_(sh, u.username, true);
  const r = sh.getRange(row, 1, 1, 3).getValues()[0];
  if (hash_(oldPass, r[2]) !== r[1]) throw new Error('كلمة المرور الحالية غير صحيحة');
  const salt = Utilities.getUuid();
  sh.getRange(row, 2, 1, 2).setValues([[hash_(newPass, salt), salt]]);
  log_(u.username, 'تغيير كلمة المرور', '');
  return true;
}

function session_(token) {
  if (!token) throw new Error('SESSION_EXPIRED');
  const cache = CacheService.getScriptCache();
  const raw = cache.get('s_' + token);
  if (!raw) throw new Error('SESSION_EXPIRED');
  cache.put('s_' + token, raw, APP.SESSION_SECONDS); // تمديد الجلسة مع كل نشاط
  return JSON.parse(raw);
}

function requireRole_(token, roles) {
  const u = session_(token);
  if (roles && roles.indexOf(u.role) < 0) throw new Error('ليس لديك صلاحية لتنفيذ هذا الإجراء');
  return u;
}

function hash_(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + password, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

function checkPassword_(p) {
  if (!p || String(p).length < 8) throw new Error('كلمة المرور يجب ألا تقل عن 8 أحرف');
}

/* ===================== تحميل البيانات للتطبيق ===================== */
function getBootstrap(token) {
  const user = session_(token);
  return {
    user: user,
    tasks: readTasks_(),
    projects: readProjects_(),
    subtasks: readChildren_('tasks'),
    phases: readChildren_('projects'),
    employees: readEmployees_(),
    people: peopleNames_(),
    categories: readCategories_(),
    sheetUrl: getSS_().getUrl(),
    today: fmtDate_(today_())
  };
}

/* ===================== المهام ===================== */
function saveTask(token, t, subs) {
  const u = requireRole_(token, ['admin', 'editor']);
  const isNew = !t.id;
  const id = withLock_(() => saveTaskFull_(t, subs || [], u.fullName));
  log_(u.username, isNew ? 'إضافة مهمة' : 'تعديل مهمة', t.name + ' (' + (subs || []).length + ' مهام فرعية)');
  return { id: id, list: readTasks_(), subs: readChildren_('tasks') };
}

function saveTaskFull_(t, subs, by) {
  checkDates_(t.start, t.end);
  if (subs.length) t.progress = validateChildren_('tasks', t, subs);
  const id = upsertTask_(t, by);
  replaceChildren_('tasks', id, subs);
  return id;
}

function deleteTask(token, id) {
  const u = requireRole_(token, ['admin', 'editor']);
  withLock_(() => {
    const sh = sheet_(SH.TASKS);
    sh.deleteRow(findRow_(sh, id, true));
    replaceChildren_('tasks', id, []);
  });
  log_(u.username, 'حذف مهمة', id);
  return { list: readTasks_(), subs: readChildren_('tasks') };
}

function upsertTask_(t, byName) {
  if (!t.name || !String(t.name).trim()) throw new Error('اسم المهمة مطلوب');
  checkDates_(t.start, t.end);
  const sh = cols_(sheet_(SH.TASKS), SCHEMA.TASKS.length);
  let row = t.id ? findRow_(sh, t.id, false) : -1;
  let createdBy = byName, createdAt = new Date(), oldActual = '';
  if (row > 0) {
    const old = sh.getRange(row, 11, 1, 3).getValues()[0];
    createdBy = old[0]; createdAt = old[1]; oldActual = old[2];
  } else {
    row = lastDataRow_(sh) + 1;
    t.id = nextId_(sh, 'TSK');
  }
  const r = row;
  sh.getRange(r, 1, 1, SCHEMA.TASKS.length).setValues([[
    t.id,
    safe_(t.name),
    parseDate_(t.start),
    parseDate_(t.end),
    `=IF(AND(ISNUMBER(C${r}),ISNUMBER(D${r})),D${r}-C${r}+1,"")`,
    safe_(t.assignee),
    `=IF(ISNUMBER(D${r}),IF(N(H${r})>=1,0,MAX(0,D${r}-TODAY())),"")`,
    clampPct_(t.progress) / 100,
    `=IF(B${r}="","",IF(N(H${r})>=1,"مكتملة",IF(TODAY()<C${r},"لم تبدأ",IF(TODAY()>D${r},"متأخرة","قيد التنفيذ"))))`,
    safe_(t.notes),
    createdBy,
    createdAt,
    actualDate_(t.progress, t.actualEnd, oldActual, t.start),
    `=IF(AND(ISNUMBER(C${r}),ISNUMBER(M${r})),M${r}-C${r}+1,"")`,
    `=IF(AND(ISNUMBER(N${r}),ISNUMBER(E${r})),N${r}-E${r},"")`
  ]]);
  return t.id;
}

function readTasks_() {
  const sh = cols_(sheet_(SH.TASKS), SCHEMA.TASKS.length);
  SpreadsheetApp.flush();
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SCHEMA.TASKS.length).getValues().filter(r => r[0]).map(r => withActual_({
    id: r[0], name: r[1], start: fmtDate_(r[2]), end: fmtDate_(r[3]), duration: num_(r[4]),
    assignee: r[5], remaining: num_(r[6]), progress: Math.round(Number(r[7] || 0) * 100),
    status: r[8], notes: r[9], createdBy: r[10], createdAt: fmtDateTime_(r[11]), actualEnd: fmtDate_(r[12])
  }));
}

/* ===================== المشروعات ===================== */
function saveProject(token, p, phases) {
  const u = requireRole_(token, ['admin', 'editor']);
  const isNew = !p.id;
  const id = withLock_(() => saveProjectFull_(p, phases || [], u.fullName));
  log_(u.username, isNew ? 'إضافة مشروع' : 'تعديل مشروع', p.name + ' (' + (phases || []).length + ' مراحل)');
  return { id: id, list: readProjects_(), subs: readChildren_('projects') };
}

function saveProjectFull_(p, phases, by) {
  checkDates_(p.start, p.end);
  if (phases.length) p.progress = validateChildren_('projects', p, phases);
  const id = upsertProject_(p, by);
  replaceChildren_('projects', id, phases);
  return id;
}

function deleteProject(token, id) {
  const u = requireRole_(token, ['admin', 'editor']);
  withLock_(() => {
    const sh = sheet_(SH.PROJECTS);
    sh.deleteRow(findRow_(sh, id, true));
    replaceChildren_('projects', id, []);
  });
  log_(u.username, 'حذف مشروع', id);
  return { list: readProjects_(), subs: readChildren_('projects') };
}

function upsertProject_(p, byName) {
  if (!p.name || !String(p.name).trim()) throw new Error('اسم المشروع مطلوب');
  if (Number(p.cost) < 0) throw new Error('التكلفة التقديرية لا يمكن أن تكون سالبة');
  checkDates_(p.start, p.end);
  const sh = cols_(sheet_(SH.PROJECTS), SCHEMA.PROJECTS.length);
  let row = p.id ? findRow_(sh, p.id, false) : -1;
  let createdBy = byName, createdAt = new Date(), oldActual = '';
  if (row > 0) {
    const old = sh.getRange(row, 12, 1, 3).getValues()[0];
    createdBy = old[0]; createdAt = old[1]; oldActual = old[2];
  } else {
    row = lastDataRow_(sh) + 1;
    p.id = nextId_(sh, 'PRJ');
  }
  const r = row;
  sh.getRange(r, 1, 1, SCHEMA.PROJECTS.length).setValues([[
    p.id,
    safe_(p.name),
    safe_(p.category),
    Number(p.cost || 0),
    parseDate_(p.start),
    parseDate_(p.end),
    `=IF(AND(ISNUMBER(E${r}),ISNUMBER(F${r})),F${r}-E${r}+1,"")`,
    `=IF(ISNUMBER(F${r}),IF(N(J${r})>=1,0,MAX(0,F${r}-TODAY())),"")`,
    safe_(p.responsible),
    clampPct_(p.progress) / 100,
    `=IF(B${r}="","",IF(N(J${r})>=1,"مكتملة",IF(TODAY()<E${r},"لم تبدأ",IF(TODAY()>F${r},"متأخرة","قيد التنفيذ"))))`,
    createdBy,
    createdAt,
    actualDate_(p.progress, p.actualEnd, oldActual, p.start),
    `=IF(AND(ISNUMBER(E${r}),ISNUMBER(N${r})),N${r}-E${r}+1,"")`,
    `=IF(AND(ISNUMBER(O${r}),ISNUMBER(G${r})),O${r}-G${r},"")`
  ]]);
  return p.id;
}

function readProjects_() {
  const sh = cols_(sheet_(SH.PROJECTS), SCHEMA.PROJECTS.length);
  SpreadsheetApp.flush();
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, SCHEMA.PROJECTS.length).getValues().filter(r => r[0]).map(r => withActual_({
    id: r[0], name: r[1], category: r[2], cost: Number(r[3] || 0), start: fmtDate_(r[4]), end: fmtDate_(r[5]),
    duration: num_(r[6]), remaining: num_(r[7]), responsible: r[8], progress: Math.round(Number(r[9] || 0) * 100),
    status: r[10], createdBy: r[11], createdAt: fmtDateTime_(r[12]), actualEnd: fmtDate_(r[13])
  }));
}

function readCategories_() {
  const sh = sheet_(SH.LISTS);
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 1).getValues().map(r => r[0]).filter(String);
}

/* ===================== المهام الفرعية ومراحل المشروعات ===================== */

/** التحقق من العناصر الفرعية وحساب نسبة إنجاز الأب = مجموع (الوزن × الإنجاز) ÷ 100 */
function validateChildren_(type, parent, kids) {
  const cfg = CHILD[type];
  const ps = parseDate_(parent.start), pe = parseDate_(parent.end);
  let sum = 0;
  kids.forEach((k, i) => {
    const nm = String(k.name || '').trim();
    if (!nm) throw new Error(cfg.one + ' رقم ' + (i + 1) + ': الاسم مطلوب');
    const w = Number(k.weight);
    if (!(w > 0) || w > 100) throw new Error(cfg.one + ' "' + nm + '": الوزن النسبي يجب أن يكون أكبر من 0 وحتى 100');
    sum += w;
    const p = Number(k.progress);
    if (isNaN(p) || p < 0 || p > 100) throw new Error(cfg.one + ' "' + nm + '": نسبة الإنجاز من 0 إلى 100');
    const ks = k.start ? parseDate_(k.start) : null, ke = k.end ? parseDate_(k.end) : null;
    if (ks && ke && ke < ks) throw new Error(cfg.one + ' "' + nm + '": تاريخ النهاية قبل تاريخ البداية');
    if ((ks && ks < ps) || (ke && ke > pe)) throw new Error(cfg.one + ' "' + nm + '": التواريخ يجب أن تقع داخل فترة ' + cfg.parent);
    if (k.actualEnd && ks && parseDate_(k.actualEnd) < ks) throw new Error(cfg.one + ' "' + nm + '": تاريخ الإنجاز الفعلي قبل تاريخ البداية');
  });
  if (Math.abs(sum - 100) > 0.05) throw new Error('مجموع أوزان ' + cfg.many + ' يجب أن يساوي 100% (المجموع الحالي ' + round2_(sum) + '%)');
  return Math.round(kids.reduce((s, k) => s + Number(k.weight) * Number(k.progress), 0) / 100);
}

/** استبدال العناصر الفرعية لأب معين، مع الحفاظ على معرفاتها */
function replaceChildren_(type, parentId, kids) {
  const cfg = CHILD[type];
  const n = SCHEMA[cfg.schema].length;
  const sh = cols_(sheet_(cfg.sheet), n);
  const last = lastDataRow_(sh);
  const all = last >= 2 ? sh.getRange(2, 1, last - 1, n).getValues().filter(r => r[0]) : [];
  let max = 0;
  all.forEach(r => { const m = Number(String(r[0]).replace(cfg.prefix + '-', '')); if (m > max) max = m; });
  const mine = new Set(all.filter(r => String(r[1]) === String(parentId)).map(r => String(r[0])));
  const rows = all.filter(r => String(r[1]) !== String(parentId));

  (kids || []).forEach((k, i) => {
    const id = k.id && mine.has(String(k.id)) ? k.id : cfg.prefix + '-' + ('00000' + (++max)).slice(-5);
    rows.push([id, parentId, safe_(k.name), Number(k.weight) / 100, parseDate_(k.start), parseDate_(k.end),
      safe_(k.owner), clampPct_(k.progress) / 100, '', i + 1, cfg.extra === 'cost' ? Number(k.extra || 0) : safe_(k.extra),
      actualDate_(k.progress, k.actualEnd, '', '')]);
  });
  rows.sort((a, b) => String(a[1]).localeCompare(String(b[1])) || Number(a[9]) - Number(b[9]));
  rows.forEach((r, i) => { r[8] = childStatusF_(i + 2); });

  if (last >= 2) sh.getRange(2, 1, last - 1, n).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, n).setValues(rows);
}

function childStatusF_(r) {
  return `=IF(C${r}="","",IF(N(H${r})>=1,"مكتملة",IF(AND(ISNUMBER(F${r}),TODAY()>F${r}),"متأخرة",` +
    `IF(AND(ISNUMBER(E${r}),TODAY()<E${r}),"لم تبدأ",IF(OR(N(H${r})>0,ISNUMBER(E${r})),"قيد التنفيذ","لم تبدأ")))))`;
}

function readChildren_(type) {
  const cfg = CHILD[type];
  const n = SCHEMA[cfg.schema].length;
  const sh = cols_(sheet_(cfg.sheet), n);
  SpreadsheetApp.flush();
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, n).getValues().filter(r => r[0]).map(r => ({
    id: r[0], parentId: r[1], name: r[2], weight: round2_(Number(r[3] || 0) * 100),
    start: fmtDate_(r[4]), end: fmtDate_(r[5]), owner: r[6], progress: Math.round(Number(r[7] || 0) * 100),
    status: r[8], order: Number(r[9] || 0), extra: cfg.extra === 'cost' ? Number(r[10] || 0) : r[10],
    actualEnd: fmtDate_(r[11])
  }));
}

function round2_(n) { return Math.round(n * 100) / 100; }

/* ===================== تاريخ الإنجاز الفعلي ===================== */
/** يُسجَّل تاريخ الإنجاز تلقائيًا عند بلوغ 100%، ويُلغى إذا قلّت النسبة عن 100% */
function actualDate_(progress, given, old, start) {
  if (clampPct_(progress) < 100) return '';
  const d = given ? parseDate_(given) : (old instanceof Date ? old : today_());
  if (start && d < parseDate_(start)) throw new Error('تاريخ الإنجاز الفعلي لا يمكن أن يكون قبل تاريخ البداية');
  if (d > today_()) throw new Error('تاريخ الإنجاز الفعلي لا يمكن أن يكون في المستقبل');
  return d;
}

/** المدة الفعلية والفرق عن المقدر (موجب = تأخير، سالب = إنجاز قبل الموعد) */
function withActual_(o) {
  if (o.actualEnd && o.start && o.end) {
    const s = parseDate_(o.start), e = parseDate_(o.end), a = parseDate_(o.actualEnd);
    o.actualDuration = Math.round((a - s) / 864e5) + 1;
    o.variance = Math.round((a - e) / 864e5);
  } else { o.actualDuration = ''; o.variance = ''; }
  return o;
}

/* ===================== تعديل الاسم ونسخ المهمة/المشروع ===================== */
function renameItem(token, type, id, name) {
  const u = requireRole_(token, ['admin', 'editor']);
  name = String(name || '').trim();
  if (!name) throw new Error('الاسم مطلوب');
  withLock_(() => {
    const sh = sheet_(type === 'tasks' ? SH.TASKS : SH.PROJECTS);
    sh.getRange(findRow_(sh, id, true), 2).setValue(safe_(name));
  });
  log_(u.username, 'تعديل اسم', id + ' ← ' + name);
  return type === 'tasks' ? readTasks_() : readProjects_();
}

/** نسخ مهمة أو مشروع مع عناصره الفرعية، وإزاحة كل التواريخ بنفس الفرق (مفيد للمهام الشهرية) */
function copyItem(token, type, id, opts) {
  const u = requireRole_(token, ['admin', 'editor']);
  opts = opts || {};
  const isTask = type === 'tasks';
  const src = (isTask ? readTasks_() : readProjects_()).find(x => String(x.id) === String(id));
  if (!src) throw new Error('السجل غير موجود');
  const newStart = parseDate_(opts.start || src.start);
  const off = Math.round((newStart - parseDate_(src.start)) / 864e5);
  const shift = d => d ? fmtDate_(new Date(parseDate_(d).getFullYear(), parseDate_(d).getMonth(), parseDate_(d).getDate() + off)) : '';
  const copy = Object.assign({}, src, {
    id: '', name: String(opts.name || '').trim() || src.name + ' (نسخة)',
    start: shift(src.start), end: shift(src.end), progress: 0, actualEnd: ''
  });
  const kids = opts.withSubs === false ? [] : readChildren_(type).filter(k => String(k.parentId) === String(id))
    .sort((a, b) => a.order - b.order)
    .map(k => ({ name: k.name, weight: k.weight, owner: k.owner, start: shift(k.start), end: shift(k.end), progress: 0, extra: k.extra, actualEnd: '' }));
  const newId = withLock_(() => isTask ? saveTaskFull_(copy, kids, u.fullName) : saveProjectFull_(copy, kids, u.fullName));
  log_(u.username, isTask ? 'نسخ مهمة' : 'نسخ مشروع', id + ' → ' + newId);
  return { id: newId, list: isTask ? readTasks_() : readProjects_(), subs: readChildren_(type) };
}

/* ===================== تكويد الموظفين ===================== */
function readEmployees_() {
  const ss = getSS_();
  const sh = ss.getSheetByName(SH.EMPLOYEES);
  if (!sh) return [];
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 7).getValues().filter(r => r[0] && r[1]).map(r => ({
    code: r[0], name: r[1], title: r[2], dept: r[3], email: r[4], phone: String(r[5] || ''), active: r[6] === true
  }));
}

/** أسماء من يمكن تكليفهم: الموظفون النشطون، وإن لم يوجد موظفون فالمستخدمون */
function peopleNames_() {
  const emps = readEmployees_().filter(e => e.active).map(e => e.name);
  return emps.length ? emps : readUsers_().filter(u => u.active).map(u => u.fullName);
}

function saveEmployee(token, e) {
  const u = requireRole_(token, ['admin', 'editor']);
  const name = String(e.name || '').trim();
  if (!name) throw new Error('اسم الموظف مطلوب');
  let renamed = null;
  withLock_(() => {
    const sh = sheet_(SH.EMPLOYEES);
    const list = readEmployees_();
    let code = String(e.code || '').trim().toUpperCase();
    if (e.isNew) {
      if (!code) {
        let max = 0;
        list.forEach(x => { const m = Number(String(x.code).replace(/\D/g, '')); if (m > max) max = m; });
        code = 'EMP-' + ('000' + (max + 1)).slice(-3);
      }
      if (list.some(x => String(x.code).toUpperCase() === code)) throw new Error('كود الموظف مستخدم بالفعل');
    }
    if (list.some(x => x.name === name && String(x.code).toUpperCase() !== code)) throw new Error('يوجد موظف آخر بنفس الاسم');
    const values = [[code, safe_(name), safe_(e.title), safe_(e.dept), safe_(e.email), safe_(e.phone), e.active !== false]];
    if (e.isNew) {
      sh.getRange(lastDataRow_(sh) + 1, 1, 1, 7).setValues(values);
    } else {
      const row = findRow_(sh, code, true);
      const oldName = sh.getRange(row, 2).getValue();
      sh.getRange(row, 1, 1, 7).setValues(values);
      if (oldName && oldName !== name) { renameOwner_(oldName, name); renamed = oldName; }
    }
  });
  log_(u.username, e.isNew ? 'إضافة موظف' : 'تعديل موظف', name + (renamed ? ' (كان: ' + renamed + ')' : ''));
  return getBootstrap(token);
}

/** عند تغيير اسم الموظف: تحديث اسمه في كل المهام والمشروعات والعناصر الفرعية */
function renameOwner_(oldName, newName) {
  [[SH.TASKS, 6], [SH.PROJECTS, 9], [SH.SUBTASKS, 7], [SH.PHASES, 7]].forEach(([name, col]) => {
    const sh = getSS_().getSheetByName(name);
    if (!sh) return;
    const last = lastDataRow_(sh);
    if (last < 2) return;
    const rng = sh.getRange(2, col, last - 1, 1);
    const vals = rng.getValues();
    let changed = false;
    vals.forEach(r => { if (r[0] === oldName) { r[0] = newName; changed = true; } });
    if (changed) rng.setValues(vals);
  });
}

/* ===================== إدارة المستخدمين (مدير النظام) ===================== */
function listUsers(token) {
  requireRole_(token, ['admin']);
  return readUsers_();
}

function saveUser(token, u) {
  const me = requireRole_(token, ['admin']);
  if (ROLES.indexOf(u.role) < 0) throw new Error('دور غير صالح');
  if (!u.fullName) throw new Error('الاسم الكامل مطلوب');
  withLock_(() => {
    const sh = sheet_(SH.USERS);
    const row = findRow_(sh, u.username, false);
    if (u.isNew) {
      if (row > 0) throw new Error('اسم المستخدم موجود بالفعل');
      createUser_(u);
    } else {
      if (row < 0) throw new Error('المستخدم غير موجود');
      if (u.username === me.username && (u.role !== 'admin' || !u.active)) throw new Error('لا يمكنك إلغاء صلاحية حسابك الحالي');
      sh.getRange(row, 4, 1, 4).setValues([[safe_(u.fullName), safe_(u.email), u.role, !!u.active]]);
      if (u.password) {
        checkPassword_(u.password);
        const salt = Utilities.getUuid();
        sh.getRange(row, 2, 1, 2).setValues([[hash_(u.password, salt), salt]]);
      }
    }
  });
  log_(me.username, u.isNew ? 'إضافة مستخدم' : 'تعديل مستخدم', u.username);
  return readUsers_();
}

function createUser_(u) {
  const username = String(u.username || '').trim().toLowerCase();
  if (!/^[a-z0-9._-]{3,30}$/.test(username)) throw new Error('اسم المستخدم: 3-30 حرفًا إنجليزيًا أو أرقامًا بدون مسافات');
  checkPassword_(u.password);
  const salt = Utilities.getUuid();
  const sh = sheet_(SH.USERS);
  sh.getRange(lastDataRow_(sh) + 1, 1, 1, 8).setValues([[username, hash_(u.password, salt), salt, safe_(u.fullName), safe_(u.email), u.role || 'viewer', u.active !== false, '']]);
}

function readUsers_() {
  const sh = sheet_(SH.USERS);
  const last = lastDataRow_(sh);
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 8).getValues().filter(r => r[0]).map(r => ({
    username: r[0], fullName: r[3], email: r[4], role: r[5], active: r[6] === true, lastLogin: fmtDateTime_(r[7])
  }));
}

/* ===================== تقرير الإنجاز (جانت) داخل الشيت ===================== */
function buildGanttWeekly() { buildGanttReport_('week', '', '', 'all', true); uiAlert_('تم تحديث تقرير الإنجاز (أسبوعي) ✅'); }
function buildGanttMonthly() { buildGanttReport_('month', '', '', 'all', true); uiAlert_('تم تحديث تقرير الإنجاز (شهري) ✅'); }
function buildGanttQuarterly() { buildGanttReport_('quarter', '', '', 'all', true); uiAlert_('تم تحديث تقرير الإنجاز (ربع سنوي) ✅'); }

function exportGantt(token, mode, from, to, scope, withSubs) {
  const u = session_(token);
  const sh = buildGanttReport_(mode, from, to, scope, withSubs);
  log_(u.username, 'تصدير تقرير الإنجاز', mode + ' / ' + scope);
  return getSS_().getUrl() + '#gid=' + sh.getSheetId();
}

function buildGanttReport_(mode, from, to, scope, withSubs) {
  mode = mode || 'month'; scope = scope || 'all';
  const items = collectItems_(scope, withSubs);
  if (!items.length) throw new Error('لا توجد بنود ذات تواريخ صالحة لإنشاء التقرير');

  const min = from ? parseDate_(from) : new Date(Math.min.apply(null, items.map(i => i.s)));
  const max = to ? parseDate_(to) : new Date(Math.max.apply(null, items.map(i => i.e)));
  if (max < min) throw new Error('تاريخ النهاية يجب أن يكون بعد تاريخ البداية');
  const periods = buildPeriods_(min, max, mode);
  const today = today_();

  const ss = getSS_();
  const sh = ss.getSheetByName(SH.REPORT) || ss.insertSheet(SH.REPORT);
  sh.clear();
  sh.setConditionalFormatRules([]);
  sh.getBandings().forEach(b => b.remove());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.setRightToLeft(true);

  const fixed = ['النوع', 'البند', 'المسئول', 'البدء', 'الانتهاء', 'المدة (يوم)', 'الإنجاز'];
  const F = fixed.length, P = periods.length, W = F + P, N = items.length, top = 5;
  if (sh.getMaxColumns() < W) sh.insertColumnsAfter(sh.getMaxColumns(), W - sh.getMaxColumns());
  if (sh.getMaxRows() < N + top + 2) sh.insertRowsAfter(sh.getMaxRows(), N + top + 2 - sh.getMaxRows());

  // العنوان
  const modeLabel = { week: 'أسبوعي', month: 'شهري', quarter: 'ربع سنوي' }[mode];
  const scopeLabel = { projects: 'المشروعات', tasks: 'المهام', all: 'المشروعات والمهام' }[scope];
  sh.getRange(1, 1, 1, W).merge().setValue('تقرير الإنجاز — ' + scopeLabel + ' — تقسيم ' + modeLabel + ' — بتاريخ ' + fmtDate_(today))
    .setBackground(C.header).setFontColor('#FFFFFF').setFontSize(14).setFontWeight('bold').setHorizontalAlignment('right');
  sh.setRowHeight(1, 40);

  // مفتاح الألوان
  const legend = [['منجز', C.done, '#FFFFFF'], ['مخطط', C.plan, '#000000'], ['متأخر عن الخطة', C.behind, '#000000'], ['تجاوز تاريخ الانتهاء', C.late, '#000000'], ['الفترة الحالية', C.today, '#000000']];
  legend.forEach((l, i) => sh.getRange(2, i + 2).setValue(l[0]).setBackground(l[1]).setFontColor(l[2]).setHorizontalAlignment('center').setFontSize(9));
  sh.getRange(2, 1).setValue('مفتاح الألوان:').setFontWeight('bold');

  // رؤوس الأعمدة (صفان: مجموعة + فترة)
  for (let c = 0; c < F; c++) sh.getRange(3, c + 1, 2, 1).merge().setValue(fixed[c]);
  let runStart = 0;
  for (let i = 1; i <= P; i++) {
    if (i === P || periods[i].group !== periods[runStart].group) {
      sh.getRange(3, F + runStart + 1, 1, i - runStart).merge().setValue(periods[runStart].group);
      runStart = i;
    }
  }
  sh.getRange(4, F + 1, 1, P).setValues([periods.map(p => p.label)]);
  sh.getRange(3, 1, 2, W).setBackground(C.header).setFontColor('#FFFFFF').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle').setFontSize(9);

  // البيانات مع التظليل
  const values = items.map(it => [it.type, it.name, it.owner, it.s, it.e, it.dur, it.progress / 100].concat(periods.map(() => '')));
  const bgs = items.map(it => fixed.map(() => '#FFFFFF').concat(periods.map(p => C[cellState_(it, p, today)] || '#FFFFFF')));
  const body = sh.getRange(top, 1, N, W);
  body.setValues(values).setBackgrounds(bgs).setFontSize(10).setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(top, 4, N, 2).setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('center');
  sh.getRange(top, 6, N, 1).setHorizontalAlignment('center');
  sh.getRange(top, 7, N, 1).setNumberFormat('0%').setHorizontalAlignment('center');
  sh.getRange(top, 2, N, 1).setFontWeights(items.map(it => [it.child ? 'normal' : 'bold']))
    .setFontColors(items.map(it => [it.child ? '#605E5C' : '#0078D4']));

  // تمييز الفترة الحالية
  const ti = periods.findIndex(p => today >= p.start && today <= p.end);
  if (ti >= 0) {
    sh.getRange(3, F + ti + 1, 2, 1).setBackground(C.today).setFontColor('#000000');
    sh.getRange(top, F + ti + 1, N, 1).setBorder(null, true, null, true, null, null, C.today, SpreadsheetApp.BorderStyle.SOLID_THICK);
  }

  // أحجام الأعمدة والتجميد
  [70, 280, 150, 95, 95, 80, 75].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setColumnWidths(F + 1, P, { week: 46, month: 70, quarter: 85 }[mode]);
  sh.setRowHeights(top, N, 26);
  sh.setFrozenRows(4);
  sh.setFrozenColumns(2);
  ss.setActiveSheet(sh);
  return sh;
}

function collectItems_(scope, withSubs) {
  const items = [];
  const push = (type, name, owner, start, end, dur, progress, child) => {
    if (!start || !end) return;
    const s = parseDate_(start), e = parseDate_(end);
    items.push({ type: type, name: name, owner: owner, s: s, e: e, dur: dur || Math.round((e - s) / 864e5) + 1, progress: progress || 0, child: !!child });
  };
  const cache = {};
  const addKids = (type, label, parentId) => {
    if (!withSubs) return;
    if (!cache[type]) cache[type] = readChildren_(type);
    cache[type].filter(k => String(k.parentId) === String(parentId)).sort((a, b) => a.order - b.order)
      .forEach(k => push(label, '    ↳ ' + k.name + ' (' + k.weight + '%)', k.owner, k.start, k.end, '', k.progress, true));
  };
  if (scope !== 'tasks') readProjects_().forEach(p => {
    push('مشروع', p.name, p.responsible, p.start, p.end, p.duration, p.progress);
    addKids('projects', 'مرحلة', p.id);
  });
  if (scope !== 'projects') readTasks_().forEach(t => {
    push('مهمة', t.name, t.assignee, t.start, t.end, t.duration, t.progress);
    addKids('tasks', 'مهمة فرعية', t.id);
  });
  return items;
}

function buildPeriods_(min, max, mode) {
  const out = [];
  let cur;
  if (mode === 'week') cur = new Date(min.getFullYear(), min.getMonth(), min.getDate() - min.getDay()); // يبدأ الأسبوع الأحد
  else if (mode === 'quarter') cur = new Date(min.getFullYear(), Math.floor(min.getMonth() / 3) * 3, 1);
  else cur = new Date(min.getFullYear(), min.getMonth(), 1);

  while (cur <= max && out.length < 156) {
    let next, label, group;
    if (mode === 'week') {
      next = new Date(cur.getFullYear(), cur.getMonth(), cur.getDate() + 7);
      label = pad_(cur.getDate()) + '/' + pad_(cur.getMonth() + 1);
      group = AR_MONTHS[cur.getMonth()] + ' ' + cur.getFullYear();
    } else if (mode === 'quarter') {
      next = new Date(cur.getFullYear(), cur.getMonth() + 3, 1);
      label = 'الربع ' + (Math.floor(cur.getMonth() / 3) + 1);
      group = String(cur.getFullYear());
    } else {
      next = new Date(cur.getFullYear(), cur.getMonth() + 1, 1);
      label = AR_MONTHS[cur.getMonth()];
      group = String(cur.getFullYear());
    }
    out.push({ start: cur, end: new Date(next.getFullYear(), next.getMonth(), next.getDate() - 1), label: label, group: group });
    cur = next;
  }
  return out;
}

/** حالة الخلية: done منجز | plan مخطط | behind متأخر عن الخطة | late تجاوز الانتهاء */
function cellState_(it, p, today) {
  if (it.e < p.start || it.s > p.end) return '';
  if (it.progress >= 100) return 'done';
  const total = Math.round((it.e - it.s) / 864e5) + 1;
  const doneDays = Math.round(total * it.progress / 100);
  if (doneDays > 0) {
    const doneEnd = new Date(it.s.getFullYear(), it.s.getMonth(), it.s.getDate() + doneDays - 1);
    if (p.start <= doneEnd) return 'done';
  }
  if (it.e < today) return 'late';
  const ov = p.start > it.s ? p.start : it.s;
  return ov < today ? 'behind' : 'plan';
}

/* ===================== تقرير المهام الفرعية حسب الموظف ===================== */
function buildEmpReportMenu() { buildEmpReport_({}); uiAlert_('تم تحديث تقرير المهام الفرعية حسب الموظف ✅'); }

function exportEmpReport(token, opts) {
  const u = session_(token);
  const sh = buildEmpReport_(opts || {});
  log_(u.username, 'تصدير تقرير الموظفين', JSON.stringify(opts || {}));
  return getSS_().getUrl() + '#gid=' + sh.getSheetId();
}

function buildEmpReport_(o) {
  const scope = o.scope || 'subtasks', calc = o.calc || 'avg', today = today_();
  const items = [];
  const add = (type, parents, label) => {
    const byId = {}; parents.forEach(p => byId[p.id] = p);
    readChildren_(type).forEach(k => {
      const parent = byId[k.parentId];
      if (!parent) return;
      const owner = String(k.owner || '').trim() || 'غير محدد';
      const e = k.end ? parseDate_(k.end) : null;
      const done = k.progress >= 100;
      const rem = done ? 0 : e ? Math.round((e - today) / 864e5) : '';
      const planned = k.start && k.end ? Math.round((e - parseDate_(k.start)) / 864e5) + 1 : '';
      const state = done ? 'done' : rem !== '' && rem < 0 ? 'late' : 'open';
      items.push({ owner, label, name: k.name, parent: parent.name, weight: k.weight / 100, start: k.start ? parseDate_(k.start) : '',
        end: e || '', planned, rem, state, progress: k.progress, actual: k.actualEnd ? parseDate_(k.actualEnd) : '' });
    });
  };
  if (scope !== 'phases') add('tasks', readTasks_(), 'مهمة فرعية');
  if (scope !== 'subtasks') add('projects', readProjects_(), 'مرحلة');
  const list = items.filter(i => (!o.who || i.owner === o.who) && (!o.state || o.state === 'all' || i.state === o.state));
  if (!list.length) throw new Error('لا توجد مهام فرعية مطابقة لإنشاء التقرير');

  const groups = {};
  list.forEach(i => (groups[i.owner] = groups[i.owner] || []).push(i));
  const overall = arr => {
    if (calc === 'weighted') {
      const w = i => Number(i.planned) || 1;
      return arr.reduce((s, i) => s + w(i) * i.progress, 0) / arr.reduce((s, i) => s + w(i), 0) / 100;
    }
    return arr.reduce((s, i) => s + i.progress, 0) / arr.length / 100;
  };
  const stateTxt = i => i.state === 'done' ? 'مكتملة' : i.state === 'late' ? 'متأخرة ' + (-i.rem) + ' يوم' : i.rem === '' ? '—' : 'متبقي ' + i.rem + ' يوم';

  const ss = getSS_();
  const sh = ss.getSheetByName(SH.EMP_REPORT) || ss.insertSheet(SH.EMP_REPORT);
  sh.clear(); sh.setConditionalFormatRules([]); sh.getBandings().forEach(b => b.remove());
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.setRightToLeft(true);
  const W = 11;
  cols_(sh, W);
  const heads = ['#', 'المهمة الفرعية', 'المهمة / المشروع', 'الوزن', 'البداية', 'النهاية', 'المدة (يوم)', 'المتبقي (يوم)', 'المتبقي / التأخير', 'نسبة الإنجاز', 'تاريخ الإنجاز'];
  const names = Object.keys(groups).sort((a, b) => a.localeCompare(b, 'ar'));
  const need = 4 + names.length * 4 + list.length + names.length + 5;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());

  sh.getRange(1, 1, 1, W).merge().setValue('تقرير المهام الفرعية حسب الموظف — بتاريخ ' + fmtDate_(today) +
    ' — النسبة الكلية: ' + (calc === 'weighted' ? 'موزونة بالمدة' : 'متوسط بسيط'))
    .setBackground(C.header).setFontColor('#FFFFFF').setFontSize(14).setFontWeight('bold').setHorizontalAlignment('right');
  sh.setRowHeight(1, 40);

  // ملخص الموظفين
  let r = 3;
  sh.getRange(r, 1, 1, 6).setValues([['الموظف', 'المهام الفرعية', 'مكتملة', 'جارية', 'متأخرة', 'نسبة الإنجاز الكلية']])
    .setBackground('#DEECF9').setFontWeight('bold').setHorizontalAlignment('center');
  r++;
  const sum = names.map(n => { const g = groups[n]; return [n, g.length, g.filter(i => i.state === 'done').length, g.filter(i => i.state === 'open').length, g.filter(i => i.state === 'late').length, overall(g)]; });
  sh.getRange(r, 1, sum.length, 6).setValues(sum).setHorizontalAlignment('center')
    .setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(r, 6, sum.length, 1).setNumberFormat('0%').setFontWeight('bold');
  r += sum.length + 2;

  // تفاصيل كل موظف
  names.forEach(n => {
    const g = groups[n].sort((a, b) => (a.end || 9e15) - (b.end || 9e15));
    sh.getRange(r, 1, 1, W).merge().setValue('👤 ' + n + '   —   المهام: ' + g.length + '   |   نسبة الإنجاز الكلية: ' + Math.round(overall(g) * 100) + '%')
      .setBackground(C.header).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('right');
    r++;
    sh.getRange(r, 1, 1, W).setValues([heads]).setBackground('#F3F2F1').setFontWeight('bold').setHorizontalAlignment('center');
    r++;
    const rows = g.map((i, m) => [m + 1, i.name + (scope === 'all' ? ' (' + i.label + ')' : ''), i.parent, i.weight, i.start, i.end, i.planned, i.rem, stateTxt(i), i.progress / 100, i.actual]);
    const bg = g.map(i => Array(W).fill(i.state === 'done' ? '#F1FAF1' : i.state === 'late' ? '#FDE7E9' : '#FFFFFF'));
    sh.getRange(r, 1, rows.length, W).setValues(rows).setBackgrounds(bg)
      .setBorder(true, true, true, true, true, true, C.line, SpreadsheetApp.BorderStyle.SOLID);
    sh.getRange(r, 4, rows.length, 1).setNumberFormat('0%');
    sh.getRange(r, 5, rows.length, 2).setNumberFormat('yyyy-mm-dd');
    sh.getRange(r, 10, rows.length, 1).setNumberFormat('0%');
    sh.getRange(r, 11, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    sh.getRange(r, 4, rows.length, 8).setHorizontalAlignment('center');
    sh.getRange(r, 9, rows.length, 1).setFontColors(g.map(i => [i.state === 'late' ? '#A4262C' : i.state === 'done' ? '#107C10' : '#005A9E'])).setFontWeight('bold');
    r += rows.length;
    sh.getRange(r, 1, 1, W).setValues([['', 'الإجمالي', '', '', '', '', '', '', '', overall(g), '']]).setBackground('#EDEBE9').setFontWeight('bold');
    sh.getRange(r, 10).setNumberFormat('0%').setHorizontalAlignment('center');
    r += 2;
  });

  [40, 280, 240, 70, 100, 100, 80, 90, 150, 95, 100].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  ss.setActiveSheet(sh);
  return sh;
}

/* ===================== أدوات مساعدة ===================== */
function getSS_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('لم يتم العثور على ملف البيانات. شغّل الدالة setupApp أولاً.');
  return ss;
}

function sheet_(name) {
  const sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error('الشيت "' + name + '" غير موجود. شغّل setupApp أولاً.');
  return sh;
}

function findRow_(sh, id, mustExist) {
  const last = lastDataRow_(sh);
  if (last >= 2) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  }
  if (mustExist) throw new Error('السجل غير موجود: ' + id);
  return -1;
}

/** آخر صف فيه قيمة في العمود A (لا يتأثر بالتنسيقات أو مربعات الاختيار) */
function lastDataRow_(sh) {
  const max = sh.getLastRow();
  if (max < 2) return max;
  const col = sh.getRange(1, 1, max, 1).getValues();
  for (let i = col.length - 1; i >= 0; i--) if (col[i][0] !== '') return i + 1;
  return 0;
}

/** إعادة تعيين حساب admin (عند نسيان كلمة المرور أو تعذر الدخول) */
function resetAdmin() {
  const sh = sheet_(SH.USERS);
  const row = findRow_(sh, 'admin', false);
  if (row < 0) {
    createUser_({ username: 'admin', password: 'Admin@123', fullName: 'مدير النظام', email: '', role: 'admin', active: true });
  } else {
    const salt = Utilities.getUuid();
    sh.getRange(row, 2, 1, 2).setValues([[hash_('Admin@123', salt), salt]]);
    sh.getRange(row, 6, 1, 2).setValues([['admin', true]]);
  }
  CacheService.getScriptCache().remove('att_admin');
  uiAlert_('تمت إعادة تعيين حساب admin ✅\nكلمة المرور: Admin@123');
}

function nextId_(sh, prefix) {
  const last = lastDataRow_(sh);
  let max = 0;
  if (last >= 2) sh.getRange(2, 1, last - 1, 1).getValues().forEach(r => {
    const n = Number(String(r[0]).replace(prefix + '-', ''));
    if (n > max) max = n;
  });
  return prefix + '-' + ('0000' + (max + 1)).slice(-4);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function log_(user, action, details) {
  try {
    sheet_(SH.LOG).appendRow([new Date(), user, action, safe_(details)]);
  } catch (e) { Logger.log(e); }
}

function checkDates_(start, end) {
  if (!start || !end) throw new Error('تاريخ البداية والنهاية مطلوبان');
  if (parseDate_(end) < parseDate_(start)) throw new Error('تاريخ النهاية يجب أن يكون بعد تاريخ البداية أو مساويًا له');
}

/** منع إدخال صيغ في الحقول النصية */
function safe_(v) {
  const s = String(v == null ? '' : v).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function clampPct_(v) { return Math.max(0, Math.min(100, Math.round(Number(v) || 0))); }
function num_(v) { return v === '' || v == null ? '' : Number(v); }
function pad_(n) { return ('0' + n).slice(-2); }
function today_() { const t = new Date(); return new Date(t.getFullYear(), t.getMonth(), t.getDate()); }

function parseDate_(s) {
  if (!s) return '';
  if (s instanceof Date) return s;
  const p = String(s).split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

function fmtDate_(d) {
  return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : (d || '');
}

function fmtDateTime_(d) {
  return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : (d || '');
}

function uiAlert_(msg) {
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) { Logger.log(msg); }
}
