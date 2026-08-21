/****************************************************
 * نظام متابعة الزيارات الصفية - مدارس الأهلي
 * Google Sheets + Apps Script
 ****************************************************/

const SHEETS = {
  DASHBOARD: "لوحة المؤشرات الشاملة",
  DASH_KG: "لوحة رياض الأطفال",
  DASH_AHLI: "لوحة قسم الأهلي",
  DASH_DIPLOMA: "لوحة قسم الدبلوما",
  VISITS: "خطة الزيارات",
  WEEKLY: "ملخص أسبوعي",
  DATA: "Data_For_Dashboard",
  SETTINGS: "إعدادات",
  CLASSES: "الفصول",
  TEACHERS: "المعلمات",
  PERMISSIONS: "الصلاحيات",
  MINIMUMS: "الحد الأدنى",
  COLORS: "مفتاح الألوان"
};

const VISIT_HEADERS = [
  "رقم الأسبوع",
  "التاريخ",
  "اليوم",
  "الحصة",
  "المسار",
  "المرحلة",
  "القسم",
  "الصف / الفصل",
  "اسم المعلمة / المعلم",
  "المادة / التخصص",
  "جهة الزيارة",
  "اسم الزائرة",
  "نوع الزيارة",
  "حالة الزيارة",
  "هل تمت المداولة؟",
  "سبب عدم التنفيذ أو التأجيل",
  "الملاحظات",
  "حالة التعارض",
  "حالة الإغلاق",
  "القسم المسؤول للعرض",
  "ملاحظات الإغلاق"
];

// عدد صفوف الإدخال المجهزة في ورقة خطة الزيارات
const VISIT_ROWS = 1000;

// عدد أسابيع الخطة
const TOTAL_WEEKS = 16;

const DAYS = ["السبت", "الأحد", "الاثنين", "الثلاثاء", "الأربعاء"];
const PERIODS = [
  "الحصة الأولى",
  "الحصة الثانية",
  "الحصة الثالثة",
  "الحصة الرابعة",
  "الحصة الخامسة",
  "الحصة السادسة",
  "الحصة السابعة",
  "الحصة الثامنة"
];

const VISIT_STATUS = [
  "مخطط لها",
  "تمت",
  "تمت ولم تتم المداولة",
  "لم تنفذ",
  "مؤجلة"
];

const REASONS = [
  "ارتباط إداري",
  "غياب المعلمة / المعلم",
  "وجود اختبار",
  "طارئ",
  "أخرى"
];

const VISITOR_TYPES = [
  "مديرة مرحلة",
  "مشرفة تربوية",
  "وكيلة تعليمية"
];

const SUBJECTS = [
  "رياضيات",
  "علوم",
  "حاسب آلي",
  "أحياء",
  "كيمياء",
  "فيزياء",
  "لغة إنجليزية",
  "Math",
  "Science",
  "لغة عربية",
  "دراسات إسلامية",
  "دراسات اجتماعية",
  "Arts",
  "Social"
];

const CLASSES = [
  // قسم الأهلي - التعليم العام
  ["قسم الأهلي", "الابتدائي", "بنات", "أولى أ"],
  ["قسم الأهلي", "الابتدائي", "بنات", "أولى ب"],
  ["قسم الأهلي", "الابتدائي", "بنات", "ثاني أ"],
  ["قسم الأهلي", "الابتدائي", "بنات", "ثاني ب"],
  ["قسم الأهلي", "الابتدائي", "بنات", "ثالث أ"],
  ["قسم الأهلي", "الابتدائي", "بنات", "ثالث ب"],
  ["قسم الأهلي", "الابتدائي", "بنات", "رابع أ"],
  ["قسم الأهلي", "الابتدائي", "بنات", "رابع ب"],
  ["قسم الأهلي", "الابتدائي", "بنات", "خامس أ"],
  ["قسم الأهلي", "الابتدائي", "بنات", "خامس ب"],
  ["قسم الأهلي", "الابتدائي", "بنات", "سادس أ"],

  ["قسم الأهلي", "الابتدائي", "بنين", "أولى أ"],
  ["قسم الأهلي", "الابتدائي", "بنين", "أولى ب"],
  ["قسم الأهلي", "الابتدائي", "بنين", "ثاني أ"],
  ["قسم الأهلي", "الابتدائي", "بنين", "ثالث أ"],
  ["قسم الأهلي", "الابتدائي", "بنين", "ثالث ب"],
  ["قسم الأهلي", "الابتدائي", "بنين", "رابع أ"],
  ["قسم الأهلي", "الابتدائي", "بنين", "رابع ب"],
  ["قسم الأهلي", "الابتدائي", "بنين", "خامس أ"],
  ["قسم الأهلي", "الابتدائي", "بنين", "سادس أ"],

  ["قسم الأهلي", "المتوسط", "عام", "أولى أ"],
  ["قسم الأهلي", "المتوسط", "عام", "أولى ب"],
  ["قسم الأهلي", "المتوسط", "عام", "ثاني أ"],
  ["قسم الأهلي", "المتوسط", "عام", "ثالث أ"],

  ["قسم الأهلي", "الثانوي", "عام", "أولى 1"],
  ["قسم الأهلي", "الثانوي", "عام", "ثاني 1"],
  ["قسم الأهلي", "الثانوي", "عام", "ثالث 1"],

  // قسم الدبلوما
  ["قسم الدبلوما", "الابتدائي", "بنات", "أول أ"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "ثاني أ"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "ثالث أ"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "ثالث ب"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "رابع أ"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "رابع ب"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "خامس أ"],
  ["قسم الدبلوما", "الابتدائي", "بنات", "سادس أ"],
  ["قسم الدبلوما", "المتوسط", "بنات", "أول متوسط أ"],

  ["قسم الدبلوما", "الابتدائي", "بنين", "أول أ"],
  ["قسم الدبلوما", "الابتدائي", "بنين", "ثاني أ"],
  ["قسم الدبلوما", "الابتدائي", "بنين", "ثالث أ"],
  ["قسم الدبلوما", "الابتدائي", "بنين", "ثالث ب"],
  ["قسم الدبلوما", "الابتدائي", "بنين", "رابع أ"],
  ["قسم الدبلوما", "الابتدائي", "بنين", "خامس أ"],
  ["قسم الدبلوما", "الابتدائي", "بنين", "سادس أ"],

  // رياض الأطفال
  ["رياض الأطفال", "KG1", "رياض الأطفال", "الفصل البني KG1"],
  ["رياض الأطفال", "KG1", "رياض الأطفال", "الفصل الوردي KG1"],
  ["رياض الأطفال", "KG1", "رياض الأطفال", "فصل التركواز KG1"],

  ["رياض الأطفال", "KG2", "رياض الأطفال", "الفصل الأصفر KG2"],
  ["رياض الأطفال", "KG2", "رياض الأطفال", "الفصل البرتقالي KG2"],
  ["رياض الأطفال", "KG2", "رياض الأطفال", "الفصل الأحمر KG2"],
  ["رياض الأطفال", "KG2", "رياض الأطفال", "الفصل الأبيض KG2"],

  ["رياض الأطفال", "KG3", "رياض الأطفال", "الفصل الأزرق KG3"],
  ["رياض الأطفال", "KG3", "رياض الأطفال", "الفصل البنفسجي KG3"],
  ["رياض الأطفال", "KG3", "رياض الأطفال", "الفصل الرمادي KG3"],
  ["رياض الأطفال", "KG3", "رياض الأطفال", "الفصل الأخضر KG3"],
  ["رياض الأطفال", "KG3", "رياض الأطفال", "فصل البيج KG3"]
];

const PERMISSIONS = [
  ["ريم أبوعينين", "مديرة مرحلة", "رياض الأطفال", "الكل", "نعم"],
  ["نور العلياني", "مديرة مرحلة", "قسم الأهلي", "الكل", "نعم"],
  ["بسمة أبو صالح", "مديرة مرحلة", "قسم الدبلوما", "الكل", "نعم"],
  ["بدور المطيري", "وكيلة تعليمية", "قسم الأهلي", "الكل", "نعم"],

  ["نادية العطار", "مشرفة تربوية", "قسم الأهلي", "رياضيات", "لا"],
  ["نادية العطار", "مشرفة تربوية", "قسم الأهلي", "علوم", "لا"],
  ["نادية العطار", "مشرفة تربوية", "قسم الأهلي", "حاسب آلي", "لا"],
  ["نادية العطار", "مشرفة تربوية", "قسم الأهلي", "أحياء", "لا"],
  ["نادية العطار", "مشرفة تربوية", "قسم الأهلي", "كيمياء", "لا"],
  ["نادية العطار", "مشرفة تربوية", "قسم الأهلي", "فيزياء", "لا"],

  ["شريهان", "مشرفة تربوية", "قسم الأهلي", "لغة إنجليزية", "لا"],
  ["شريهان", "مشرفة تربوية", "قسم الأهلي", "Math", "لا"],
  ["شريهان", "مشرفة تربوية", "قسم الأهلي", "Science", "لا"],

  ["رقية العبيت", "مشرفة تربوية", "قسم الأهلي", "لغة عربية", "لا"],
  ["رقية العبيت", "مشرفة تربوية", "قسم الأهلي", "دراسات إسلامية", "لا"],
  ["رقية العبيت", "مشرفة تربوية", "قسم الأهلي", "دراسات اجتماعية", "لا"],

  ["آية درويش", "مشرفة تربوية", "قسم الدبلوما", "لغة إنجليزية", "لا"],
  ["آية درويش", "مشرفة تربوية", "قسم الدبلوما", "Math", "لا"],
  ["آية درويش", "مشرفة تربوية", "قسم الدبلوما", "Science", "لا"],
  ["آية درويش", "مشرفة تربوية", "قسم الدبلوما", "Arts", "لا"],
  ["آية درويش", "مشرفة تربوية", "قسم الدبلوما", "Social", "لا"],

  ["سارة عجان", "مشرفة تربوية", "قسم الدبلوما", "لغة عربية", "لا"],
  ["سارة عجان", "مشرفة تربوية", "قسم الدبلوما", "دراسات إسلامية", "لا"],
  ["سارة عجان", "مشرفة تربوية", "قسم الدبلوما", "دراسات اجتماعية", "لا"]
];

// الأقسام المعتمدة في لوحات المؤشرات
const DEPARTMENTS = ["رياض الأطفال", "قسم الأهلي", "قسم الدبلوما"];

// القسم المسؤول للعرض حسب اسم الزائرة، يُستخدم عندما لا يحدد المسار القسم
const VISITOR_DEPARTMENTS = PERMISSIONS.reduce((map, row) => {
  map[row[0]] = row[2];
  return map;
}, {});

/****************************************************
 * عند فتح الملف
 ****************************************************/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("إدارة الزيارات")
    .addItem("١. إعداد النظام أول مرة", "setupSystem")
    .addSeparator()
    .addItem("تحديث المؤشرات", "updateAll")
    .addItem("فحص التعارضات", "checkConflicts")
    .addItem("تحديث بيانات Looker Studio", "updateDataForDashboard")
    .addItem("إعادة تطبيق التنسيقات", "applyFormatting")
    .addSeparator()
    .addItem("تصدير تقرير PDF", "exportPdfNotice")
    .addToUi();
}

/****************************************************
 * إعداد النظام أول مرة
 ****************************************************/
function setupSystem() {
  const ss = getSpreadsheet();

  // حفظ معرف الجدول ليعمل تطبيق الويب حتى خارج سياق الجدول المفتوح
  PropertiesService.getScriptProperties().setProperty("SPREADSHEET_ID", ss.getId());

  Object.values(SHEETS).forEach(name => {
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
    } else {
      resetSheet(sheet);
    }
    sheet.setRightToLeft(true);
  });

  setupVisitsSheet();
  setupClassesSheet();
  setupSettingsSheet();
  setupTeachersSheet();
  setupPermissionsSheet();
  setupMinimumsSheet();
  setupWeeklySummarySheet();
  setupDataForDashboardSheet();
  setupDashboards();
  setupColorsSheet();

  applyValidations();
  applyFormatting();
  updateAll();

  ss.setActiveSheet(ss.getSheetByName(SHEETS.DASHBOARD));
  SpreadsheetApp.getUi().alert("تم إنشاء نظام الزيارات بنجاح.");
}

/****************************************************
 * ورقة خطة الزيارات
 ****************************************************/
function setupVisitsSheet() {
  const sheet = getSheet(SHEETS.VISITS);
  ensureRows(sheet, VISIT_ROWS + 1);

  sheet.getRange(1, 1, 1, VISIT_HEADERS.length).setValues([VISIT_HEADERS]);
  formatHeader(sheet, 1, VISIT_HEADERS.length);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(4);

  sheet.getRange(2, 1, VISIT_ROWS, 1).setNumberFormat("0");
  sheet.getRange(2, 2, VISIT_ROWS, 1).setNumberFormat("yyyy-mm-dd");

  autoResize(sheet);
}

/****************************************************
 * ورقة الفصول
 ****************************************************/
function setupClassesSheet() {
  const sheet = getSheet(SHEETS.CLASSES);
  const headers = ["المسار", "المرحلة", "القسم", "الصف / الفصل"];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, CLASSES.length, 4).setValues(CLASSES);
  formatHeader(sheet, 1, headers.length);
  autoResize(sheet);
}

/****************************************************
 * ورقة الإعدادات
 ****************************************************/
function setupSettingsSheet() {
  const sheet = getSheet(SHEETS.SETTINGS);

  const sections = [
    ["الأسابيع", Array.from({ length: TOTAL_WEEKS }, (_, i) => [i + 1])],
    ["الأيام", DAYS.map(x => [x])],
    ["الحصص", PERIODS.map(x => [x])],
    ["حالات الزيارة", VISIT_STATUS.map(x => [x])],
    ["أسباب عدم التنفيذ أو التأجيل", REASONS.map(x => [x])],
    ["جهات الزيارة", VISITOR_TYPES.map(x => [x])],
    ["المواد / التخصصات", SUBJECTS.map(x => [x])]
  ];

  let col = 1;
  sections.forEach(section => {
    const title = section[0];
    const values = section[1];

    sheet.getRange(1, col).setValue(title);
    sheet.getRange(2, col, values.length, 1).setValues(values);
    sheet.getRange(1, col).setFontWeight("bold").setBackground("#1f4e78").setFontColor("#ffffff");
    col += 2;
  });

  autoResize(sheet);
}

/****************************************************
 * ورقة المعلمات
 ****************************************************/
function setupTeachersSheet() {
  const sheet = getSheet(SHEETS.TEACHERS);

  const headers = [
    "اسم المعلمة / المعلم",
    "المسار",
    "المرحلة",
    "القسم",
    "الصف / الفصل",
    "المادة / التخصص",
    "المشرفة المسؤولة",
    "الحالة"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader(sheet, 1, headers.length);

  // صفوف فارغة جاهزة للتعبئة
  ensureRows(sheet, 501);
  sheet.getRange(2, 8, 500, 1).setValue("نشطة");

  autoResize(sheet);
}

/****************************************************
 * ورقة الصلاحيات
 ****************************************************/
function setupPermissionsSheet() {
  const sheet = getSheet(SHEETS.PERMISSIONS);

  const headers = [
    "اسم الزائرة",
    "جهة الزيارة",
    "المسار المسموح",
    "المادة / التخصص المسموح",
    "صلاحية جميع المعلمات داخل النطاق"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(2, 1, PERMISSIONS.length, headers.length).setValues(PERMISSIONS);
  formatHeader(sheet, 1, headers.length);

  autoResize(sheet);
}

/****************************************************
 * ورقة الحد الأدنى
 ****************************************************/
function setupMinimumsSheet() {
  const sheet = getSheet(SHEETS.MINIMUMS);

  const data = [
    ["جهة الزيارة", "الحد الأدنى الأسبوعي", "الحد الأدنى خلال 16 أسبوعًا"],
    ["مديرة مرحلة", 3, 48],
    ["وكيلة تعليمية", 2, 32],
    ["مشرفة تربوية", 20, 320]
  ];

  sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
  formatHeader(sheet, 1, data[0].length);
  autoResize(sheet);
}

/****************************************************
 * الملخص الأسبوعي
 ****************************************************/
function setupWeeklySummarySheet() {
  const sheet = getSheet(SHEETS.WEEKLY);

  const headers = [
    "رقم الأسبوع",
    "إجمالي المخطط",
    "إجمالي المغلق",
    "نسبة الإغلاق",
    "إجمالي المنفذ",
    "نسبة التنفيذ",
    "غير منفذة",
    "مؤجلة",
    "تمت ولم تتم المداولة",
    "عدد التعارضات",
    "غير مغلقة",
    "زيارات المديرات",
    "زيارات المشرفات",
    "زيارات الوكيلات"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader(sheet, 1, headers.length);

  const weeks = Array.from({ length: TOTAL_WEEKS }, (_, i) => [i + 1]);
  sheet.getRange(2, 1, TOTAL_WEEKS, 1).setValues(weeks);

  autoResize(sheet);
}

/****************************************************
 * ورقة البيانات الخاصة بـ Looker Studio
 ****************************************************/
function setupDataForDashboardSheet() {
  const sheet = getSheet(SHEETS.DATA);

  const headers = [
    "الأسبوع",
    "التاريخ",
    "اليوم",
    "المسار",
    "المرحلة",
    "القسم",
    "القسم المسؤول للعرض",
    "الزائرة",
    "جهة الزيارة",
    "الحالة",
    "حالة الإغلاق",
    "هل الزيارة منفذة؟",
    "هل الزيارة مغلقة؟",
    "هل يوجد تعارض؟",
    "المادة / التخصص",
    "الصف / الفصل"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  formatHeader(sheet, 1, headers.length);
  autoResize(sheet);
}

/****************************************************
 * لوحات المؤشرات
 ****************************************************/
function setupDashboards() {
  createDashboard(SHEETS.DASHBOARD, "لوحة المؤشرات الشاملة", "الكل");
  createDashboard(SHEETS.DASH_KG, "لوحة رياض الأطفال", "رياض الأطفال");
  createDashboard(SHEETS.DASH_AHLI, "لوحة قسم الأهلي", "قسم الأهلي");
  createDashboard(SHEETS.DASH_DIPLOMA, "لوحة قسم الدبلوما", "قسم الدبلوما");
}

function createDashboard(sheetName, title, filterDepartment) {
  const sheet = getSheet(sheetName);
  resetSheet(sheet);

  sheet.getRange("A1:H1").merge();
  sheet.getRange("A1").setValue(title);
  sheet.getRange("A1")
    .setFontSize(18)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setBackground("#1f4e78")
    .setFontColor("#ffffff");

  const cards = [
    ["المؤشر", "القيمة"],
    ["القسم", filterDepartment],
    ["إجمالي الزيارات المخططة", ""],
    ["إجمالي الزيارات المغلقة", ""],
    ["نسبة الإغلاق", ""],
    ["إجمالي الزيارات المنفذة", ""],
    ["نسبة التنفيذ", ""],
    ["عدد التعارضات", ""],
    ["زيارات غير مغلقة", ""]
  ];

  sheet.getRange(3, 1, cards.length, 2).setValues(cards);
  sheet.getRange("A3:B3").setFontWeight("bold").setBackground("#d9eaf7");

  sheet.getRange("D3:H3").merge();
  sheet.getRange("D3").setValue("مؤشرات أسبوعية");
  sheet.getRange("D3").setFontWeight("bold").setBackground("#d9eaf7");

  const weeklyHeaders = [
    "الأسبوع",
    "المخطط",
    "المغلق",
    "نسبة الإغلاق",
    "التعارضات"
  ];

  sheet.getRange(4, 4, 1, weeklyHeaders.length).setValues([weeklyHeaders]);
  sheet.getRange(4, 4, 1, weeklyHeaders.length).setFontWeight("bold").setBackground("#d9eaf7");

  autoResize(sheet);
}

/****************************************************
 * مفتاح الألوان
 ****************************************************/
function setupColorsSheet() {
  const sheet = getSheet(SHEETS.COLORS);

  const data = [
    ["العنصر", "المعنى", "اللون"],
    ["تمت", "زيارة منفذة", "أخضر"],
    ["لم تنفذ", "زيارة لم تنفذ", "أحمر"],
    ["تمت ولم تتم المداولة", "زيارة تمت لكن المداولة لم تكتمل", "بنفسجي"],
    ["مؤجلة", "زيارة مؤجلة بسبب موثق", "برتقالي"],
    ["مخطط لها", "زيارة مجدولة ولم تغلق بعد", "أزرق فاتح"],
    ["تعارض", "نفس الفصل محجوز في نفس الأسبوع واليوم والحصة", "أحمر داكن"],
    ["مغلقة", "زيارة أغلقت إداريًا", "أخضر فاتح"],
    ["غير مغلقة", "زيارة تحتاج متابعة", "أحمر فاتح"]
  ];

  sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
  formatHeader(sheet, 1, data[0].length);
  autoResize(sheet);
}

/****************************************************
 * القوائم المنسدلة
 ****************************************************/
function applyValidations() {
  const visits = getSheet(SHEETS.VISITS);
  const settings = getSheet(SHEETS.SETTINGS);
  const classesSheet = getSheet(SHEETS.CLASSES);
  const permissionsSheet = getSheet(SHEETS.PERMISSIONS);

  ensureRows(visits, VISIT_ROWS + 1);

  const ruleWeeks = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("A2:A17"), true)
    .setAllowInvalid(false)
    .build();

  const ruleDays = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("C2:C6"), true)
    .setAllowInvalid(false)
    .build();

  const rulePeriods = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("E2:E9"), true)
    .setAllowInvalid(false)
    .build();

  const ruleStatus = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("G2:G6"), true)
    .setAllowInvalid(false)
    .build();

  const ruleReasons = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("I2:I6"), true)
    .setAllowInvalid(true)
    .build();

  const ruleVisitorTypes = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("K2:K4"), true)
    .setAllowInvalid(false)
    .build();

  const ruleSubjects = SpreadsheetApp.newDataValidation()
    .requireValueInRange(settings.getRange("M2:M15"), true)
    .setAllowInvalid(true)
    .build();

  const ruleVisitors = SpreadsheetApp.newDataValidation()
    .requireValueInRange(permissionsSheet.getRange("A2:A100"), true)
    .setAllowInvalid(true)
    .build();

  const ruleClasses = SpreadsheetApp.newDataValidation()
    .requireValueInRange(classesSheet.getRange("D2:D200"), true)
    .setAllowInvalid(true)
    .build();

  visits.getRange(2, 1, VISIT_ROWS, 1).setDataValidation(ruleWeeks);
  visits.getRange(2, 3, VISIT_ROWS, 1).setDataValidation(ruleDays);
  visits.getRange(2, 4, VISIT_ROWS, 1).setDataValidation(rulePeriods);
  visits.getRange(2, 8, VISIT_ROWS, 1).setDataValidation(ruleClasses);
  visits.getRange(2, 10, VISIT_ROWS, 1).setDataValidation(ruleSubjects);
  visits.getRange(2, 11, VISIT_ROWS, 1).setDataValidation(ruleVisitorTypes);
  visits.getRange(2, 12, VISIT_ROWS, 1).setDataValidation(ruleVisitors);
  visits.getRange(2, 14, VISIT_ROWS, 1).setDataValidation(ruleStatus);
  visits.getRange(2, 15, VISIT_ROWS, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["نعم", "لا"], true)
      .setAllowInvalid(true)
      .build()
  );
  visits.getRange(2, 16, VISIT_ROWS, 1).setDataValidation(ruleReasons);
}

/****************************************************
 * تحديث الكل
 ****************************************************/
function updateAll() {
  checkConflicts();
  updateClosureStatus();
  updateResponsibleDepartment();
  updateWeeklySummary();
  updateDataForDashboard();
  updateDashboardValues();
  applyFormatting();
}

/****************************************************
 * فحص التعارضات
 ****************************************************/
function checkConflicts() {
  const sheet = getSheet(SHEETS.VISITS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(2, 1, lastRow - 1, VISIT_HEADERS.length).getValues();
  const map = {};

  data.forEach((row, i) => {
    const week = row[0];
    const day = row[2];
    const period = row[3];
    const cls = row[7];

    if (!week || !day || !period || !cls) return;

    const key = `${week}|${day}|${period}|${cls}`;
    if (!map[key]) map[key] = [];
    map[key].push(i);
  });

  const conflictValues = data.map(() => [""]);

  Object.keys(map).forEach(key => {
    if (map[key].length > 1) {
      map[key].forEach(index => {
        conflictValues[index] = ["تعارض"];
      });
    }
  });

  sheet.getRange(2, 18, conflictValues.length, 1).setValues(conflictValues);
}

/****************************************************
 * تحديث حالة الإغلاق
 ****************************************************/
function updateClosureStatus() {
  const sheet = getSheet(SHEETS.VISITS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(2, 1, lastRow - 1, VISIT_HEADERS.length).getValues();

  const closure = data.map(row => {
    const status = row[13];
    const reason = row[15];

    // الصفوف الفارغة تبقى بلا حالة إغلاق حتى لا تُحتسب متابعة على صف غير مستخدم
    if (!status) return [""];

    let result = "غير مغلقة";

    if (
      status === "تمت" ||
      status === "تمت ولم تتم المداولة" ||
      (status === "لم تنفذ" && reason) ||
      (status === "مؤجلة" && reason)
    ) {
      result = "مغلقة";
    }

    return [result];
  });

  sheet.getRange(2, 19, closure.length, 1).setValues(closure);
}

/****************************************************
 * تحديث القسم المسؤول للعرض
 ****************************************************/
function updateResponsibleDepartment() {
  const sheet = getSheet(SHEETS.VISITS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(2, 1, lastRow - 1, VISIT_HEADERS.length).getValues();

  const values = data.map(row => {
    const path = row[4];
    const visitor = row[11];

    // المسار هو المرجع الأساسي، واسم الزائرة بديل عند غياب المسار أو عدم وضوحه
    let dept = "";

    if (DEPARTMENTS.indexOf(path) !== -1) {
      dept = path;
    } else if (DEPARTMENTS.indexOf(VISITOR_DEPARTMENTS[visitor]) !== -1) {
      dept = VISITOR_DEPARTMENTS[visitor];
    }

    return [dept];
  });

  sheet.getRange(2, 20, values.length, 1).setValues(values);
}

/****************************************************
 * تحديث الملخص الأسبوعي
 ****************************************************/
function updateWeeklySummary() {
  const visits = getSheet(SHEETS.VISITS);
  const weekly = getSheet(SHEETS.WEEKLY);

  const lastRow = visits.getLastRow();
  const data = lastRow < 2
    ? []
    : visits.getRange(2, 1, lastRow - 1, VISIT_HEADERS.length).getValues();

  const output = [];

  for (let week = 1; week <= TOTAL_WEEKS; week++) {
    const rows = data.filter(r => Number(r[0]) === week);

    const planned = rows.filter(r => r[13]).length;
    const closed = rows.filter(r => r[18] === "مغلقة").length;
    const executed = rows.filter(r => r[13] === "تمت" || r[13] === "تمت ولم تتم المداولة").length;
    const notDone = rows.filter(r => r[13] === "لم تنفذ").length;
    const postponed = rows.filter(r => r[13] === "مؤجلة").length;
    const noDiscussion = rows.filter(r => r[13] === "تمت ولم تتم المداولة").length;
    const conflicts = rows.filter(r => r[17] === "تعارض").length;
    const notClosed = rows.filter(r => r[18] === "غير مغلقة").length;

    const managers = rows.filter(r => r[10] === "مديرة مرحلة").length;
    const supervisors = rows.filter(r => r[10] === "مشرفة تربوية").length;
    const deputies = rows.filter(r => r[10] === "وكيلة تعليمية").length;

    const closureRate = planned ? closed / planned : 0;
    const executionRate = planned ? executed / planned : 0;

    output.push([
      week,
      planned,
      closed,
      closureRate,
      executed,
      executionRate,
      notDone,
      postponed,
      noDiscussion,
      conflicts,
      notClosed,
      managers,
      supervisors,
      deputies
    ]);
  }

  weekly.getRange(2, 1, output.length, output[0].length).setValues(output);
  weekly.getRange(2, 4, output.length, 1).setNumberFormat("0%");
  weekly.getRange(2, 6, output.length, 1).setNumberFormat("0%");
}

/****************************************************
 * تحديث Data_For_Dashboard
 ****************************************************/
function updateDataForDashboard() {
  const visits = getSheet(SHEETS.VISITS);
  const dataSheet = getSheet(SHEETS.DATA);

  const lastRow = visits.getLastRow();
  const dataLastRow = dataSheet.getLastRow();

  if (dataLastRow > 1) {
    dataSheet.getRange(2, 1, dataLastRow - 1, 16).clearContent();
  }

  if (lastRow < 2) return;

  const rows = visits.getRange(2, 1, lastRow - 1, VISIT_HEADERS.length).getValues();

  const output = rows
    .filter(r => r[0] && r[13])
    .map(r => {
      const status = r[13];
      const closure = r[18];
      const conflict = r[17];

      return [
        r[0],                // الأسبوع
        r[1],                // التاريخ
        r[2],                // اليوم
        r[4],                // المسار
        r[5],                // المرحلة
        r[6],                // القسم
        r[19],               // القسم المسؤول للعرض
        r[11],               // الزائرة
        r[10],               // جهة الزيارة
        status,              // الحالة
        closure,             // حالة الإغلاق
        status === "تمت" || status === "تمت ولم تتم المداولة" ? 1 : 0,
        closure === "مغلقة" ? 1 : 0,
        conflict === "تعارض" ? 1 : 0,
        r[9],                // المادة
        r[7]                 // الفصل
      ];
    });

  if (output.length > 0) {
    ensureRows(dataSheet, output.length + 1);
    dataSheet.getRange(2, 1, output.length, output[0].length).setValues(output);
  }
}

/****************************************************
 * تحديث قيم لوحات المؤشرات
 ****************************************************/
function updateDashboardValues() {
  updateSingleDashboard(SHEETS.DASHBOARD, "الكل");
  updateSingleDashboard(SHEETS.DASH_KG, "رياض الأطفال");
  updateSingleDashboard(SHEETS.DASH_AHLI, "قسم الأهلي");
  updateSingleDashboard(SHEETS.DASH_DIPLOMA, "قسم الدبلوما");
}

function updateSingleDashboard(sheetName, department) {
  const sheet = getSheet(sheetName);
  const dataSheet = getSheet(SHEETS.DATA);

  const lastRow = dataSheet.getLastRow();

  let data = lastRow < 2 ? [] : dataSheet.getRange(2, 1, lastRow - 1, 16).getValues();

  data = data.filter(r => r[0] !== "" && r[0] !== null);

  if (department !== "الكل") {
    data = data.filter(r => r[6] === department);
  }

  const planned = data.length;
  const closed = data.filter(r => r[12] === 1).length;
  const executed = data.filter(r => r[11] === 1).length;
  const conflicts = data.filter(r => r[13] === 1).length;
  const notClosed = planned - closed;

  const closureRate = planned ? closed / planned : 0;
  const executionRate = planned ? executed / planned : 0;

  sheet.getRange("B5").setValue(planned);
  sheet.getRange("B6").setValue(closed);
  sheet.getRange("B7").setValue(closureRate).setNumberFormat("0%");
  sheet.getRange("B8").setValue(executed);
  sheet.getRange("B9").setValue(executionRate).setNumberFormat("0%");
  sheet.getRange("B10").setValue(conflicts);
  sheet.getRange("B11").setValue(notClosed);

  const weeklyOutput = [];

  for (let week = 1; week <= TOTAL_WEEKS; week++) {
    const rows = data.filter(r => Number(r[0]) === week);
    const wPlanned = rows.length;
    const wClosed = rows.filter(r => r[12] === 1).length;
    const wConflicts = rows.filter(r => r[13] === 1).length;
    const wRate = wPlanned ? wClosed / wPlanned : 0;

    weeklyOutput.push([week, wPlanned, wClosed, wRate, wConflicts]);
  }

  sheet.getRange(5, 4, weeklyOutput.length, weeklyOutput[0].length).setValues(weeklyOutput);
  sheet.getRange(5, 7, weeklyOutput.length, 1).setNumberFormat("0%");
}

/****************************************************
 * التنسيقات
 ****************************************************/
function applyFormatting() {
  const visits = getSheet(SHEETS.VISITS);
  const rowCount = Math.max(visits.getLastRow() - 1, VISIT_ROWS);

  ensureRows(visits, rowCount + 1);

  visits.getRange(1, 1, 1, VISIT_HEADERS.length)
    .setBackground("#1f4e78")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");

  visits.getRange(2, 1, rowCount, VISIT_HEADERS.length).setBackground(null);

  const rules = [];

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("تمت")
      .setBackground("#d9ead3")
      .setRanges([visits.getRange(2, 14, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("لم تنفذ")
      .setBackground("#f4cccc")
      .setRanges([visits.getRange(2, 14, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("تمت ولم تتم المداولة")
      .setBackground("#d9d2e9")
      .setRanges([visits.getRange(2, 14, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("مؤجلة")
      .setBackground("#fce5cd")
      .setRanges([visits.getRange(2, 14, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("مخطط لها")
      .setBackground("#cfe2f3")
      .setRanges([visits.getRange(2, 14, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("تعارض")
      .setBackground("#cc0000")
      .setFontColor("#ffffff")
      .setRanges([visits.getRange(2, 18, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("مغلقة")
      .setBackground("#b6d7a8")
      .setRanges([visits.getRange(2, 19, rowCount, 1)])
      .build()
  );

  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo("غير مغلقة")
      .setBackground("#ea9999")
      .setRanges([visits.getRange(2, 19, rowCount, 1)])
      .build()
  );

  visits.setConditionalFormatRules(rules);

  Object.values(SHEETS).forEach(name => {
    const s = getSheet(name);
    autoResize(s);
  });
}

/****************************************************
 * ملاحظة PDF
 ****************************************************/
function exportPdfNotice() {
  SpreadsheetApp.getUi().alert(
    "تصدير PDF يحتاج تحديد شكل التقرير النهائي أولًا. يمكن لاحقًا إضافة دالة تصدير لوحة المؤشرات أو تقرير أسبوع محدد بصيغة PDF."
  );
}

/****************************************************
 * أدوات مساعدة
 ****************************************************/
/**
 * الجدول الذي يعمل عليه النظام.
 * داخل الجدول يُستخدم الجدول النشط، وفي تطبيق الويب يُستخدم المعرف المحفوظ
 * في خصائص السكربت (يُحفظ تلقائيًا عند تنفيذ إعداد النظام).
 */
function getSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  const id = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (id) return SpreadsheetApp.openById(id);

  throw new Error(
    "تعذر تحديد جدول البيانات. نفّذي «إعداد النظام أول مرة» من داخل الجدول، " +
    "أو أضيفي الخاصية SPREADSHEET_ID في إعدادات مشروع السكربت."
  );
}

function getSheet(name) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.setRightToLeft(true);
  }
  return sheet;
}

/**
 * إفراغ الورقة من المحتوى والتنسيقات وقواعد التحقق والتنسيق الشرطي
 * لأن clear() وحدها لا تزيل القوائم المنسدلة القديمة.
 */
function resetSheet(sheet) {
  sheet.clear();
  sheet.clearConditionalFormatRules();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();

  if (sheet.getFrozenRows() > 0) sheet.setFrozenRows(0);
  if (sheet.getFrozenColumns() > 0) sheet.setFrozenColumns(0);
}

/**
 * التأكد من وجود عدد كافٍ من الصفوف قبل الكتابة،
 * لأن getRange خارج حدود الورقة يرفع خطأ.
 */
function ensureRows(sheet, requiredRows) {
  const maxRows = sheet.getMaxRows();
  if (maxRows < requiredRows) {
    sheet.insertRowsAfter(maxRows, requiredRows - maxRows);
  }
}

function formatHeader(sheet, row, cols) {
  sheet.getRange(row, 1, 1, cols)
    .setBackground("#1f4e78")
    .setFontColor("#ffffff")
    .setFontWeight("bold")
    .setHorizontalAlignment("center");
}

function autoResize(sheet) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn > 0) {
    sheet.autoResizeColumns(1, lastColumn);
  }
}
