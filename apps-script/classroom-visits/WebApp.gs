/****************************************************
 * واجهة الويب - لوحة متابعة الزيارات الصفية
 * تُنشر من: Deploy ← New deployment ← Web app
 ****************************************************/

const WEB_APP_TITLE = "لوحة متابعة الزيارات الصفية";

// عدد آخر الزيارات المعروضة في الجدول السفلي
const RECENT_VISITS_LIMIT = 15;

/**
 * نقطة الدخول لتطبيق الويب.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Dashboard")
    .setTitle(WEB_APP_TITLE)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * البيانات التي تغذي الصفحة، مقروءة من ورقة Data_For_Dashboard.
 * @param {string} department القسم المطلوب أو "الكل"
 */
function getDashboardPayload(department) {
  const dept = department && department !== "" ? department : "الكل";
  const rows = readDashboardRows(dept);
  const timezone = getSpreadsheet().getSpreadsheetTimeZone();

  return {
    department: dept,
    departments: ["الكل"].concat(DEPARTMENTS),
    totals: buildTotals(rows),
    weekly: buildWeekly(rows),
    statuses: buildStatusBreakdown(rows),
    visitors: buildVisitorProgress(rows),
    recent: buildRecentVisits(rows, timezone),
    updatedAt: Utilities.formatDate(new Date(), timezone, "yyyy-MM-dd HH:mm")
  };
}

/**
 * تحديث المؤشرات من الصفحة ثم إعادة البيانات المحدثة.
 */
function refreshAndGetPayload(department) {
  updateAll();
  return getDashboardPayload(department);
}

/****************************************************
 * بناء البيانات
 ****************************************************/
function readDashboardRows(department) {
  const dataSheet = getSheet(SHEETS.DATA);
  const lastRow = dataSheet.getLastRow();

  if (lastRow < 2) return [];

  const rows = dataSheet
    .getRange(2, 1, lastRow - 1, 16)
    .getValues()
    .filter(r => r[0] !== "" && r[0] !== null);

  return department === "الكل" ? rows : rows.filter(r => r[6] === department);
}

function buildTotals(rows) {
  const planned = rows.length;
  const closed = rows.filter(r => r[12] === 1).length;
  const executed = rows.filter(r => r[11] === 1).length;
  const conflicts = rows.filter(r => r[13] === 1).length;

  return {
    planned: planned,
    closed: closed,
    executed: executed,
    conflicts: conflicts,
    notClosed: planned - closed,
    closureRate: planned ? closed / planned : 0,
    executionRate: planned ? executed / planned : 0
  };
}

function buildWeekly(rows) {
  const weeks = [];

  for (let week = 1; week <= TOTAL_WEEKS; week++) {
    const weekRows = rows.filter(r => Number(r[0]) === week);
    const planned = weekRows.length;
    const closed = weekRows.filter(r => r[12] === 1).length;

    weeks.push({
      week: week,
      planned: planned,
      closed: closed,
      executed: weekRows.filter(r => r[11] === 1).length,
      conflicts: weekRows.filter(r => r[13] === 1).length,
      closureRate: planned ? closed / planned : 0
    });
  }

  return weeks;
}

function buildStatusBreakdown(rows) {
  return VISIT_STATUS.map(status => ({
    status: status,
    count: rows.filter(r => r[9] === status).length
  }));
}

/**
 * إنجاز كل زائرة مقارنة بالحد الأدنى الفصلي المسجل في ورقة «الحد الأدنى».
 */
function buildVisitorProgress(rows) {
  const minimums = readMinimums();
  const map = {};

  rows.forEach(r => {
    const name = r[7];
    if (!name) return;

    if (!map[name]) {
      map[name] = { name: name, role: r[8] || "", planned: 0, executed: 0, closed: 0 };
    }

    map[name].planned++;
    if (r[11] === 1) map[name].executed++;
    if (r[12] === 1) map[name].closed++;
  });

  return Object.keys(map)
    .map(name => {
      const item = map[name];
      const minimum = minimums[item.role] || 0;

      item.minimum = minimum;
      item.progress = minimum ? item.executed / minimum : 0;
      return item;
    })
    .sort((a, b) => b.executed - a.executed);
}

function readMinimums() {
  const sheet = getSheet(SHEETS.MINIMUMS);
  const lastRow = sheet.getLastRow();
  const map = {};

  if (lastRow < 2) return map;

  sheet.getRange(2, 1, lastRow - 1, 3).getValues().forEach(row => {
    if (row[0]) map[row[0]] = Number(row[2]) || 0;
  });

  return map;
}

function buildRecentVisits(rows, timezone) {
  return rows
    .slice()
    .sort((a, b) => Number(b[0]) - Number(a[0]))
    .slice(0, RECENT_VISITS_LIMIT)
    .map(r => ({
      week: r[0],
      date: r[1] instanceof Date ? Utilities.formatDate(r[1], timezone, "yyyy-MM-dd") : String(r[1] || ""),
      day: r[2] || "",
      department: r[6] || "",
      visitor: r[7] || "",
      role: r[8] || "",
      status: r[9] || "",
      closure: r[10] || "",
      conflict: r[13] === 1,
      subject: r[14] || "",
      className: r[15] || ""
    }));
}
