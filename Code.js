/***************************************
 *  Code.gs - النظام الخلفي - نسخة ديناميكية للأعوام المالية
 *  العام المالي: 1/7 من العام الحالي حتى 30/6 من العام التالي
 *  مثال: 2025/2026 = من 1/7/2025 حتى 30/6/2026
 *
 *  ✅ جميع التواريخ وأسماء الأعمدة تُحسب تلقائياً بناءً على التاريخ الحالي
 *  ✅ لا يحتاج النظام لأي تعديل يدوي عند بداية كل عام مالي جديد
 ***************************************/

/** ثابت معرف الشيت */
const SPREADSHEET_ID = "1QfbpGNTArraucUMb8yyfETICqibNK5DPjc4v7x54jMU";

/** فتح المصنف */
function getSS() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

/**
 * ✅ [جديد] حساب السنة المالية الحالية ديناميكياً
 * السنة المالية تبدأ في 1/7 وتنتهي في 30/6
 * @returns {Object} معلومات السنة المالية الحالية
 */
function getCurrentFiscalYear() {
  const now = new Date();
  const month = now.getMonth() + 1; // 1-12
  const year = now.getFullYear();

  // إذا كنا في الفترة يوليو-ديسمبر: السنة المالية = year/year+1
  // إذا كنا في الفترة يناير-يونيو:  السنة المالية = year-1/year
  const fiscalStartYear = (month >= 7) ? year : year - 1;
  const fiscalEndYear = fiscalStartYear + 1;

  return {
    startYear: fiscalStartYear,                          // مثال: 2025
    endYear: fiscalEndYear,                              // مثال: 2026
    label: `${fiscalStartYear}/${fiscalEndYear}`,        // مثال: "2025/2026"
    labelReversed: `${fiscalEndYear}/${fiscalStartYear}`,// مثال: "2026/2025"
    startDate: new Date(`${fiscalStartYear}-07-01T00:00:00`), // 1/7/2025
    endDate: new Date(`${fiscalEndYear}-06-30T23:59:59`),     // 30/6/2026
    // نافذة يوليو (الشهر الأول من العام المالي) لتعديل بيانات العام السابق
    julyStart: new Date(`${fiscalStartYear}-07-01T00:00:00`),
    julyEnd: new Date(`${fiscalStartYear}-07-31T23:59:59`),
    // نهاية العام المالي السابق
    prevEndDate: `${fiscalStartYear}/6/30`,              // مثال: "2025/6/30"
    // بداية العام المالي الحالي
    currStartDate: `${fiscalStartYear}/7/1`,             // مثال: "2025/7/1"
  };
}

/**
 * ✅ [جديد] جلب أسماء الأعمدة الديناميكية بناءً على السنة المالية الحالية
 * هذه الدالة تُعيد أسماء الأعمدة التي يُفترض أن تكون في Sheet1
 */
function getFiscalColumnNames() {
  const fy = getCurrentFiscalYear();
  const prevFY = `${fy.startYear - 1}/${fy.startYear}`; // السنة المالية السابقة مثال: 2024/2025

  return {
    // أعمدة تراكمية (حتى نهاية العام السابق)
    spentCumulative:    `ما تم صرفه من بدء العمل حتي ${fy.startYear}/6/30`,
    executedCumulative: `ما تم تنفيذه من بدء العمل حتي ${fy.startYear}/6/30`,
    // أعمدة العام المالي الحالي
    expectedSpent:      `المتوقع صرفه للعام المالى ${fy.labelReversed}`,
    funding:            `التمويل من ${fy.startYear}/7/1 حتي تاريخه`,
    spent:              `المنصرف من ${fy.startYear}/7/1 حتي تاريخه`,
    executed:           `المنفذ من ${fy.startYear}/7/1 حتي تاريخه`,
  };
}

/** قراءة رؤوس الأعمدة وتحويلها إلى خريطة {header: index0} */
function readHeaders(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h || "").trim());
  const map = {};
  headers.forEach((h, i) => { if (h) map[h] = i; });
  return { headers, map };
}

/** تنسيق التاريخ للخارج (HTML/JS) كـ yyyy-MM-dd */
function formatCellForClient(cell) {
  if (cell instanceof Date) return Utilities.formatDate(cell, "Africa/Cairo", "yyyy-MM-dd");
  return cell === undefined || cell === null ? "" : String(cell);
}

/** MD5 hash لكلمة المرور */
function hashPassword(password) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(password || "").trim())
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2))
    .join('');
}

/** دالة تحويل القيم لأرقام بأمان */
function toNumberSafe(v) {
  if (v === null || v === undefined) return 0;
  return Number(String(v).replace(/,/g, "").trim()) || 0;
}

/** إرجاع رابط السكربت */
function getScriptUrl() {
  return ScriptApp.getService().getUrl();
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/*******************************
 * نقطة الدخول لعرض صفحات HTML
 *******************************/
function doGet(e) {
  const page       = (e.parameter && e.parameter.page)       ? e.parameter.page       : "welcome";
  const email      = (e.parameter && e.parameter.email)      ? e.parameter.email      : "";
  const department = (e.parameter && e.parameter.department) ? e.parameter.department : "";
  const sectorName = (e.parameter && e.parameter.sectorName) ? e.parameter.sectorName : "";

  if (page === "sector_dashboard" && sectorName) {
    const t = HtmlService.createTemplateFromFile("sector_dashboard");
    t.sectorName = sectorName;
    return t.evaluate().setTitle("لوحة مراقبة القطاع").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (page === "admin_panel") {
    const t = HtmlService.createTemplateFromFile("admin_panel");
    return t.evaluate().setTitle("نظام المتابعة - لوحة الإدارة").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (page === "central_dashboard" && email) {
    const ss = getSS();
    const centralStaffSheet = ss.getSheetByName("central_staff");
    let userName = "", userEntity = "";
    if (centralStaffSheet) {
      const { map } = readHeaders(centralStaffSheet);
      const data = centralStaffSheet.getRange(2, 1, Math.max(0, centralStaffSheet.getLastRow() - 1), centralStaffSheet.getLastColumn()).getValues();
      const emailLower = email.toLowerCase();
      for (let i = 0; i < data.length; i++) {
        if ((String(data[i][map["البريد الاليكتروني"]] || "").toLowerCase()) === emailLower) {
          userName   = data[i][map["الاسم"]] || "";
          userEntity = data[i][map["الجهة"]] || "";
          break;
        }
      }
    }
    const trackingSheet = ss.getSheetByName("المتابعة");
    let pendingUpdates = [];
    if (trackingSheet) {
      const { map: trackMap } = readHeaders(trackingSheet);
      const trackData = trackingSheet.getRange(2, 1, Math.max(0, trackingSheet.getLastRow() - 1), trackingSheet.getLastColumn()).getValues();
      for (let i = 0; i < trackData.length; i++) {
        const row = trackData[i];
        const rowEntity = String(row[trackMap["الجهة"]] || "").trim();
        const rowStatus = String(row[trackMap["حالة التعديل"]] || "").trim();
        if (rowEntity === userEntity && rowStatus === "قيد المراجعة") {
          pendingUpdates.push({
            rowNumber:     i + 2,
            rowIndex:      row[trackMap["rowIndex"]],
            date:          row[trackMap["تاريخ التعديل"]],
            entity:        rowEntity,
            department:    row[trackMap["الادارة"]],
            operationName: row[trackMap["اسم العملية التفصيلية"]],
            fieldName:     row[trackMap["اسم الحقل"]],
            oldValue:      row[trackMap["القيمة القديمة"]],
            newValue:      row[trackMap["القيمة الجديدة"]],
            status:        rowStatus
          });
        }
      }
    }
    const t = HtmlService.createTemplateFromFile("central_dashboard");
    t.email          = email;
    t.userName       = userName;
    t.userEntity     = userEntity;
    t.pendingUpdates = pendingUpdates;
    return t.evaluate().setTitle("لوحة تحكم المستوى المركزي").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (page === "leader_dashboard" && email) {
    const t = HtmlService.createTemplateFromFile("leader_dashboard");
    t.email = email;
    return t.evaluate().setTitle("لوحة تحكم القيادة – المستوى المركزي").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (page === "edit_interface" && department) {
    const t = HtmlService.createTemplateFromFile("edit_interface");
    t.department = department;
    return t.evaluate().setTitle("تعديل البيانات").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  if (page === "login") {
    return HtmlService.createTemplateFromFile('login').evaluate().setTitle("تسجيل الدخول");
  }
  if (page === "exit") {
    return HtmlService.createHtmlOutputFromFile("exit").setTitle("خروج").setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  return HtmlService.createTemplateFromFile('welcome').evaluate().setTitle("مرحبا بك");
}

/*******************************
 * التحقق من بيانات تسجيل الدخول
 *******************************/
function checkLogin(email, password) {
  try {
    const ss = getSS();
    const sh = ss.getSheetByName("emails");
    if (!sh) return { success: false, message: "❌ شيت emails غير موجود" };

    const { map } = readHeaders(sh);
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
    const inputEmail  = String(email || "").trim().toLowerCase();
    const hashedInput = hashPassword(password);
    const ADMIN_EMAIL = "elrafey267@gmail.com";

    for (let i = 0; i < rows.length; i++) {
      const row         = rows[i];
      const storedEmail = String(row[map["البريد الاليكتروني"]] || "").toLowerCase();
      const storedHash  = String(row[map["كلمة المرور"]]       || "").trim();
      const entity      = String(row[map["الجهة"]]             || "").trim();
      const department  = String(row[map["الادارة"]]           || "").trim();

      if (storedEmail === inputEmail && storedHash === hashedInput) {
        const base = getScriptUrl();
        if (inputEmail === ADMIN_EMAIL) {
          return { success: true, role: "Admin", redirectUrl: base + `?page=admin_panel&email=${encodeURIComponent(inputEmail)}` };
        }
        if (entity === "مركزي") {
          const cs = ss.getSheetByName("central_staff");
          const { map: csMap } = readHeaders(cs);
          const csData = cs.getRange(2, 1, cs.getLastRow() - 1, cs.getLastColumn()).getValues();
          let role = "مراجع";
          for (let j = 0; j < csData.length; j++) {
            if (String(csData[j][csMap["البريد الاليكتروني"]] || "").toLowerCase() === inputEmail) {
              role = String(csData[j][csMap["الدور"]] || "مراجع").trim();
              break;
            }
          }
          const page = (role === "قيادي") ? "leader_dashboard" : "central_dashboard";
          return { success: true, role, redirectUrl: base + `?page=${page}&email=${encodeURIComponent(inputEmail)}` };
        }
        if (department === entity) {
          return { success: true, redirectUrl: base + `?page=sector_dashboard&sectorName=${encodeURIComponent(department)}` };
        }
        return { success: true, redirectUrl: base + `?page=edit_interface&department=${encodeURIComponent(department)}` };
      }
    }
    return { success: false, message: "❌ بيانات الدخول غير صحيحة" };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/*******************************
 * جلب قائمة العمليات التفصيلية لإدارة محددة
 *******************************/
function getOperations(department) {
  const ss    = getSS();
  const sheet = ss.getSheetByName("Sheet1");
  if (!sheet) return [];
  const { map }   = readHeaders(sheet);
  const lastRow   = Math.max(1, sheet.getLastRow());
  const data      = sheet.getRange(2, 1, Math.max(0, lastRow - 1), sheet.getLastColumn()).getValues();
  const operationsSet = new Set();
  for (let i = 0; i < data.length; i++) {
    if (String(data[i][map["الادارة"]] || "").trim() === department) {
      const opName = String(data[i][map["اسم العملية التفصيلية"]] || "").trim();
      if (opName) operationsSet.add(opName);
    }
  }
  return Array.from(operationsSet);
}

/*******************************
 * جلب بيانات عملية تفصيلية (للعرض في واجهة التعديل)
 * ✅ يستخدم أسماء الأعمدة الديناميكية
 *******************************/
function getOperationData(department, operationName) {
  const ss    = getSS();
  const sheet = ss.getSheetByName("Sheet1");
  if (!sheet) return { error: "شيت Sheet1 غير موجود" };
  const { map } = readHeaders(sheet);
  const lastRow = Math.max(1, sheet.getLastRow());
  const data    = sheet.getRange(2, 1, Math.max(0, lastRow - 1), sheet.getLastColumn()).getValues();

  // ✅ جلب أسماء الأعمدة ديناميكياً
  const cols = getFiscalColumnNames();
  const fy   = getCurrentFiscalYear();

  for (let i = 0; i < data.length; i++) {
    if (
      String(data[i][map["الادارة"]] || "").trim()                === department &&
      String(data[i][map["اسم العملية التفصيلية"]] || "").trim() === operationName
    ) {
      const row = data[i];

      // ✅ الإصلاح الجوهري:
      // fillForm في edit_interface تقرأ data["صرف"] وdata["صرف_حالي"] إلخ
      // saveChanges تُرسل مفاتيح بأسماء الأعمدة الكاملة (COLS.SPENT_UNTIL إلخ)
      // لذلك نُعيد كلاهما: المفاتيح القصيرة للعرض + المفاتيح الكاملة للحفظ
      return {
        // ── مفاتيح قصيرة (للعرض في fillForm) ──
        صرف:           toNumberSafe(row[map[cols.spentCumulative]]),
        تنفيذ:         toNumberSafe(row[map[cols.executedCumulative]]),
        متوقع:         toNumberSafe(row[map[cols.expectedSpent]]),
        تمويل_حالي:   toNumberSafe(row[map[cols.funding]]),
        صرف_حالي:     toNumberSafe(row[map[cols.spent]]),
        تنفيذ_حالي:   toNumberSafe(row[map[cols.executed]]),
        قيمة_تعاقدية: toNumberSafe(row[map["القيمة التعاقدية الحالية"]]),
        تعاقد_معدل:   toNumberSafe(row[map["القيمة التعاقدية المعدلة"]]),
        نهو_مقرر:     formatCellForClient(row[map["تاريخ النهو المقرر"]]),
        نهو_معدل:     formatCellForClient(row[map["تاريخ النهو المعدل"]]),
        lat:           row[map["Latitude"]]  || '',
        lng:           row[map["Longitude"]] || '',
        rowIndex:      i + 2,

        // ── السنة المالية للواجهة (لتحديث التسميات ديناميكياً) ──
        fiscalYear:    fy.label,

        // ── مفاتيح بأسماء الأعمدة الكاملة (لـ checkAndAdd في saveChanges) ──
        // يستخدمها COLS.SPENT_UNTIL وما شابه للمقارنة وإرسال dataObject
        [cols.spentCumulative]:    toNumberSafe(row[map[cols.spentCumulative]]),
        [cols.executedCumulative]: toNumberSafe(row[map[cols.executedCumulative]]),
        [cols.expectedSpent]:      toNumberSafe(row[map[cols.expectedSpent]]),
        [cols.funding]:            toNumberSafe(row[map[cols.funding]]),
        [cols.spent]:              toNumberSafe(row[map[cols.spent]]),
        [cols.executed]:           toNumberSafe(row[map[cols.executed]]),
      };
    }
  }
  return { error: "لم يتم العثور على العملية" };
}

/*******************************
 * إنشاء ورقة المتابعة إذا لم تكن موجودة
 *******************************/
function createTrackingSheet() {
  const ss = getSS();
  let sheet = ss.getSheetByName("المتابعة");
  if (!sheet) {
    sheet = ss.insertSheet("المتابعة");
    sheet.appendRow([
      "rowIndex", "تاريخ التعديل", "الجهة", "الادارة",
      "اسم العملية التفصيلية", "اسم الحقل",
      "القيمة القديمة", "القيمة الجديدة", "حالة التعديل"
    ]);
  }
  return sheet;
}

/*******************************
 * تسجيل تعديل في سجل المتابعة
 *******************************/
function logTrackingChange(rowIndex, entity, department, operationName, fieldName, oldValue, newValue) {
  const sheet  = createTrackingSheet();
  const status = (fieldName === "القيمة التعاقدية المعدلة" || fieldName === "تاريخ النهو المعدل")
                 ? "قيد المراجعة" : "";
  sheet.appendRow([rowIndex, new Date(), entity, department, operationName, fieldName, oldValue, newValue, status]);
}

/*******************************
 * تحديث بيانات عملية من واجهة الإدارة
 * ✅ يحسب نافذة يوليو ديناميكياً من السنة المالية الحالية
 * ✅ يجلب أسماء الأعمدة ديناميكياً
 *******************************/
function updateOperation(rowIndex, dataObject) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName("Sheet1");
    if (!sheet) return { success: false, message: "شيت Sheet1 غير موجود" };

    const { headers, map } = readHeaders(sheet);
    const row = sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0];

    const entity        = row[map["الجهة"]];
    const department    = row[map["الادارة"]];
    const operationName = row[map["اسم العملية التفصيلية"]];

    // ✅ حساب السنة المالية الحالية ونافذة يوليو ديناميكياً
    const fy   = getCurrentFiscalYear();
    const cols = getFiscalColumnNames();
    const now  = new Date();

    function toNumberSafeLocal(v) {
      if (v === null || v === undefined) return 0;
      return Number(String(v).replace(/,/g, "").trim()) || 0;
    }
    function parseDateSafe(v) {
      if (!v) return null;
      if (v instanceof Date) return v;
      const d = new Date(String(v));
      return isNaN(d) ? null : d;
    }

    // ✅ الحقول التي يسمح تعديلها فقط خلال يوليو (أول شهر من العام المالي الجديد)
    const julyFields = [
      cols.spentCumulative,
      cols.executedCumulative,
      cols.expectedSpent
    ];

    // ✅ الحقول المتاحة دائماً طوال العام المالي
    const alwaysFields = [
      cols.funding,
      cols.spent,
      cols.executed
    ];

    // 1) تحديث حقول يوليو
    for (const field of julyFields) {
      if (!dataObject.hasOwnProperty(field)) continue;
      const colIdx = map[field];
      if (colIdx === undefined) continue;
      const oldVal = toNumberSafeLocal(row[colIdx]);
      const newVal = toNumberSafeLocal(dataObject[field]);
      if (newVal === oldVal) continue;

      if (!(now >= fy.julyStart && now <= fy.julyEnd)) {
        // ✅ رسالة الخطأ ديناميكية
        return { success: false, message: `❌ لا يمكن تعديل الحقل '${field}' إلا خلال شهر يوليو ${fy.startYear} (أول شهر من العام المالي ${fy.label}).` };
      }
      if (newVal < oldVal) {
        return { success: false, message: `❌ القيمة الجديدة لـ '${field}' لا يمكن أن تقل عن القيمة الحالية.` };
      }
      sheet.getRange(rowIndex, colIdx + 1).setValue(newVal);
      logTrackingChange(rowIndex, entity, department, operationName, field, oldVal, newVal);
    }

    // 2) تحديث الحقول المتاحة دائماً
    for (const field of alwaysFields) {
      if (!dataObject.hasOwnProperty(field)) continue;
      const colIdx = map[field];
      if (colIdx === undefined) continue;
      const oldVal = toNumberSafeLocal(row[colIdx]);
      const newVal = toNumberSafeLocal(dataObject[field]);
      if (newVal === oldVal) continue;
      if (newVal < oldVal) {
        return { success: false, message: `❌ القيمة الجديدة لـ '${field}' لا يمكن أن تقل عن القيمة الحالية.` };
      }
      sheet.getRange(rowIndex, colIdx + 1).setValue(newVal);
      logTrackingChange(rowIndex, entity, department, operationName, field, oldVal, newVal);
    }

    // 3) تاريخ النهو المعدل
    if (dataObject.hasOwnProperty("تاريخ النهو المعدل") && String(dataObject["تاريخ النهو المعدل"] || "").trim() !== "") {
      const newDateStr = dataObject["تاريخ النهو المعدل"];
      const oldDateStr = row[map["تاريخ النهو المقرر"]];
      const newDate    = parseDateSafe(newDateStr);
      const oldDate    = parseDateSafe(oldDateStr);
      if (!newDate) return { success: false, message: "❌ تاريخ النهو المعدل غير صالح." };
      if (!oldDate) return { success: false, message: "❌ تاريخ النهو المقرر غير صالح في الشيت الرئيسي." };
      if (newDate < oldDate) return { success: false, message: "❌ تاريخ النهو المعدل لا يمكن أن يكون أقل من تاريخ النهو المقرر." };
      if (newDateStr !== formatCellForClient(oldDateStr)) {
        logTrackingChange(rowIndex, entity, department, operationName, "تاريخ النهو المعدل", formatCellForClient(oldDateStr), formatCellForClient(newDateStr));
      }
    }

    // 4) القيمة التعاقدية المعدلة
    if (dataObject.hasOwnProperty("القيمة التعاقدية المعدلة")) {
      const newVal           = toNumberSafeLocal(dataObject["القيمة التعاقدية المعدلة"]);
      const currentContractVal = toNumberSafeLocal(row[map["القيمة التعاقدية الحالية"]]);
      const oldContractMod   = toNumberSafeLocal(row[map["القيمة التعاقدية المعدلة"]]);
      if (newVal < currentContractVal) {
        return { success: false, message: "❌ القيمة التعاقدية المعدلة لا يمكن أن تقل عن القيمة التعاقدية الحالية." };
      }
      if (newVal !== oldContractMod) {
        logTrackingChange(rowIndex, entity, department, operationName, "القيمة التعاقدية المعدلة", oldContractMod, newVal);
      }
    }

    return { success: true, message: "تم حفظ التعديلات (تم تسجيل ما استلزم المتابعة)." };
  } catch (err) {
    return { success: false, message: "❌ خطأ أثناء الحفظ: " + err.message };
  }
}

/*******************************
 * جلب التعديلات المقترحة المعلقة لموظف المستوى المركزي
 *******************************/
function normalizeText(txt) {
  return String(txt || "").trim().replace(/\s+/g, " ");
}

function getPendingUpdatesForReviewer(userEmail) {
  const ss               = getSS();
  const centralStaffSheet = ss.getSheetByName("central_staff");
  if (!centralStaffSheet) return [];
  const { map: csMap }  = readHeaders(centralStaffSheet);
  const csData          = centralStaffSheet.getRange(2, 1, Math.max(0, centralStaffSheet.getLastRow() - 1), centralStaffSheet.getLastColumn()).getValues();
  let userEntity        = "";
  const emailLower      = String(userEmail || "").toLowerCase();
  for (let i = 0; i < csData.length; i++) {
    if (String(csData[i][csMap["البريد الاليكتروني"]] || "").toLowerCase() === emailLower) {
      userEntity = normalizeText(csData[i][csMap["الجهة"]]);
      break;
    }
  }
  if (!userEntity) return [];
  const trackingSheet = ss.getSheetByName("المتابعة");
  if (!trackingSheet) return [];
  const { map: trackMap } = readHeaders(trackingSheet);
  const trackData         = trackingSheet.getRange(2, 1, Math.max(0, trackingSheet.getLastRow() - 1), trackingSheet.getLastColumn()).getValues();
  const filtered = [];
  for (let i = 0; i < trackData.length; i++) {
    const row       = trackData[i];
    const rowEntity = normalizeText(row[trackMap["الجهة"]]);
    const rowStatus = String(row[trackMap["حالة التعديل"]] || "").trim();
    if (rowEntity === userEntity && rowStatus === "قيد المراجعة") {
      filtered.push({
        rowNumber:     i + 2,
        rowIndex:      row[trackMap["rowIndex"]],
        date:          row[trackMap["تاريخ التعديل"]],
        entity:        rowEntity,
        department:    row[trackMap["الادارة"]],
        operationName: row[trackMap["اسم العملية التفصيلية"]],
        fieldName:     row[trackMap["اسم الحقل"]],
        oldValue:      row[trackMap["القيمة القديمة"]],
        newValue:      row[trackMap["القيمة الجديدة"]],
        status:        rowStatus
      });
    }
  }
  return filtered;
}

/*******************************
 * مراجعة تعديل في ورقة المتابعة (قبول أو رفض)
 *******************************/
function reviewUpdate(rowNumber, accept) {
  const ss            = getSS();
  const trackingSheet = ss.getSheetByName("المتابعة");
  if (!trackingSheet) return { success: false, message: "شيت المتابعة غير موجود" };
  const { map: trackMap } = readHeaders(trackingSheet);
  const lastRow = trackingSheet.getLastRow();
  if (rowNumber < 2 || rowNumber > lastRow) return { success: false, message: "رقم الصف غير صالح" };
  const rowData   = trackingSheet.getRange(rowNumber, 1, 1, trackingSheet.getLastColumn()).getValues()[0];
  const statusCol = trackMap["حالة التعديل"] + 1;
  if (accept) {
    const mainRowIndex = rowData[trackMap["rowIndex"]];
    const fieldName    = rowData[trackMap["اسم الحقل"]];
    const newValue     = rowData[trackMap["القيمة الجديدة"]];
    const mainSheet    = ss.getSheetByName("Sheet1");
    if (!mainSheet) return { success: false, message: "شيت البيانات الرئيسي غير موجود" };
    const { headers: mainHeaders } = readHeaders(mainSheet);
    const colIndex = mainHeaders.indexOf(fieldName);
    if (colIndex === -1) return { success: false, message: "اسم الحقل غير موجود في الشيت الرئيسي" };
    const parsedDate = (typeof newValue === "string" && /^\d{4}-\d{2}-\d{2}$/.test(newValue)) ? new Date(newValue) : null;
    if (parsedDate && !isNaN(parsedDate)) {
      mainSheet.getRange(mainRowIndex, colIndex + 1).setValue(parsedDate);
    } else {
      mainSheet.getRange(mainRowIndex, colIndex + 1).setValue(newValue);
    }
    trackingSheet.getRange(rowNumber, statusCol).setValue("تم قبول التعديل");
    const revDateIdx = trackMap["تاريخ مراجعة"];
    if (revDateIdx !== undefined) trackingSheet.getRange(rowNumber, revDateIdx + 1).setValue(new Date());
    return { success: true, message: "تم قبول التعديل وتحديث الشيت الرئيسي." };
  } else {
    trackingSheet.getRange(rowNumber, statusCol).setValue("تم رفض التعديل");
    const revDateIdx = trackMap["تاريخ مراجعة"];
    if (revDateIdx !== undefined) trackingSheet.getRange(rowNumber, revDateIdx + 1).setValue(new Date());
    return { success: true, message: "تم رفض التعديل." };
  }
}

/*******************************
 * جلب تفاصيل العملية من Sheet1 بناءً على رقم صف المتابعة
 *******************************/
function getOperationDetails(followRowNumber) {
  const ss            = getSS();
  const trackingSheet = ss.getSheetByName("المتابعة");
  const mainSheet     = ss.getSheetByName("Sheet1");
  const trackHeaders  = trackingSheet.getRange(1, 1, 1, trackingSheet.getLastColumn()).getValues()[0];
  const trackRow      = trackingSheet.getRange(followRowNumber, 1, 1, trackingSheet.getLastColumn()).getValues()[0];
  const mapTrack = {};
  trackHeaders.forEach((h, i) => mapTrack[h] = i);
  const mainRowIndex        = trackRow[mapTrack["rowIndex"]];
  const operationNameFromTrack = trackRow[mapTrack["اسم العملية التفصيلية"]];
  const mainData    = mainSheet.getDataRange().getValues();
  const mainHeaders = mainData[0];
  let targetRow     = mainData[mainRowIndex - 1];
  const nameIdx     = mainHeaders.indexOf("اسم العملية التفصيلية");
  if (!targetRow || (nameIdx !== -1 && targetRow[nameIdx] !== operationNameFromTrack)) {
    for (let i = 1; i < mainData.length; i++) {
      if (mainData[i][nameIdx] === operationNameFromTrack) { targetRow = mainData[i]; break; }
    }
  }
  if (!targetRow) return null;
  const result = {};
  mainHeaders.forEach((header, index) => {
    let value = targetRow[index];
    if (value instanceof Date) value = Utilities.formatDate(value, "Africa/Cairo", "dd/MM/yyyy");
    result[header] = value;
  });
  return result;
}

/*******************************
 * جلب بيانات الإدارة من Sheet1
 *******************************/
function getDepartmentData(departmentName) {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("Sheet1");
  const data  = sheet.getDataRange().getValues();
  const headers = data.shift();

  const deptColIndex = headers.findIndex(h => String(h).trim() === "الادارة");
  if (deptColIndex === -1) throw new Error("عمود 'الإدارة' غير موجود");

  const filtered = data.filter(row => String(row[deptColIndex]).trim() === String(departmentName).trim());

  // ✅ الإصلاح: لا نحوّل الأرقام إلى String هنا — نتركها كأرقام
  // التحويل لـ String كان يجعل Google Sheets يفسّر الأرقام الكبيرة كتواريخ
  // نحوّل فقط: Date → نص مُنسَّق، null/undefined → ""، بقية القيم تبقى كما هي
  const sanitizedRows = filtered.map(r => r.map(c => {
    if (c === null || c === undefined) return "";
    if (c instanceof Date) return Utilities.formatDate(c, "Africa/Cairo", "dd/MM/yyyy");
    return c; // ✅ أرقام تبقى أرقاماً، نصوص تبقى نصوصاً
  }));

  return { headers: headers.map(h => String(h)), rows: sanitizedRows };
}

/*******************************
 * جلب بيانات التقرير للمستوى المركزي
 *******************************/
function getCentralEntityReportData(userEntity) {
  const ss        = SpreadsheetApp.openById(SPREADSHEET_ID);
  const mainSheet = ss.getSheetByName("Sheet1");
  if (!mainSheet) throw new Error("الشيت الرئيسي غير موجود");
  const data    = mainSheet.getDataRange().getValues();
  const headers = data.shift();
  const entityIndex = headers.findIndex(h => String(h).trim() === "الجهة");
  if (entityIndex === -1) throw new Error("عمود الجهة غير موجود");
  const ignoreCols = ["مسلسل", "Latitude", "Longitude"]
    .map(col => headers.findIndex(h => h === col))
    .filter(i => i !== -1);
  const visibleHeaders = headers.filter((h, i) => !ignoreCols.includes(i));

  // ✅ الإصلاح: نُنسِّق التواريخ هنا ونترك الأرقام كأرقام (لا String)
  const rows = data
    .filter(r => String(r[entityIndex] || "").trim().toLowerCase() === String(userEntity || "").trim().toLowerCase())
    .map(r => r
      .filter((cell, i) => !ignoreCols.includes(i))
      .map(cell => {
        if (cell === null || cell === undefined) return "";
        if (cell instanceof Date) return Utilities.formatDate(cell, "Africa/Cairo", "dd/MM/yyyy");
        return cell; // ✅ أرقام تبقى أرقاماً
      })
    );
  return { headers: visibleHeaders, rows };
}

function getCentralEntityReport(userEntity) {
  const data = getCentralEntityReportData(userEntity);
  if (!data || !data.headers || data.headers.length === 0) {
    return "<p style='text-align:center;font-weight:bold;'>لا توجد بيانات لعرضها</p>";
  }
  let html = "<table><thead><tr>";
  data.headers.forEach(h => html += `<th>${h}</th>`);
  html += "</tr></thead><tbody>";
  data.rows.forEach(row => {
    html += "<tr>";
    row.forEach(cell => {
      // ✅ القيم جاهزة من getCentralEntityReportData (تواريخ مُنسَّقة، أرقام كأرقام)
      html += `<td>${cell ?? ""}</td>`;
    });
    html += "</tr>";
  });
  html += "</tbody></table>";
  return html;
}

/*******************************
 * جلب بيانات لوحة القيادة
 * ✅ يستخدم أسماء الأعمدة الديناميكية
 *******************************/
function getLeaderDashboardData(email) {
  const ss   = SpreadsheetApp.openById(SPREADSHEET_ID);
  const cols = getFiscalColumnNames(); // ✅ ديناميكي
  const fy   = getCurrentFiscalYear();

  // جلب اسم القائد
  let leaderName = "غير معروف";
  try {
    const staffSheet = ss.getSheetByName("central_staff");
    if (staffSheet) {
      const staffData    = staffSheet.getDataRange().getValues();
      const staffHeaders = staffData.shift().map(h => h.toString().trim());
      const sMap = {};
      staffHeaders.forEach((h, i) => sMap[h] = i);
      const leaderRow = staffData.find(r => String(r[sMap["البريد الاليكتروني"]] || "").toLowerCase() === email.toLowerCase());
      if (leaderRow) leaderName = leaderRow[sMap["الاسم"]] || leaderName;
    }
  } catch(e) { Logger.log("خطأ في اسم القائد: " + e.message); }

  let rows = [];
  const kpi = { total: 0, totalValue: 0, entities: 0, executedOld: 0, spent: 0, executed: 0 };

  try {
    const mainSheet  = ss.getSheetByName("Sheet1");
    const data       = mainSheet.getDataRange().getValues();
    const rawHeaders = data.shift().map(h => h.toString().trim());
    const col = {};
    rawHeaders.forEach((h, i) => col[h] = i);
    const entitiesSet = new Set();

    const cleanNumber = (val) => Number(String(val).replace(/,/g, "").replace(/[^\d.-]/g, "")) || 0;
    const fmtDate     = (val) => val instanceof Date ? Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy/MM/dd") : (val || "");

    rows = data.map(r => {
      const getVal = (h) => col[h] !== undefined ? r[col[h]] : "";
      const currentVal     = cleanNumber(getVal("القيمة التعاقدية الحالية"));
      const spentCurr      = cleanNumber(getVal(cols.spent));          // ✅ ديناميكي
      const executedCurr   = cleanNumber(getVal(cols.executed));       // ✅ ديناميكي
      const executedOld    = cleanNumber(getVal(cols.executedCumulative)); // ✅ ديناميكي
      kpi.totalValue  += currentVal;
      kpi.spent       += spentCurr;
      kpi.executed    += executedCurr;
      kpi.executedOld += executedOld;
      if (getVal("الجهة")) entitiesSet.add(getVal("الجهة"));
      return [
        getVal("الجهة"),
        getVal("الادارة"),
        getVal("اسم المشروع"),
        getVal("العملية الفرعية"),
        getVal("مسلسل"),
        getVal("اسم العملية التفصيلية"),
        getVal("المحافظه"),
        getVal("الشركة المنفذة"),
        fmtDate(getVal("تاريخ البدء المقرر")),
        fmtDate(getVal("تاريخ النهو المقرر")),
        currentVal.toLocaleString(),
        getVal("القيمة التعاقدية المعدلة"),
        spentCurr.toLocaleString(),
        executedCurr.toLocaleString(),
        executedOld.toLocaleString(),
        getVal("المعتمد"),
        getVal("الملاحظات")
      ];
    });
    kpi.total    = rows.length;
    kpi.entities = entitiesSet.size;
  } catch(e) { Logger.log("خطأ في معالجة البيانات: " + e.message); }

  return {
    profile:    { name: leaderName },
    kpi:        kpi,
    rows:       rows,
    fiscalYear: fy.label // ✅ إرسال السنة المالية للواجهة
  };
}

/*******************************
 * جلب بيانات لوحة القطاع
 * ✅ يستخدم أسماء الأعمدة الديناميكية
 *******************************/
function getSectorFullPackage(sectorName) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName("Sheet1");
    if (!sheet) throw new Error("شيت Sheet1 غير موجود");
    const data       = sheet.getDataRange().getValues();
    const rawHeaders = data.shift().map(h => String(h).trim());
    const cols       = getFiscalColumnNames(); // ✅ ديناميكي

    const entityIdx   = rawHeaders.indexOf("الجهة");
    const contractIdx = rawHeaders.indexOf("القيمة التعاقدية الحالية");
    const spentIdx    = rawHeaders.indexOf(cols.spent);    // ✅ ديناميكي
    const execIdx     = rawHeaders.indexOf(cols.executed); // ✅ ديناميكي

    const excludedHeaders = ["الجهة", "مسلسل", "Latitude", "Longitude"];
    const visibleHeaders  = rawHeaders.filter(h => !excludedHeaders.includes(h));
    const visibleIndices  = rawHeaders.map((h, i) => excludedHeaders.includes(h) ? -1 : i).filter(i => i !== -1);

    let totalContract = 0, totalSpent = 0, totalExecuted = 0, filteredRows = [];
    data.forEach(row => {
      if (String(row[entityIdx]).trim() === String(sectorName).trim()) {
        totalContract += (Number(row[contractIdx]) || 0);
        totalSpent    += (Number(row[spentIdx])    || 0);
        totalExecuted += (Number(row[execIdx])     || 0);
        const cleanRow = visibleIndices.map(idx => {
          let cell = row[idx];
          if (cell instanceof Date) return Utilities.formatDate(cell, "Africa/Cairo", "yyyy-MM-dd");
          return (cell === null || cell === undefined) ? "" : String(cell);
        });
        filteredRows.push(cleanRow);
      }
    });
    return {
      stats: { totalOperations: filteredRows.length, totalContract, totalSpent, totalExecuted },
      table: { headers: visibleHeaders, rows: filteredRows },
      fiscalYear: getCurrentFiscalYear().label // ✅ إرسال السنة المالية
    };
  } catch (err) {
    return { error: err.message };
  }
}

/*******************************
 * جلب ملخص لوحة الأدمن
 * ✅ السنة المالية ديناميكية
 *******************************/
function getAdminDashboardData() {
  try {
    const ss           = getSS();
    const emailSheet   = ss.getSheetByName("emails");
    const trackSheet   = ss.getSheetByName("المتابعة");
    const mainSheet    = ss.getSheetByName("Sheet1");
    const totalUsers   = emailSheet.getLastRow() - 1;
    let pendingCount   = 0;
    if (trackSheet) {
      const trackData  = trackSheet.getDataRange().getValues();
      const statusIdx  = trackData[0].indexOf("حالة التعديل");
      pendingCount     = trackData.filter(row => row[statusIdx] === "قيد المراجعة").length;
    }
    const totalOperations = mainSheet.getLastRow() - 1;
    const fy = getCurrentFiscalYear(); // ✅ ديناميكي
    return {
      success: true,
      stats: {
        users:       totalUsers,
        pending:     pendingCount,
        ops:         totalOperations,
        currentYear: fy.label // ✅ ديناميكي
      }
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/*******************************
 * توليد كلمات المرور
 *******************************/
/*******************************
 * إضافة مستخدم جديد من واجهة الأدمن
 * يُضاف في شيت emails ويُولَّد له كلمة مرور تلقائية
 *******************************/
function addNewUser(email, entity, dept, role) {
  try {
    const ss    = getSS();
    const sheet = ss.getSheetByName("emails");
    if (!sheet) return { success: false, message: "شيت emails غير موجود" };

    // التحقق من عدم تكرار البريد
    const { map } = readHeaders(sheet);
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const emails = sheet.getRange(2, map["البريد الاليكتروني"] + 1, lastRow - 1, 1).getValues();
      const exists = emails.some(r => String(r[0]).toLowerCase() === email.toLowerCase());
      if (exists) return { success: false, message: "البريد الإلكتروني مسجّل مسبقاً في النظام." };
    }

    // توليد كلمة مرور عشوائية
    const plain  = generateRandomPassword(12);
    const hashed = hashPassword(plain);

    // إضافة الصف (الترتيب: الادارة | البريد | كلمة المرور | الجهة | original_password)
    // نبني الصف حسب الرؤوس الفعلية للشيت لتجنب أخطاء الترتيب
    const newRow = new Array(sheet.getLastColumn()).fill("");
    newRow[map["البريد الاليكتروني"]]  = email;
    newRow[map["الجهة"]]               = entity;
    newRow[map["الادارة"]]             = dept;
    newRow[map["كلمة المرور"]]         = hashed;
    newRow[map["original_password"]]   = plain;
    if (map["الدور"] !== undefined) newRow[map["الدور"]] = role || "";

    sheet.appendRow(newRow);

    // إذا كان قيادياً أو مراجعاً مركزياً → أضفه في central_staff أيضاً
    if (role === "قيادي" || role === "مراجع") {
      const csSheet = ss.getSheetByName("central_staff");
      if (csSheet) {
        const { map: csMap } = readHeaders(csSheet);
        const csRow = new Array(csSheet.getLastColumn()).fill("");
        csRow[csMap["البريد الاليكتروني"]] = email;
        csRow[csMap["الجهة"]]              = entity;
        if (csMap["الدور"] !== undefined) csRow[csMap["الدور"]] = role;
        csSheet.appendRow(csRow);
      }
    }

    return { success: true, password: plain, message: "تم إنشاء المستخدم بنجاح." };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function generatePasswordsForEmailsSheet() {
  const ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("emails");
  const data  = sheet.getDataRange().getValues();
  const header = data[0];
  const idxOriginal = header.indexOf("original_password");
  const idxHashed   = header.indexOf("كلمة المرور");
  for (let i = 1; i < data.length; i++) {
    if (!data[i][idxOriginal]) {
      const plain  = generateRandomPassword();
      const hashed = hashPassword(plain);
      sheet.getRange(i + 1, idxOriginal + 1).setValue(plain);
      sheet.getRange(i + 1, idxHashed   + 1).setValue(hashed);
    }
  }
}

function generateRandomPassword(length = 10) {
  const chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789!@#$%^&*";
  let password = "";
  for (let i = 0; i < length; i++) {
    password += chars.charAt(Math.floor(Math.random() * chars.length));
  }
  return password;
}

/*******************************
 * التحقق من الأعمدة المطلوبة
 * ✅ يتحقق من الأعمدة الديناميكية الخاصة بالسنة الحالية
 *******************************/
function validateColumns() {
  const ss        = SpreadsheetApp.openById(SPREADSHEET_ID);
  const mainSheet = ss.getSheetByName("Sheet1");
  const headers   = mainSheet.getRange(1, 1, 1, mainSheet.getLastColumn()).getValues()[0];
  const cols      = getFiscalColumnNames(); // ✅ ديناميكي

  const requiredColumns = [
    "الجهة", "الادارة", "اسم المشروع", "العملية الفرعية", "مسلسل",
    "اسم العملية التفصيلية", "المحافظه", "الشركة المنفذة",
    "تاريخ البدء المقرر", "تاريخ النهو المقرر", "تاريخ النهو المعدل",
    "القيمة التعاقدية الحالية", "القيمة التعاقدية المعدلة",
    cols.spent, cols.executed, cols.funding,
    cols.spentCumulative, cols.executedCumulative, cols.expectedSpent,
    "المعتمد", "الملاحظات"
  ];

  const missingColumns = requiredColumns.filter(col => !headers.includes(col));
  if (missingColumns.length > 0) {
    Logger.log("⚠️ الأعمدة المفقودة: " + missingColumns.join(", "));
    return false;
  }
  Logger.log("✅ جميع الأعمدة المطلوبة موجودة");
  return true;
}

/*******************************
 * محرك ترحيل العام المالي - نسخة ديناميكية مُصلحة
 *
 * يقوم بـ:
 * 1. إنشاء نسخة أرشيفية من الشيت الرئيسي
 * 2. ترحيل المنصرف والمنفذ للأعمدة التراكمية
 * 3. تصفير أعمدة العام الحالي
 * 4. تحديث أسماء الأعمدة للسنة الجديدة
 *
 * ✅ يعمل تلقائياً مع أي عام مالي دون تعديل يدوي
 *******************************/
function runFiscalYearMigration() {
  const ss        = getSS();
  const mainSheet = ss.getSheetByName("Sheet1");

  try {
    // 1. الأرشفة قبل التعديل
    const backupName = archiveSheetBeforeMigration(ss, mainSheet);

    // 2. قراءة البيانات
    const { headers, map } = readHeaders(mainSheet);
    const lastRow = mainSheet.getLastRow();
    if (lastRow < 2) return { success: false, message: "❌ الشيت فارغ، لا يوجد بيانات لترحيلها." };

    const dataRange = mainSheet.getRange(2, 1, lastRow - 1, headers.length);
    const data      = dataRange.getValues();

    // ✅ جلب أسماء الأعمدة ديناميكياً (من السنة الحالية قبل الترحيل)
    const cols = getFiscalColumnNames();

    // التحقق من وجود الأعمدة المطلوبة
    const checkCol = (name) => {
      if (map[name] === undefined) throw new Error(`العمود '${name}' غير موجود في الشيت. يرجى التحقق من أسماء الأعمدة.`);
    };
    checkCol(cols.spent);
    checkCol(cols.executed);
    checkCol(cols.spentCumulative);
    checkCol(cols.executedCumulative);
    checkCol(cols.funding);
    checkCol(cols.expectedSpent);

    // 3. منطق الترحيل
    for (let i = 0; i < data.length; i++) {
      // أ- ترحيل المنصرف
      const currentSpent = toNumberSafe(data[i][map[cols.spent]]);
      const oldSpent     = toNumberSafe(data[i][map[cols.spentCumulative]]);
      data[i][map[cols.spentCumulative]] = oldSpent + currentSpent;
      data[i][map[cols.spent]]           = 0;

      // ب- ترحيل المنفذ
      const currentExec = toNumberSafe(data[i][map[cols.executed]]);
      const oldExec     = toNumberSafe(data[i][map[cols.executedCumulative]]);
      data[i][map[cols.executedCumulative]] = oldExec + currentExec;
      data[i][map[cols.executed]]           = 0;

      // ج- تصفير التمويل والمتوقع
      data[i][map[cols.funding]]       = 0;
      data[i][map[cols.expectedSpent]] = 0;
    }

    // 4. كتابة البيانات المحدثة
    dataRange.setValues(data);

    // 5. ✅ تحديث رؤوس الأعمدة ديناميكياً (زيادة السنوات بمقدار 1)
    const updatedHeaders = headers.map(h =>
      h.replace(/\d{4}/g, year => (parseInt(year) + 1).toString())
    );
    mainSheet.getRange(1, 1, 1, updatedHeaders.length).setValues([updatedHeaders]);

    return {
      success: true,
      message: `✅ تمت المهمة بنجاح!\n1. تم إنشاء الأرشيف باسم: ${backupName}\n2. تم تحديث الشيت الرئيسي للعام المالي الجديد.`
    };
  } catch (err) {
    return { success: false, message: "❌ فشل محرك الترحيل: " + err.message };
  }
}

/**
 * ✅ إنشاء نسخة أرشيفية من الشيت قبل الترحيل
 */
function archiveSheetBeforeMigration(ss, mainSheet) {
  const fy          = getCurrentFiscalYear(); // ✅ ديناميكي
  const archiveName = `Archive_${fy.startYear}_${fy.endYear}`;

  if (ss.getSheetByName(archiveName)) {
    throw new Error(`يوجد أرشيف سابق بنفس الاسم (${archiveName}). يرجى حذفه أو تغييره أولاً.`);
  }

  const archiveSheet = mainSheet.copyTo(ss);
  archiveSheet.setName(archiveName);
  archiveSheet.protect().setDescription(`أرشيف تاريخي للعام المالي ${fy.label}`);
  return archiveName;
}

/**
 * دالة تصدير بيانات القيادة إلى Excel
 * ✅ أسماء الأعمدة في التصدير ديناميكية
 */
function exportLeaderDataToExcel(email) {
  try {
    const data = getLeaderDashboardData(email || "");
    const fy   = getCurrentFiscalYear(); // ✅ ديناميكي

    if (!data.rows || data.rows.length === 0) throw new Error("لا توجد بيانات للتصدير");

    const newSS = SpreadsheetApp.create(`تقرير_القيادة_${fy.label}_${new Date().getTime()}`);
    const sheet = newSS.getActiveSheet();
    sheet.setName("بيانات القيادة");

    sheet.appendRow([`📊 تقرير لوحة المستوى القيادي - العام المالي ${fy.label}`]);
    sheet.appendRow(["تاريخ التقرير:", new Date()]);
    sheet.appendRow([]);
    sheet.appendRow(["المؤشر", "القيمة"]);
    sheet.appendRow(["إجمالي العمليات",        data.kpi.total]);
    sheet.appendRow(["إجمالي القيمة التعاقدية", data.kpi.totalValue]);
    sheet.appendRow(["عدد الجهات",              data.kpi.entities]);
    sheet.appendRow([`إجمالي المنصرف (${fy.startYear}/7/1)`, data.kpi.spent]);
    sheet.appendRow([`إجمالي المنفذ  (${fy.startYear}/7/1)`, data.kpi.executed]);
    sheet.appendRow([]);

    const headers = [
      "الجهة", "الإدارة", "اسم المشروع", "العملية الفرعية", "مسلسل",
      "اسم العملية التفصيلية", "المحافظة", "الشركة المنفذة",
      "تاريخ البدء", "تاريخ الانتهاء",
      "القيمة التعاقدية الحالية", "القيمة التعاقدية المعدلة",
      `المنصرف (${fy.startYear}/7/1)`, `المنفذ (${fy.startYear}/7/1)`,
      "المعتمد", "الملاحظات"
    ];
    const headerRow = sheet.getLastRow() + 1;
    sheet.appendRow(headers);
    const headerRange = sheet.getRange(headerRow, 1, 1, headers.length);
    headerRange.setBackground("#005792").setFontColor("white").setFontWeight("bold").setHorizontalAlignment("center");

    data.rows.forEach(row => sheet.appendRow(row));

    const titleRange = sheet.getRange(1, 1, 1, 2);
    titleRange.merge().setBackground("#005792").setFontColor("white").setFontWeight("bold").setFontSize(14).setHorizontalAlignment("center");
    sheet.autoResizeColumns(1, headers.length);

    const file = DriveApp.getFileById(newSS.getId());
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (error) {
    throw new Error("فشل تصدير البيانات: " + error.message);
  }
}
