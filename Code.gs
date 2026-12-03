// ═══════════════════════════════════════════════════════════════════════════
//  COMPLETE ATTENDANCE SYSTEM — VERSION 4.0 (CLEANED)
//  Features: QR Attendance + Live Dashboard + Half Day Detection + Performance Screen
//
//  TIMING RULES:
//  Late Check-in     : After 10:20 AM
//  Early Check-out   : Before 6:30 PM
//  Half Day (CI)     : Check-in between 11:30 AM and 2:00 PM
//  Half Day (CO)     : Check-out before 5:00 PM
//
//  DEPLOYMENT: Google Apps Script Web App (FREE LIFETIME)
//  Updated: May 2026
// ═══════════════════════════════════════════════════════════════════════════

// ── CONFIG ─────────────────────────────────────────────────────────────────
const SHEET_ID   = "1bQpiCMMZyMQo9WCJlOjnV3UsaoGb0XPKuLFWwiRbUg0";
const DATA_SHEET = "Employees Code List";
const ATT_SHEET  = "Attendance";
const HOL_SHEET  = "Holidays Unigen";

const OFFICE_LAT = 28.6812156;
const OFFICE_LNG = 77.017456;
const ALLOWED_RADIUS_METERS = 100;

// ── TIMING CONFIG ──────────────────────────────────────────────────────────
const LATE_CHECKIN_HOUR   = 10;
const LATE_CHECKIN_MIN    = 20;

const EARLY_CHECKOUT_HOUR = 18;
const EARLY_CHECKOUT_MIN  = 30;

const HALF_DAY_CI_START_HOUR = 11;
const HALF_DAY_CI_START_MIN  = 30;
const HALF_DAY_CI_END_HOUR   = 14;
const HALF_DAY_CI_END_MIN    = 0;

const HALF_DAY_CO_HOUR = 17;
const HALF_DAY_CO_MIN  = 0;

// ── COLOR CONFIG ───────────────────────────────────────────────────────────
const LATE_BG  = "#FFCCCC";
const LATE_FG  = "#CC0000";
const EARLY_BG = "#FFCCCC";
const EARLY_FG = "#CC0000";
const HALF_BG  = "#FFF3CD";
const HALF_FG  = "#856404";


// ═══════════════════════════════════════════════════════════════════════════
//  MENU — 4 options only
// ═══════════════════════════════════════════════════════════════════════════
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("📋 Attendance Tools")
    .addItem("🗓️ Generate Master + Summary (Choose Month)", "buildMasterAndSummary")
    .addItem("📋 Generate Enhanced Summary (Half Day)", "buildEnhancedSummaryAuto")
    .addSeparator()
    .addItem("⚡ Auto-Refresh ON (Har 1 Ghanta)", "setupAutoRefresh")
    .addItem("🛑 Auto-Refresh Band Karo", "removeAutoRefresh")
    .addToUi();
}

// ═══════════════════════════════════════════════════════════════════════════
//  AUTO CURRENT MONTH ENTRY POINTS
// ═══════════════════════════════════════════════════════════════════════════
function buildEnhancedSummaryAuto() {
  var now = new Date();
  generateEnhancedSummarySheet(now.getMonth() + 1, now.getFullYear());
  SpreadsheetApp.getUi().alert(
    "✅ Enhanced Summary Ready!\n\nSheet: 'ESummary - " +
    getMonthName(now.getMonth() + 1) + " " + now.getFullYear() + "'\n\n" +
    "Half Day, Late, Early Out — sab kuch included hai."
  );
}

// ═══════════════════════════════════════════════════════════════════════════
//  MANUAL MONTH CHOOSE ENTRY POINTS
// ═══════════════════════════════════════════════════════════════════════════
function buildMasterAndSummary() {
  var ui = SpreadsheetApp.getUi();
  var monthResp = ui.prompt("Month Enter Karein", "Konsa MONTH? (1-12):", ui.ButtonSet.OK_CANCEL);
  if (monthResp.getSelectedButton() !== ui.Button.OK) return;
  var yearResp  = ui.prompt("Year Enter Karein", "Konsa YEAR? (e.g. 2026):", ui.ButtonSet.OK_CANCEL);
  if (yearResp.getSelectedButton() !== ui.Button.OK) return;
  var month = parseInt(monthResp.getResponseText().trim());
  var year  = parseInt(yearResp.getResponseText().trim());
  if (isNaN(month) || month < 1 || month > 12 || isNaN(year)) { ui.alert("❌ Invalid month/year."); return; }
  generateMonthlySheet(month, year);
  generateSummarySheet(month, year);
  ui.alert("✅ Done! " + getMonthName(month) + " " + year + " ki Master + Summary Sheet ready!");
}


// ═══════════════════════════════════════════════════════════════════════════
//  MAIN WEB APP ROUTER
// ═══════════════════════════════════════════════════════════════════════════
function doGet(e) {
  var page = e && e.parameter && e.parameter.page ? e.parameter.page : "attendance";

  if (page === "api") {
    var action = e.parameter.action || "";
    var month  = parseInt(e.parameter.month) || (new Date().getMonth() + 1);
    var year   = parseInt(e.parameter.year)  || new Date().getFullYear();
    var result = {};
    if (action === "getDashboard")        result = getDashboardData(month, year);
    else if (action === "getTodayStatus") result = getTodayStatusData();
    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }

  if (page === "dashboard") {
    return HtmlService.createHtmlOutput(getDashboardHTML())
      .setTitle("Attendance Dashboard — UG 2026")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutput(getAttendanceHTML())
    .setTitle("Attendance Register QR 2026")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// ═══════════════════════════════════════════════════════════════════════════
//  HALF DAY HELPERS
// ═══════════════════════════════════════════════════════════════════════════
function isHalfDayCI(timeStr) {
  if (!timeStr || timeStr.trim() === "") return false;
  try {
    var t = parseTimeStr(timeStr);
    var totalMins = t.h * 60 + t.m;
    var startMins = HALF_DAY_CI_START_HOUR * 60 + HALF_DAY_CI_START_MIN;
    var endMins   = HALF_DAY_CI_END_HOUR   * 60 + HALF_DAY_CI_END_MIN;
    return totalMins >= startMins && totalMins <= endMins;
  } catch(e) { return false; }
}

function isHalfDayCO(timeStr) {
  if (!timeStr || timeStr.trim() === "" || timeStr === "-") return false;
  try {
    var t = parseTimeStr(timeStr);
    var totalMins = t.h * 60 + t.m;
    if (totalMins < 360) return false;
    var threshold = HALF_DAY_CO_HOUR * 60 + HALF_DAY_CO_MIN;
    return totalMins < threshold;
  } catch(e) { return false; }
}


// ═══════════════════════════════════════════════════════════════════════════
//  ENHANCED SUMMARY SHEET GENERATOR
// ═══════════════════════════════════════════════════════════════════════════
function generateEnhancedSummarySheet(month, year) {
  var ss        = SpreadsheetApp.openById(SHEET_ID);
  var empSheet  = ss.getSheetByName(DATA_SHEET);
  var attSheet  = ss.getSheetByName(ATT_SHEET);
  var sheetName = "ESummary - " + getMonthName(month) + " " + year;
  var sh        = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);
  sh.clearContents(); sh.clearFormats();
  sh.setFrozenRows(0); sh.setFrozenColumns(0);

  var tz       = Session.getScriptTimeZone();
  var today    = new Date();
  var holidays = getHolidays(month, year);

  var empData   = empSheet.getDataRange().getValues();
  var employees = [];
  for (var i = 1; i < empData.length; i++) {
    var r = empData[i];
    if (!r[2] || r[2].toString().trim() === "") continue;
    employees.push({
      name: r[0] ? r[0].toString().trim() : "",
      designation: r[6] ? r[6].toString().trim() : "",
      dept: r[5] ? r[5].toString().trim() : "General",
      code: r[2].toString().trim()
    });
  }

  var attData = attSheet ? attSheet.getDataRange().getValues() : [[]];
  var attMap  = {};
  for (var j = 1; j < attData.length; j++) {
    var row = attData[j];
    if (!row[0]) continue;
    var ds = "";
    try {
      ds = row[0].toString().indexOf("-") > -1
           ? row[0].toString().trim()
           : Utilities.formatDate(new Date(row[0]), tz, "dd-MM-yyyy");
    } catch(ex) { continue; }
    var pts = ds.split("-");
    if (pts.length < 3 || parseInt(pts[1]) !== month || parseInt(pts[2]) !== year) continue;
    var code = row[2] ? row[2].toString().trim() : "";
    if (!code) continue;
    if (!attMap[code]) attMap[code] = {};
    var rawIn = "", rawOut = "";
    try {
      if (row[5]) rawIn  = row[5] instanceof Date ? Utilities.formatDate(row[5], tz, "hh:mm a") : formatTimeShort(row[5].toString());
      if (row[6]) rawOut = row[6] instanceof Date ? Utilities.formatDate(row[6], tz, "hh:mm a") : formatTimeShort(row[6].toString());
    } catch(fe) {}
    attMap[code][ds] = { timeIn: rawIn, timeOut: rawOut, duration: row[7] ? (parseFloat(row[7].toString().replace(/[^0-9.]/g,"")) || 0) : 0 };
  }


  var daysInMonth = new Date(year, month, 0).getDate();
  var workingDays = [];
  for (var d = 1; d <= daysInMonth; d++) {
    var dt = new Date(year, month - 1, d);
    if (dt.getDay() === 0 || dt > today) continue;
    var dKey = d.toString().padStart(2,"0") + "-" + month.toString().padStart(2,"0") + "-" + year;
    if (holidays[dKey]) continue;
    workingDays.push(dKey);
  }
  var totalWD = workingDays.length;

  var sRow = 1;
  sh.getRange(sRow, 1, 1, 13).merge()
    .setValue("📊  ENHANCED ATTENDANCE SUMMARY  —  " + getMonthName(month).toUpperCase() + " " + year)
    .setFontSize(16).setFontWeight("bold")
    .setBackground("#1E1B4B").setFontColor("white")
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  sh.setRowHeight(sRow, 48); sRow++;

  sh.getRange(sRow, 1, 1, 13).merge()
    .setValue(
      "📅 Working Days (so far): " + totalWD +
      "    👥 Total Employees: " + employees.length +
      "    🎉 Holidays: " + Object.keys(holidays).length +
      "    ⏰ Late After: 10:20 AM" +
      "    🚪 Early Before: 6:30 PM" +
      "    🟡 Half Day CI: 11:30 AM – 2:00 PM  |  Half Day CO: Before 5:00 PM" +
      "    🔄 Generated: " + Utilities.formatDate(today, tz, "dd-MM-yyyy hh:mm a")
    )
    .setFontSize(9).setBackground("#E0E7FF").setFontColor("#3730A3")
    .setHorizontalAlignment("center").setWrap(true);
  sh.setRowHeight(sRow, 36); sRow++;


  var legendData = [
    ["🟢 ≥95% Excellent", "#DCFCE7", "#166534"],
    ["🟡 75–94% Good",    "#FEF9C3", "#854D0E"],
    ["🔴 <75% Critical",  "#FEE2E2", "#991B1B"],
    ["🟠 Late (>10:20AM)","#FFCCCC", "#CC0000"],
    ["🟠 Early (<6:30PM)","#FFCCCC", "#CC0000"],
    ["🟡 Half Day CI (11:30–2PM)", "#FFF3CD", "#856404"],
    ["🟡 Half Day CO (<5PM)", "#FFF3CD", "#856404"]
  ];
  for (var lg = 0; lg < legendData.length; lg++) {
    sh.getRange(sRow, lg + 1)
      .setValue(legendData[lg][0])
      .setBackground(legendData[lg][1]).setFontColor(legendData[lg][2])
      .setFontWeight("bold").setFontSize(9)
      .setHorizontalAlignment("center").setVerticalAlignment("middle");
  }
  sh.getRange(sRow, 8, 1, 6).merge().setValue("").setBackground("#F8FAFF");
  sh.setRowHeight(sRow, 26); sRow++;

  sh.getRange(sRow, 1, 1, 13).merge().setBackground("#F8FAFF");
  sh.setRowHeight(sRow, 6); sRow++;

  var headers = [
    "#", "Employee Name", "Designation", "Code",
    "Present", "Absent", "🟡 Half\nDay",
    "⏰ Late\nCheck-In", "🚪 Early\nCheck-Out",
    "Total\nHrs", "Attend.\n%", "Trend", "Status"
  ];
  sh.getRange(sRow, 1, 1, 13).setValues([headers])
    .setFontWeight("bold").setFontSize(11)
    .setBackground("#1E40AF").setFontColor("white")
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setWrap(true);
  sh.setRowHeight(sRow, 44);
  var headerRow = sRow; sRow++;


  var gP=0, gA=0, gHD=0, gL=0, gE=0, gH=0;
  var empResults = [];

  for (var e = 0; e < employees.length; e++) {
    var emp = employees[e];
    var present=0, absent=0, halfDay=0, late=0, earlyOut=0, hrs=0;

    for (var w = 0; w < workingDays.length; w++) {
      var rec = attMap[emp.code] && attMap[emp.code][workingDays[w]]
                ? attMap[emp.code][workingDays[w]] : null;
      if (!rec || rec.timeIn === "") { absent++; continue; }
      present++;
      var hdCI = isHalfDayCI(rec.timeIn);
      var hdCO = rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== ""
                 && isHalfDayCO(rec.timeOut);
      if (hdCI || hdCO) halfDay++;
      if (isLateCI(rec.timeIn)) late++;
      if (rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== "" && isEarlyCO(rec.timeOut)) earlyOut++;
      var dVal = parseFloat(rec.duration);
      if (!isNaN(dVal)) hrs += dVal;
    }

    gP+=present; gA+=absent; gHD+=halfDay; gL+=late; gE+=earlyOut; gH+=hrs;
    var pct    = totalWD > 0 ? (present / totalWD) * 100 : 0;
    var pctTxt = pct.toFixed(1) + "%";

    var trendStr = "";
    var last7 = workingDays.slice(-7);
    for (var t7 = 0; t7 < last7.length; t7++) {
      var r7 = attMap[emp.code] && attMap[emp.code][last7[t7]] ? attMap[emp.code][last7[t7]] : null;
      if (!r7 || !r7.timeIn) trendStr += "✗";
      else if (isHalfDayCI(r7.timeIn) || (r7.timeOut && r7.timeOut !== "-" && isHalfDayCO(r7.timeOut))) trendStr += "½";
      else trendStr += "✓";
    }

    var statusParts = [];
    if (pct >= 95) statusParts.push("✅ Excellent");
    else if (pct >= 75) statusParts.push("👍 Good");
    else statusParts.push("⚠ Critical");
    if (halfDay > 0) statusParts.push("½ " + halfDay + " Half Day");
    if (late > 3) statusParts.push("🔴 Late x" + late);
    else if (late > 0) statusParts.push("🟡 Late x" + late);
    if (earlyOut > 3) statusParts.push("🔴 Early x" + earlyOut);
    else if (earlyOut > 0) statusParts.push("🟡 Early x" + earlyOut);
    if (absent > 3) statusParts.push("🔴 Abs x" + absent);

    empResults.push({
      emp, present, absent, halfDay, late, earlyOut,
      hrs, pct, pctTxt, trendStr, statusTxt: statusParts.join("  |  ")
    });
  }


  for (var er = 0; er < empResults.length; er++) {
    var res = empResults[er];
    var bg  = er % 2 === 0 ? "#FFFFFF" : "#F0F4FF";
    sh.getRange(sRow, 1, 1, 13).setValues([[
      er + 1, res.emp.name, res.emp.designation, res.emp.code,
      res.present, res.absent, res.halfDay, res.late, res.earlyOut,
      res.hrs.toFixed(2), res.pctTxt, res.trendStr, res.statusTxt
    ]]).setBackground(bg).setHorizontalAlignment("center").setFontSize(11);

    sh.getRange(sRow, 2).setHorizontalAlignment("left").setFontWeight("bold");
    sh.getRange(sRow, 3).setHorizontalAlignment("left").setFontSize(10).setFontColor("#6B7280");
    sh.getRange(sRow, 12).setFontSize(9).setFontColor("#374151").setHorizontalAlignment("center");
    sh.getRange(sRow, 13).setHorizontalAlignment("left").setFontSize(9);

    var pctCell = sh.getRange(sRow, 11);
    if (res.pct >= 95) pctCell.setBackground("#DCFCE7").setFontColor("#166534").setFontWeight("bold");
    else if (res.pct >= 75) pctCell.setBackground("#FEF9C3").setFontColor("#854D0E").setFontWeight("bold");
    else pctCell.setBackground("#FEE2E2").setFontColor("#991B1B").setFontWeight("bold");

    if (res.absent > 3) sh.getRange(sRow, 6).setBackground("#FEE2E2").setFontColor("#991B1B").setFontWeight("bold");

    var hdCell = sh.getRange(sRow, 7);
    if (res.halfDay > 2) hdCell.setBackground(HALF_BG).setFontColor(HALF_FG).setFontWeight("bold");
    else if (res.halfDay > 0) hdCell.setBackground("#FFFBEB").setFontColor("#92400E");

    var lCell = sh.getRange(sRow, 8);
    if (res.late > 3) lCell.setBackground(LATE_BG).setFontColor(LATE_FG).setFontWeight("bold");
    else if (res.late > 0) lCell.setBackground("#FFF3CD").setFontColor("#856404");

    var eCell = sh.getRange(sRow, 9);
    if (res.earlyOut > 3) eCell.setBackground(EARLY_BG).setFontColor(EARLY_FG).setFontWeight("bold");
    else if (res.earlyOut > 0) eCell.setBackground("#FFF3CD").setFontColor("#856404");

    sh.setRowHeight(sRow, 32); sRow++;
  }


  var avgPct = employees.length > 0 && totalWD > 0
               ? ((gP / (totalWD * employees.length)) * 100).toFixed(1) + "%" : "0%";
  sh.getRange(sRow, 1, 1, 13).setValues([[
    "", "▶ TOTAL / AVERAGE", "", "", gP, gA, gHD, gL, gE,
    gH.toFixed(2), avgPct, "", ""
  ]]).setFontWeight("bold").setFontSize(12)
    .setBackground("#1E40AF").setFontColor("white")
    .setHorizontalAlignment("center");
  sh.getRange(sRow, 2).setHorizontalAlignment("left");
  sh.setRowHeight(sRow, 38); sRow += 2;

  // HALF DAY DETAIL SECTION
  sh.getRange(sRow, 1, 1, 13).merge()
    .setValue("🟡  HALF DAY DETAIL  —  Employee + Date wise breakdown")
    .setFontSize(13).setFontWeight("bold")
    .setBackground("#78350F").setFontColor("white")
    .setHorizontalAlignment("center");
  sh.setRowHeight(sRow, 34); sRow++;

  sh.getRange(sRow, 1, 1, 8).setValues([[
    "Date", "Employee Name", "Code", "Check-In", "Check-Out", "Hours", "Half Day Reason", ""
  ]]).setFontWeight("bold").setFontSize(11)
    .setBackground("#FEF3C7").setFontColor("#92400E")
    .setHorizontalAlignment("center");
  sh.setRowHeight(sRow, 30); sRow++;

  var hdCount = 0;
  for (var w2 = 0; w2 < workingDays.length; w2++) {
    for (var e2 = 0; e2 < employees.length; e2++) {
      var emp2 = employees[e2];
      var rec2 = attMap[emp2.code] && attMap[emp2.code][workingDays[w2]]
                 ? attMap[emp2.code][workingDays[w2]] : null;
      if (!rec2 || rec2.timeIn === "") continue;
      var hdCI2 = isHalfDayCI(rec2.timeIn);
      var hdCO2 = rec2.timeOut && rec2.timeOut !== "-" && rec2.timeOut !== ""
                  && isHalfDayCO(rec2.timeOut);
      if (!hdCI2 && !hdCO2) continue;

      var reason = "";
      if (hdCI2 && hdCO2) reason = "⚠ Both: Check-in 11:30AM–2PM + Check-out before 5:00 PM";
      else if (hdCI2) reason = "⏰ Check-in between 11:30 AM – 2:00 PM  →  Half Day";
      else reason = "🚪 Check-out before 5:00 PM  →  Half Day";

      var rowBg2 = hdCount % 2 === 0 ? "#FFFBEB" : "#FEF9C3";
      var durTxt = rec2.duration ? rec2.duration + " hrs" : "—";
      sh.getRange(sRow, 1, 1, 7).setValues([[
        workingDays[w2], emp2.name, emp2.code, rec2.timeIn, rec2.timeOut || "—", durTxt, reason
      ]]).setBackground(rowBg2).setHorizontalAlignment("center");
      sh.getRange(sRow, 2).setHorizontalAlignment("left").setFontWeight("bold");
      sh.getRange(sRow, 7).setHorizontalAlignment("left").setFontColor(HALF_FG).setFontWeight("bold");
      sh.getRange(sRow, 8, 1, 6).merge().setBackground(rowBg2);
      sh.setRowHeight(sRow, 26); sRow++; hdCount++;
    }
  }


  if (hdCount === 0) {
    sh.getRange(sRow, 1, 1, 13).merge()
      .setValue("✅ Is month mein koi Half Day record nahi mila.")
      .setBackground("#DCFCE7").setFontColor("#166534")
      .setFontWeight("bold").setHorizontalAlignment("center");
    sh.setRowHeight(sRow, 30); sRow++;
  } else {
    sRow++;
    sh.getRange(sRow, 1, 1, 13).merge()
      .setValue("📊  Half Day Count per Employee")
      .setFontSize(12).setFontWeight("bold")
      .setBackground("#92400E").setFontColor("white")
      .setHorizontalAlignment("center");
    sh.setRowHeight(sRow, 28); sRow++;

    sh.getRange(sRow, 1, 1, 4).setValues([["Employee Name", "Code", "Half Day Count", "Status"]])
      .setFontWeight("bold").setBackground("#FEF3C7").setFontColor("#92400E").setHorizontalAlignment("center");
    sh.setRowHeight(sRow, 26); sRow++;

    for (var hc = 0; hc < empResults.length; hc++) {
      if (empResults[hc].halfDay === 0) continue;
      var hcBg = empResults[hc].halfDay > 2 ? "#FFF3CD" : "#FFFBEB";
      sh.getRange(sRow, 1, 1, 4).setValues([[
        empResults[hc].emp.name, empResults[hc].emp.code, empResults[hc].halfDay,
        empResults[hc].halfDay > 4 ? "⚠ High — Review Needed" :
        empResults[hc].halfDay > 2 ? "🟡 Moderate" : "✓ Low"
      ]]).setBackground(hcBg).setHorizontalAlignment("center");
      sh.getRange(sRow, 1).setHorizontalAlignment("left").setFontWeight("bold");
      sh.getRange(sRow, 4).setHorizontalAlignment("left")
        .setFontColor(empResults[hc].halfDay > 4 ? "#991B1B" : empResults[hc].halfDay > 2 ? "#856404" : "#166534")
        .setFontWeight("bold");
      sh.setRowHeight(sRow, 26); sRow++;
    }
  }
  sRow++;

  // Holidays section
  var holKeys = Object.keys(holidays);
  if (holKeys.length > 0) {
    sh.getRange(sRow, 1, 1, 13).merge()
      .setValue("🎉  HOLIDAYS THIS MONTH")
      .setFontSize(12).setFontWeight("bold")
      .setBackground("#3730A3").setFontColor("white")
      .setHorizontalAlignment("center");
    sh.setRowHeight(sRow, 28); sRow++;
    for (var h = 0; h < holKeys.length; h++) {
      sh.getRange(sRow, 1).setValue(holKeys[h]).setFontWeight("bold").setHorizontalAlignment("center").setBackground("#E0E7FF").setFontColor("#3730A3");
      sh.getRange(sRow, 2, 1, 12).merge().setValue(holidays[holKeys[h]]).setBackground("#E0E7FF").setFontColor("#3730A3").setFontWeight("bold");
      sh.setRowHeight(sRow, 24); sRow++;
    }
    sRow++;
  }


  // Legend
  sh.getRange(sRow, 1, 1, 13).merge()
    .setValue("🗝  LEGEND")
    .setFontWeight("bold").setBackground("#374151").setFontColor("white")
    .setHorizontalAlignment("center");
  sh.setRowHeight(sRow, 26); sRow++;

  var legendFull = [
    ["🟢 Green (Attendance %)",   "≥ 95% — Excellent Attendance"],
    ["🟡 Yellow (Attendance %)",  "75–94% — Good, keep improving"],
    ["🔴 Red (Attendance %)",     "< 75% — Needs Improvement / HR Action"],
    ["🟡 Yellow (Half Day CI)",   "Check-in between 11:30 AM – 2:00 PM = Half Day"],
    ["🟡 Yellow (Half Day CO)",   "Check-out before 5:00 PM = Half Day"],
    ["🔴 Red (Half Day col)",     "> 2 Half Days in month — Warning"],
    ["🔴 Red (Late Check-In)",    "> 3 Late entries (after 10:20 AM)"],
    ["🔴 Red (Early Checkout)",   "> 3 Early departures (before 6:30 PM)"],
    ["🔴 Red (Absent)",           "> 3 Absents — Warning"],
    ["Trend (✓ ½ ✗)",            "Last 7 working days: ✓ Full day  |  ½ Half day  |  ✗ Absent"],
    ["🎉 HOL",                    "Holiday — Not counted in Absent or Working Days"],
    ["☀️ SUN",                   "Sunday — Weekly Off (not counted)"]
  ];
  for (var l = 0; l < legendFull.length; l++) {
    sh.getRange(sRow, 1).setValue(legendFull[l][0]).setFontWeight("bold");
    sh.getRange(sRow, 2, 1, 12).merge().setValue(legendFull[l][1]);
    sh.setRowHeight(sRow, 22); sRow++;
  }

  // Column Widths
  sh.setColumnWidth(1, 38); sh.setColumnWidth(2, 145); sh.setColumnWidth(3, 145);
  sh.setColumnWidth(4, 85); sh.setColumnWidth(5, 68); sh.setColumnWidth(6, 68);
  sh.setColumnWidth(7, 72); sh.setColumnWidth(8, 85); sh.setColumnWidth(9, 90);
  sh.setColumnWidth(10, 75); sh.setColumnWidth(11, 80); sh.setColumnWidth(12, 95);
  sh.setColumnWidth(13, 200);
  sh.setFrozenRows(headerRow);
  sh.setFrozenColumns(2);
  Logger.log("✅ Enhanced Summary done: " + sheetName + " | HalfDays: " + hdCount);
}


// ═══════════════════════════════════════════════════════════════════════════
//  MASTER SHEET GENERATOR
// ═══════════════════════════════════════════════════════════════════════════
function generateMonthlySheet(month, year) {
  var ss       = SpreadsheetApp.openById(SHEET_ID);
  var empSheet = ss.getSheetByName(DATA_SHEET);
  var attSheet = ss.getSheetByName(ATT_SHEET);
  var sheetName = "Master - " + getMonthName(month) + " " + year;
  var ms = ss.getSheetByName(sheetName);
  if (!ms) ms = ss.insertSheet(sheetName);
  ms.setFrozenRows(0); ms.setFrozenColumns(0);
  ms.clearContents(); ms.clearFormats(); ms.clearConditionalFormatRules();

  var holidays  = getHolidays(month, year);
  var empData   = empSheet.getDataRange().getValues();
  var employees = [];
  for (var i = 1; i < empData.length; i++) {
    var r = empData[i];
    if (!r[2] || r[2].toString().trim() === "") continue;
    employees.push({ name: r[0]?r[0].toString().trim():"", designation: r[6]?r[6].toString().trim():"", code: r[2].toString().trim() });
  }

  var attData = attSheet ? attSheet.getDataRange().getValues() : [[]];
  var attMap  = {};
  var tz      = Session.getScriptTimeZone();
  for (var j = 1; j < attData.length; j++) {
    var row = attData[j];
    if (!row[0]) continue;
    var ds = "";
    try { ds = row[0].toString().indexOf("-") > -1 ? row[0].toString().trim() : Utilities.formatDate(new Date(row[0]), tz, "dd-MM-yyyy"); } catch(ex) { continue; }
    var pts = ds.split("-");
    if (pts.length < 3 || parseInt(pts[1]) !== month || parseInt(pts[2]) !== year) continue;
    var code = row[2] ? row[2].toString().trim() : "";
    if (!code) continue;
    if (!attMap[code]) attMap[code] = {};
    var rawIn = "", rawOut = "";
    try {
      if (row[5]) rawIn  = row[5] instanceof Date ? Utilities.formatDate(row[5], tz, "hh:mm a") : formatTimeShort(row[5].toString());
      if (row[6]) rawOut = row[6] instanceof Date ? Utilities.formatDate(row[6], tz, "hh:mm a") : formatTimeShort(row[6].toString());
    } catch(fe) {}
    attMap[code][ds] = { timeIn: rawIn, timeOut: rawOut, duration: row[7] ? row[7].toString() : "" };
  }

  var daysInMonth = new Date(year, month, 0).getDate();
  var days = [];
  for (var d = 1; d <= daysInMonth; d++) { var dt = new Date(year, month - 1, d); days.push({ day: d, dow: dt.getDay() }); }
  var today     = new Date();
  var totalCols = 2 + (daysInMonth * 2) + 1;


  ms.getRange(1, 1, 1, totalCols).merge()
    .setValue("UG ATTENDANCE SHEET — " + getMonthName(month).toUpperCase() + " " + year)
    .setFontSize(14).setFontWeight("bold").setBackground("#4F46E5").setFontColor("white").setHorizontalAlignment("center");
  ms.setRowHeight(1, 38);

  ms.getRange(2, 1).setValue("Name").setFontWeight("bold").setBackground("#1E40AF").setFontColor("white").setHorizontalAlignment("center").setVerticalAlignment("middle");
  ms.getRange(2, 2).setValue("Designation").setFontWeight("bold").setBackground("#1E40AF").setFontColor("white").setHorizontalAlignment("center").setVerticalAlignment("middle");

  var col = 3;
  for (var d2 = 0; d2 < days.length; d2++) {
    var isSun    = days[d2].dow === 0;
    var dateKey2 = days[d2].day.toString().padStart(2,"0") + "-" + month.toString().padStart(2,"0") + "-" + year;
    var isHol2   = !!holidays[dateKey2];
    var hdrBg    = isSun ? "#FEF9C3" : isHol2 ? "#E0E7FF" : "#DBEAFE";
    var hdrFg    = isSun ? "#B91C1C" : isHol2 ? "#3730A3" : "#1E3A8A";
    ms.getRange(2, col, 1, 2).merge().setValue(days[d2].day).setHorizontalAlignment("center").setFontWeight("bold").setFontColor(hdrFg).setBackground(hdrBg);
    col += 2;
  }
  ms.getRange(2, col).setValue("Pres").setFontWeight("bold").setBackground("#DCFCE7").setFontColor("#166534").setHorizontalAlignment("center");
  ms.setRowHeight(2, 28);

  ms.getRange(3, 1).setValue("").setBackground("#374151");
  ms.getRange(3, 2).setValue("").setBackground("#374151");
  col = 3;
  for (var d3 = 0; d3 < days.length; d3++) {
    var isSun2   = days[d3].dow === 0;
    var dateKey3 = days[d3].day.toString().padStart(2,"0") + "-" + month.toString().padStart(2,"0") + "-" + year;
    var isHol3   = !!holidays[dateKey3];
    var subBg    = isSun2 ? "#FEF9C3" : isHol3 ? "#E0E7FF" : "#EFF6FF";
    ms.getRange(3, col).setValue("IN").setFontWeight("bold").setFontSize(9).setBackground(subBg).setHorizontalAlignment("center").setFontColor("#374151");
    ms.getRange(3, col + 1).setValue("OUT").setFontWeight("bold").setFontSize(9).setBackground(subBg).setHorizontalAlignment("center").setFontColor("#374151");
    col += 2;
  }
  ms.getRange(3, col).setValue("").setBackground("#DCFCE7");
  ms.setRowHeight(3, 22);


  for (var e = 0; e < employees.length; e++) {
    var emp = employees[e], dataRow = 4 + e, presCount = 0, rowBg = e % 2 === 0 ? "#FFFFFF" : "#F0F4FF";
    ms.getRange(dataRow, 1).setValue(emp.name).setFontWeight("bold").setBackground(rowBg).setFontSize(11).setVerticalAlignment("middle");
    ms.getRange(dataRow, 2).setValue(emp.designation).setBackground(rowBg).setFontSize(9).setFontColor("#6B7280").setVerticalAlignment("middle");
    col = 3;
    for (var d4 = 0; d4 < days.length; d4++) {
      var dayObj = days[d4], isSun3 = dayObj.dow === 0;
      var dd4 = dayObj.day.toString().padStart(2, "0"), mm4 = month.toString().padStart(2, "0");
      var dateKey = dd4 + "-" + mm4 + "-" + year;
      var recDate = new Date(year, month - 1, dayObj.day), isFuture = recDate > today;
      if (isSun3) {
        ms.getRange(dataRow, col, 1, 2).merge().setValue("SUN").setBackground("#FEF9C3").setFontColor("#92400E").setFontWeight("bold").setFontSize(8).setHorizontalAlignment("center").setVerticalAlignment("middle");
      } else if (holidays[dateKey]) {
        ms.getRange(dataRow, col, 1, 2).merge().setValue("🎉 " + holidays[dateKey]).setBackground("#E0E7FF").setFontColor("#3730A3").setFontWeight("bold").setFontSize(7).setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
      } else if (isFuture) {
        ms.getRange(dataRow, col).setValue("").setBackground("#F9FAFB");
        ms.getRange(dataRow, col + 1).setValue("").setBackground("#F9FAFB");
      } else {
        var rec = attMap[emp.code] && attMap[emp.code][dateKey] ? attMap[emp.code][dateKey] : null;
        if (rec && rec.timeIn !== "") {
          presCount++;
          var late2  = isLateCI(rec.timeIn);
          var early2 = rec.timeOut && rec.timeOut !== "-" && isEarlyCO(rec.timeOut);
          var hd2    = isHalfDayCI(rec.timeIn) || (rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== "" && isHalfDayCO(rec.timeOut));
          var inBg   = hd2 ? HALF_BG : late2 ? LATE_BG : rowBg;
          var inFg   = hd2 ? HALF_FG : late2 ? LATE_FG : "#111827";
          var outBg  = hd2 ? HALF_BG : early2 ? EARLY_BG : rowBg;
          var outFg  = hd2 ? HALF_FG : early2 ? EARLY_FG : "#111827";
          ms.getRange(dataRow, col).setValue(rec.timeIn).setHorizontalAlignment("center").setFontSize(9).setBackground(inBg).setFontColor(inFg).setFontWeight(late2||hd2?"bold":"normal").setVerticalAlignment("middle");
          ms.getRange(dataRow, col + 1).setValue(rec.timeOut || "-").setHorizontalAlignment("center").setFontSize(9).setBackground(outBg).setFontColor(outFg).setFontWeight(early2||hd2?"bold":"normal").setVerticalAlignment("middle");
        } else {
          ms.getRange(dataRow, col, 1, 2).merge().setValue("AB").setBackground("#FCA5A5").setFontColor("#7F1D1D").setFontWeight("bold").setFontSize(11).setHorizontalAlignment("center").setVerticalAlignment("middle");
        }
      }
      col += 2;
    }
    ms.getRange(dataRow, col).setValue(presCount).setHorizontalAlignment("center").setFontWeight("bold").setBackground("#DCFCE7").setFontColor("#166534").setVerticalAlignment("middle");
    ms.setRowHeight(dataRow, 30);
  }

  ms.setColumnWidth(1, 130); ms.setColumnWidth(2, 140);
  for (var cw = 3; cw <= 2 + daysInMonth * 2; cw++) ms.setColumnWidth(cw, 65);
  ms.setColumnWidth(2 + daysInMonth * 2 + 1, 48);
  ms.setFrozenRows(3); ms.setFrozenColumns(2);
  Logger.log("✅ Master Sheet done: " + sheetName);
}


// ═══════════════════════════════════════════════════════════════════════════
//  SUMMARY SHEET GENERATOR
// ═══════════════════════════════════════════════════════════════════════════
function generateSummarySheet(month, year) {
  var ss       = SpreadsheetApp.openById(SHEET_ID);
  var empSheet = ss.getSheetByName(DATA_SHEET);
  var attSheet = ss.getSheetByName(ATT_SHEET);
  var sheetName = "Summary - " + getMonthName(month) + " " + year;
  var sumSheet  = ss.getSheetByName(sheetName);
  if (!sumSheet) sumSheet = ss.insertSheet(sheetName);
  sumSheet.setFrozenRows(0); sumSheet.setFrozenColumns(0);
  sumSheet.clearContents(); sumSheet.clearFormats();

  var empData   = empSheet.getDataRange().getValues();
  var employees = [];
  for (var i = 1; i < empData.length; i++) {
    var r = empData[i];
    if (!r[2] || r[2].toString().trim() === "") continue;
    employees.push({ name: r[0]?r[0].toString().trim():"", designation: r[6]?r[6].toString().trim():"", code: r[2].toString().trim() });
  }

  var attData = attSheet ? attSheet.getDataRange().getValues() : [[]];
  var attMap  = {};
  var tz      = Session.getScriptTimeZone();
  for (var j = 1; j < attData.length; j++) {
    var row = attData[j];
    if (!row[0]) continue;
    var ds = "";
    try { ds = row[0].toString().indexOf("-") > -1 ? row[0].toString().trim() : Utilities.formatDate(new Date(row[0]), tz, "dd-MM-yyyy"); } catch(ex) { continue; }
    var pts = ds.split("-");
    if (pts.length < 3 || parseInt(pts[1]) !== month || parseInt(pts[2]) !== year) continue;
    var code = row[2] ? row[2].toString().trim() : "";
    if (!code) continue;
    if (!attMap[code]) attMap[code] = {};
    var rawIn = "", rawOut = "";
    try {
      if (row[5]) rawIn  = row[5] instanceof Date ? Utilities.formatDate(row[5], tz, "hh:mm a") : row[5].toString();
      if (row[6]) rawOut = row[6] instanceof Date ? Utilities.formatDate(row[6], tz, "hh:mm a") : row[6].toString();
    } catch(fe) {}
    attMap[code][ds] = { timeIn: rawIn, timeOut: rawOut, duration: row[7] ? (parseFloat(row[7].toString().replace(/[^0-9.]/g,"")) || 0) : 0 };
  }

  var daysInMonth = new Date(year, month, 0).getDate();
  var today       = new Date();
  var holidays    = getHolidays(month, year);
  var workingDays = [];
  for (var d = 1; d <= daysInMonth; d++) {
    var dt = new Date(year, month - 1, d);
    if (dt.getDay() === 0 || dt > today) continue;
    var dKey = d.toString().padStart(2,"0") + "-" + month.toString().padStart(2,"0") + "-" + year;
    if (holidays[dKey]) continue;
    workingDays.push(dKey);
  }
  var totalWD = workingDays.length;
  var sRow    = 1;


  sumSheet.getRange(sRow, 1, 1, 11).merge()
    .setValue("📊 ATTENDANCE SUMMARY — " + getMonthName(month).toUpperCase() + " " + year)
    .setFontSize(15).setFontWeight("bold").setBackground("#4F46E5").setFontColor("white").setHorizontalAlignment("center");
  sumSheet.setRowHeight(sRow, 42); sRow++;

  sumSheet.getRange(sRow, 1, 1, 11).merge()
    .setValue(
      "Working Days (so far): " + totalWD + "   |   Total Employees: " + employees.length +
      "   |   Holidays: " + Object.keys(holidays).length +
      "   |   Late After: 10:20 AM   |   Early Before: 6:30 PM" +
      "   |   Half Day CI: 11:30 AM – 2:00 PM   |   Half Day CO: Before 5:00 PM" +
      "   |   Generated: " + Utilities.formatDate(today, tz, "dd-MM-yyyy hh:mm a")
    )
    .setFontSize(10).setBackground("#EEF2FF").setFontColor("#6B7280").setHorizontalAlignment("center").setWrap(true);
  sumSheet.setRowHeight(sRow, 30); sRow++;

  sumSheet.getRange(sRow, 1, 1, 11).merge().setBackground("#FFFFFF"); sRow++;
  var headerRow = sRow;
  sumSheet.getRange(headerRow, 1, 1, 11)
    .setValues([["#","Employee Name","Designation","Code","Present","Absent","🟡 Half\nDay","⏰ Late\nCheck-In","🚪 Early\nOut","Total Hrs","Attendance %"]])
    .setFontWeight("bold").setBackground("#1E40AF").setFontColor("white")
    .setHorizontalAlignment("center").setWrap(true);
  sumSheet.setRowHeight(headerRow, 42); sRow++;

  var gP=0, gA=0, gHD=0, gL=0, gE=0, gH=0;
  for (var e = 0; e < employees.length; e++) {
    var emp = employees[e], present=0, absent=0, halfDay=0, late=0, early=0, hrs=0;
    for (var w = 0; w < workingDays.length; w++) {
      var rec = attMap[emp.code] && attMap[emp.code][workingDays[w]] ? attMap[emp.code][workingDays[w]] : null;
      if (!rec || rec.timeIn === "") { absent++; continue; }
      present++;
      if (isHalfDayCI(rec.timeIn) || (rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== "" && isHalfDayCO(rec.timeOut))) halfDay++;
      if (isLateCI(rec.timeIn)) late++;
      if (rec.timeOut && rec.timeOut !== "-" && isEarlyCO(rec.timeOut)) early++;
      var dVal = parseFloat(rec.duration);
      if (!isNaN(dVal)) hrs += dVal;
    }
    gP+=present; gA+=absent; gHD+=halfDay; gL+=late; gE+=early; gH+=hrs;
    var pct    = totalWD > 0 ? ((present / totalWD) * 100).toFixed(1) + "%" : "0%";
    var pctNum = totalWD > 0 ? (present / totalWD) * 100 : 100;
    var bg     = e % 2 === 0 ? "#FFFFFF" : "#F8F9FF";
    sumSheet.getRange(sRow, 1, 1, 11).setValues([[e+1, emp.name, emp.designation, emp.code, present, absent, halfDay, late, early, hrs.toFixed(2), pct]]).setBackground(bg).setHorizontalAlignment("center");
    sumSheet.getRange(sRow, 2).setHorizontalAlignment("left");
    sumSheet.getRange(sRow, 3).setHorizontalAlignment("left");
    sumSheet.setRowHeight(sRow, 28);
    if (absent > 3) sumSheet.getRange(sRow,6).setBackground("#FEE2E2").setFontColor("#991B1B").setFontWeight("bold");
    if (halfDay > 2) sumSheet.getRange(sRow,7).setBackground(HALF_BG).setFontColor(HALF_FG).setFontWeight("bold");
    else if (halfDay > 0) sumSheet.getRange(sRow,7).setBackground("#FFFBEB").setFontColor("#92400E");
    if (late > 3) sumSheet.getRange(sRow,8).setBackground(LATE_BG).setFontColor(LATE_FG).setFontWeight("bold");
    else if (late > 0) sumSheet.getRange(sRow,8).setBackground("#FFF3CD").setFontColor("#856404");
    if (early > 3) sumSheet.getRange(sRow,9).setBackground(EARLY_BG).setFontColor(EARLY_FG).setFontWeight("bold");
    else if (early > 0) sumSheet.getRange(sRow,9).setBackground("#FFF3CD").setFontColor("#856404");
    if (pctNum < 75) sumSheet.getRange(sRow,11).setBackground("#FEE2E2").setFontColor("#991B1B").setFontWeight("bold");
    else if (pctNum >= 95) sumSheet.getRange(sRow,11).setBackground("#DCFCE7").setFontColor("#166534").setFontWeight("bold");
    sRow++;
  }


  var avgPct = employees.length > 0 ? ((gP / (totalWD * employees.length)) * 100).toFixed(1) + "%" : "0%";
  sumSheet.getRange(sRow, 1, 1, 11).setValues([["","TOTAL","","",gP,gA,gHD,gL,gE,gH.toFixed(2),avgPct]])
    .setFontWeight("bold").setBackground("#4F46E5").setFontColor("white").setHorizontalAlignment("center");
  sumSheet.setRowHeight(sRow, 32); sRow += 2;

  var holKeys = Object.keys(holidays);
  if (holKeys.length > 0) {
    sumSheet.getRange(sRow, 1, 1, 11).merge().setValue("🎉 HOLIDAYS THIS MONTH").setFontWeight("bold").setBackground("#3730A3").setFontColor("white").setHorizontalAlignment("center");
    sumSheet.setRowHeight(sRow, 28); sRow++;
    sumSheet.getRange(sRow, 1, 1, 11).setValues([["Date","Holiday Name","","","","","","","","",""]]).setFontWeight("bold").setBackground("#E0E7FF").setFontColor("#3730A3").setHorizontalAlignment("center"); sRow++;
    for (var hh = 0; hh < holKeys.length; hh++) {
      sumSheet.getRange(sRow, 1).setValue(holKeys[hh]).setHorizontalAlignment("center").setFontWeight("bold");
      sumSheet.getRange(sRow, 2, 1, 10).merge().setValue(holidays[holKeys[hh]]).setFontColor("#3730A3").setFontWeight("bold");
      sumSheet.setRowHeight(sRow, 24); sRow++;
    }
    sRow++;
  }

  sumSheet.getRange(sRow, 1, 1, 11).merge().setValue("🗝 LEGEND").setFontWeight("bold").setBackground("#374151").setFontColor("white").setHorizontalAlignment("center");
  sumSheet.setRowHeight(sRow, 26); sRow++;
  var legendRows = [
    ["🟢 Green (Attendance %)", "≥ 95% — Excellent Attendance"],
    ["🔴 Red (Attendance %)",   "< 75% — Needs Improvement"],
    ["🟡 Half Day (CI)",        "Check-in between 11:30 AM – 2:00 PM = Half Day"],
    ["🟡 Half Day (CO)",        "Check-out before 5:00 PM = Half Day"],
    ["🔴 Red (Late Check-In)",  "> 3 Late entries (after 10:20 AM)"],
    ["🔴 Red (Early Checkout)", "> 3 Early departures (before 6:30 PM)"],
    ["🔴 Red (Absent)",         "> 3 Absents — Warning"],
    ["🎉 HOL",                  "Holiday — Not counted in working days"],
    ["☀️ SUN",                  "Sunday — Weekly Off"]
  ];
  for (var ll = 0; ll < legendRows.length; ll++) {
    sumSheet.getRange(sRow, 1).setValue(legendRows[ll][0]).setFontWeight("bold");
    sumSheet.getRange(sRow, 2, 1, 10).merge().setValue(legendRows[ll][1]);
    sumSheet.setRowHeight(sRow, 22); sRow++;
  }

  sumSheet.setColumnWidth(1,40); sumSheet.setColumnWidth(2,145); sumSheet.setColumnWidth(3,155);
  sumSheet.setColumnWidth(4,90); sumSheet.setColumnWidth(5,65); sumSheet.setColumnWidth(6,65);
  sumSheet.setColumnWidth(7,72); sumSheet.setColumnWidth(8,82); sumSheet.setColumnWidth(9,82);
  sumSheet.setColumnWidth(10,80); sumSheet.setColumnWidth(11,95);
  sumSheet.setFrozenRows(headerRow);
  Logger.log("✅ Summary Sheet done: " + sheetName);
}


// ═══════════════════════════════════════════════════════════════════════════
//  HOLIDAYS HELPER
// ═══════════════════════════════════════════════════════════════════════════
function getHolidays(month, year) {
  var ss     = SpreadsheetApp.openById(SHEET_ID);
  var hSheet = ss.getSheetByName(HOL_SHEET);
  if (!hSheet) return {};
  var data     = hSheet.getDataRange().getValues();
  var holidays = {};
  var tz       = Session.getScriptTimeZone();
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (!row[0]) continue;
    try {
      var ds  = row[0] instanceof Date ? Utilities.formatDate(row[0], tz, "dd-MM-yyyy") : row[0].toString().trim();
      var pts = ds.split("-");
      if (pts.length < 3) continue;
      if (parseInt(pts[1]) !== month || parseInt(pts[2]) !== year) continue;
      holidays[ds] = row[1] ? row[1].toString().trim() : "Holiday";
    } catch(ex) { continue; }
  }
  return holidays;
}

// ═══════════════════════════════════════════════════════════════════════════
//  DASHBOARD DATA API
// ═══════════════════════════════════════════════════════════════════════════
function getDashboardData(month, year) {
  try {
    var ss       = SpreadsheetApp.openById(SHEET_ID);
    var empSheet = ss.getSheetByName(DATA_SHEET);
    var attSheet = ss.getSheetByName(ATT_SHEET);
    var tz       = Session.getScriptTimeZone();
    var today    = new Date();

    var empData   = empSheet.getDataRange().getValues();
    var employees = [];
    for (var i = 1; i < empData.length; i++) {
      var r = empData[i];
      if (!r[2] || r[2].toString().trim() === "") continue;
      employees.push({ name: r[0]?r[0].toString().trim():"", designation: r[6]?r[6].toString().trim():"", dept: r[5]?r[5].toString().trim():"General", code: r[2].toString().trim() });
    }

    var attData = attSheet ? attSheet.getDataRange().getValues() : [[]];
    var attMap  = {};
    for (var j = 1; j < attData.length; j++) {
      var row = attData[j];
      if (!row[0]) continue;
      var ds = "";
      try { ds = row[0].toString().indexOf("-") > -1 ? row[0].toString().trim() : Utilities.formatDate(new Date(row[0]), tz, "dd-MM-yyyy"); } catch(ex) { continue; }
      var pts = ds.split("-");
      if (pts.length < 3) continue;
      var code = row[2] ? row[2].toString().trim() : "";
      if (!code) continue;
      if (!attMap[code]) attMap[code] = {};
      var rawIn = "", rawOut = "";
      try {
        if (row[5]) rawIn  = row[5] instanceof Date ? Utilities.formatDate(row[5], tz, "hh:mm a") : formatTimeShort(row[5].toString());
        if (row[6]) rawOut = row[6] instanceof Date ? Utilities.formatDate(row[6], tz, "hh:mm a") : formatTimeShort(row[6].toString());
      } catch(fe) {}
      attMap[code][ds] = { timeIn: rawIn, timeOut: rawOut, duration: row[7] ? (parseFloat(row[7].toString().replace(/[^0-9.]/g,"")) || 0) : 0 };
    }


    var holidays    = getHolidays(month, year);
    var daysInMonth = new Date(year, month, 0).getDate();
    var workingDays = [];
    for (var d = 1; d <= daysInMonth; d++) {
      var dt = new Date(year, month - 1, d);
      if (dt.getDay() === 0 || dt > today) continue;
      var dKey = d.toString().padStart(2,"0") + "-" + month.toString().padStart(2,"0") + "-" + year;
      if (holidays[dKey]) continue;
      workingDays.push(dKey);
    }

    var todayStr = Utilities.formatDate(today, tz, "dd-MM-yyyy");
    var todayPresent=0, todayAbsent=0, todayLate=0, todayEarly=0, todayHalfDay=0;
    var todayStatusList = [];

    employees.forEach(function(emp) {
      var rec = attMap[emp.code] && attMap[emp.code][todayStr] ? attMap[emp.code][todayStr] : null;
      var status = "absent";
      if (rec && rec.timeIn) {
        todayPresent++;
        var lateFlag  = isLateCI(rec.timeIn);
        var earlyFlag = rec.timeOut && rec.timeOut !== "-" && isEarlyCO(rec.timeOut);
        var hdFlag    = isHalfDayCI(rec.timeIn) || (rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== "" && isHalfDayCO(rec.timeOut));
        if (hdFlag) todayHalfDay++;
        if (lateFlag) { todayLate++; status = "late"; }
        else if (rec.timeOut && rec.timeOut !== "-") { status = earlyFlag ? "early" : "out"; }
        else { status = "in"; }
        if (earlyFlag) todayEarly++;
      } else { todayAbsent++; }
      todayStatusList.push({ name: emp.name, code: emp.code, dept: emp.dept, status: status, timeIn: rec?rec.timeIn:"", timeOut: rec?rec.timeOut:"" });
    });

    var empSummary = [];
    var deptMap    = {};
    employees.forEach(function(emp) {
      var present=0, absent=0, late=0, earlyOut=0, halfDay=0, hrs=0;
      workingDays.forEach(function(wd) {
        var rec = attMap[emp.code] && attMap[emp.code][wd] ? attMap[emp.code][wd] : null;
        if (!rec || !rec.timeIn) { absent++; return; }
        present++;
        if (isLateCI(rec.timeIn)) late++;
        if (rec.timeOut && rec.timeOut !== "-" && isEarlyCO(rec.timeOut)) earlyOut++;
        if (isHalfDayCI(rec.timeIn) || (rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== "" && isHalfDayCO(rec.timeOut))) halfDay++;
        var dv = parseFloat(rec.duration);
        if (!isNaN(dv)) hrs += dv;
      });
      var pct = workingDays.length > 0 ? Math.round((present / workingDays.length) * 100) : 0;
      empSummary.push({ name: emp.name, code: emp.code, dept: emp.dept, designation: emp.designation, present: present, absent: absent, late: late, earlyOut: earlyOut, halfDay: halfDay, hrs: Math.round(hrs * 10) / 10, pct: pct });
      var dept = emp.dept || "General";
      if (!deptMap[dept]) deptMap[dept] = { present: 0, total: 0 };
      deptMap[dept].present += present;
      deptMap[dept].total   += workingDays.length;
    });


    var deptStats = Object.keys(deptMap).map(function(k) {
      return { name: k, pct: deptMap[k].total > 0 ? Math.round(deptMap[k].present / deptMap[k].total * 100) : 0 };
    }).sort(function(a, b) { return b.pct - a.pct; });

    var trend = [];
    for (var td = 6; td >= 0; td--) {
      var tDate = new Date(); tDate.setDate(tDate.getDate() - td);
      if (tDate.getDay() === 0) continue;
      var tStr = Utilities.formatDate(tDate, tz, "dd-MM-yyyy");
      var tKey = Utilities.formatDate(tDate, tz, "EEE");
      if (holidays[tStr]) continue;
      var tP=0, tA=0, tL=0, tHD=0;
      employees.forEach(function(emp) {
        var rec = attMap[emp.code] && attMap[emp.code][tStr] ? attMap[emp.code][tStr] : null;
        if (rec && rec.timeIn) {
          tP++;
          if (isLateCI(rec.timeIn)) tL++;
          if (isHalfDayCI(rec.timeIn) || (rec.timeOut && rec.timeOut !== "-" && rec.timeOut !== "" && isHalfDayCO(rec.timeOut))) tHD++;
        } else tA++;
      });
      trend.push({ day: tKey, date: tStr, present: tP, absent: tA, late: tL, halfDay: tHD });
    }

    var totalPresent = empSummary.reduce(function(s,e){ return s + e.present; }, 0);
    var totalWDall   = workingDays.length * employees.length;
    var avgPct       = totalWDall > 0 ? Math.round(totalPresent / totalWDall * 100) : 0;

    return {
      success: true, month: month, year: year, monthName: getMonthName(month),
      workingDays: workingDays.length, totalEmployees: employees.length,
      holidays: Object.keys(holidays).map(function(k){ return { date: k, name: holidays[k] }; }),
      todayPresent: todayPresent, todayAbsent: todayAbsent, todayLate: todayLate,
      todayEarly: todayEarly, todayHalfDay: todayHalfDay,
      avgPct: avgPct, todayStatus: todayStatusList, empSummary: empSummary,
      deptStats: deptStats, trend: trend,
      generatedAt: Utilities.formatDate(today, tz, "dd-MM-yyyy hh:mm a")
    };
  } catch(err) { return { success: false, error: err.message }; }
}

function getTodayStatusData() {
  try {
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var attSheet = ss.getSheetByName(ATT_SHEET);
    var tz = Session.getScriptTimeZone();
    var today = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy");
    var data = attSheet ? attSheet.getDataRange().getValues() : [[]];
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      if (!r[0]) continue;
      var ds = r[0].toString().indexOf("-") > -1 ? r[0].toString().trim() : Utilities.formatDate(new Date(r[0]), tz, "dd-MM-yyyy");
      if (ds !== today) continue;
      rows.push({ name: r[1]?r[1].toString():"", code: r[2]?r[2].toString():"", timeIn: r[5]?r[5].toString():"", timeOut: r[6]?r[6].toString():"", duration: r[7]?r[7].toString():"" });
    }
    return { success: true, today: today, rows: rows };
  } catch(err) { return { success: false, error: err.message }; }
}


// ═══════════════════════════════════════════════════════════════════════════
//  QR ATTENDANCE FUNCTIONS
// ═══════════════════════════════════════════════════════════════════════════
function getEmployeeByLastTwoDigits(code2) {
  try {
    if (code2 === null || code2 === undefined || code2.toString().trim() === "") return null;
    var ss    = SpreadsheetApp.openById(SHEET_ID);
    var sheet = ss.getSheetByName(DATA_SHEET);
    if (!sheet) return null;
    var data   = sheet.getDataRange().getValues();
    var padded = code2.toString().trim().padStart(2, "0");
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      if (!row || row.length < 3 || row[2] === null || row[2] === undefined || row[2].toString().trim() === "") continue;
      var empCode = row[2].toString().trim();
      if (empCode.slice(-2) === padded) {
        return { name: row[0]?row[0].toString():"", code: empCode, uc: row[3]?row[3].toString():"", email: row[4]&&row[4].toString().trim()!==""?row[4].toString():"" };
      }
    }
    return null;
  } catch(err) { return null; }
}

function getAttSheet() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(ATT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ATT_SHEET);
    sh.appendRow(["Date","Employee Name","Employee Code","Unique Code","Email","Time In","Time Out","Duration (hrs)","Location","Device ID"]);
    sh.getRange(1,1,1,10).setFontWeight("bold").setBackground("#4F46E5").setFontColor("white");
  } else {
    var headers = sh.getRange(1,1,1,10).getValues()[0];
    if (!headers[9] || headers[9].toString().trim() === "") {
      sh.getRange(1,10).setValue("Device ID").setFontWeight("bold").setBackground("#4F46E5").setFontColor("white");
    }
  }
  return sh;
}

function getTodayRow(sheet, empCode) {
  var tz    = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy");
  var data  = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    try {
      var rowDate = data[i][0].toString().indexOf("-") > -1 ? data[i][0].toString().trim() : Utilities.formatDate(new Date(data[i][0]), tz, "dd-MM-yyyy");
      var rowCode = data[i][2].toString().trim();
      if (rowDate === today && rowCode === empCode.trim()) return { rowIndex: i + 1, rowData: data[i] };
    } catch(ex) { continue; }
  }
  return null;
}


function getDeviceActiveEmployee(deviceId) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName(ATT_SHEET);
  if (!sh) return null;
  var tz = Session.getScriptTimeZone();
  var today = Utilities.formatDate(new Date(), tz, "dd-MM-yyyy");
  var data = sh.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    try {
      var rowDate  = data[i][0].toString().indexOf("-") > -1 ? data[i][0].toString().trim() : Utilities.formatDate(new Date(data[i][0]), tz, "dd-MM-yyyy");
      var rowDevId = data[i][9] ? data[i][9].toString().trim() : "";
      var rowTO    = data[i][6] ? data[i][6].toString().trim() : "";
      if (rowDate === today && rowDevId === deviceId && rowTO === "") return { name: data[i][1].toString(), code: data[i][2].toString() };
    } catch(ex) { continue; }
  }
  return null;
}

function lookupEmployee(code2, deviceId) {
  try {
    var activeEmp = getDeviceActiveEmployee(deviceId);
    if (activeEmp && activeEmp.code.slice(-2) !== code2.toString().padStart(2,"0")) {
      return { success: false, deviceLocked: true, lockedName: activeEmp.name, lockedCode: activeEmp.code,
               msg: "Is device par <b>" + activeEmp.name + "</b> (" + activeEmp.code + ") pehle se checked-in hai. Pehle unka Check-Out karein." };
    }
    var emp = getEmployeeByLastTwoDigits(code2);
    if (!emp) return { success: false, msg: "Code nahi mila. Sahi last 2 digits dalein." };
    var attSheet = getAttSheet();
    var todayRow = getTodayRow(attSheet, emp.code);
    var checkedIn = !!todayRow, checkedOut = false, timeIn = "", timeOut = "";
    if (todayRow) {
      timeIn    = todayRow.rowData[5] ? todayRow.rowData[5].toString() : "";
      timeOut   = todayRow.rowData[6] ? todayRow.rowData[6].toString() : "";
      checkedOut = timeOut.trim() !== "";
    }
    return { success:true, name:emp.name, code:emp.code, uc:emp.uc, email:emp.email, checkedIn:checkedIn, checkedOut:checkedOut, timeIn:timeIn, timeOut:timeOut };
  } catch(err) { return { success:false, msg:err.message }; }
}


function recordAttendance(empCode, lat, lng, deviceId) {
  try {
    var activeEmp = getDeviceActiveEmployee(deviceId);
    if (activeEmp && activeEmp.code !== empCode) return { success: false, msg: "Is device par " + activeEmp.name + " pehle se checked-in hai." };
    var last2 = empCode.slice(-2);
    var emp   = getEmployeeByLastTwoDigits(last2);
    if (!emp) return { success:false, msg:"Employee not found." };
    var attSheet = getAttSheet();
    var todayRow = getTodayRow(attSheet, emp.code);
    var now      = new Date();
    var tz       = Session.getScriptTimeZone();
    var nowStr   = Utilities.formatDate(now, tz, "hh:mm:ss a");
    var dateStr  = Utilities.formatDate(now, tz, "dd-MM-yyyy");
    var locStr   = "Lat:" + lat + " Lng:" + lng;
    var nowHour  = parseInt(Utilities.formatDate(now, tz, "H"));
    var nowMin   = parseInt(Utilities.formatDate(now, tz, "m"));
    var totalNowMins = nowHour * 60 + nowMin;

    if (!todayRow) {
      // CHECK-IN
      var isLate = false, lateBy = "", isHalfDay = false;
      if (totalNowMins > (LATE_CHECKIN_HOUR * 60 + LATE_CHECKIN_MIN)) {
        isLate = true;
        var diffMins = totalNowMins - (LATE_CHECKIN_HOUR * 60 + LATE_CHECKIN_MIN);
        var lh = Math.floor(diffMins / 60), lm = diffMins % 60;
        lateBy = (lh > 0 ? lh + " ghante " : "") + lm + " minute";
      }
      var hdCIstart = HALF_DAY_CI_START_HOUR * 60 + HALF_DAY_CI_START_MIN;
      var hdCIend   = HALF_DAY_CI_END_HOUR   * 60 + HALF_DAY_CI_END_MIN;
      if (totalNowMins >= hdCIstart && totalNowMins <= hdCIend) isHalfDay = true;
      attSheet.appendRow([dateStr, emp.name, emp.code, emp.uc, emp.email, nowStr, "", "", locStr, deviceId]);
      return { success:true, action:"in", time:nowStr, date:dateStr, isLate:isLate, lateBy:lateBy, isHalfDay:isHalfDay };
    }

    var timeOut = todayRow.rowData[6] ? todayRow.rowData[6].toString().trim() : "";
    if (timeOut === "") {
      // CHECK-OUT
      var isEarly = false, earlyBy = "", remainHrs = "", isHalfDayOut = false;
      if (totalNowMins < (EARLY_CHECKOUT_HOUR * 60 + EARLY_CHECKOUT_MIN)) {
        isEarly = true;
        var eDiff = (EARLY_CHECKOUT_HOUR * 60 + EARLY_CHECKOUT_MIN) - totalNowMins;
        var eh = Math.floor(eDiff / 60), em = eDiff % 60;
        earlyBy = (eh > 0 ? eh + " ghante " : "") + em + " minute";
        remainHrs = (eDiff / 60).toFixed(1);
      }
      var hdCOthreshold = HALF_DAY_CO_HOUR * 60 + HALF_DAY_CO_MIN;
      if (totalNowMins < hdCOthreshold) isHalfDayOut = true;
      var inStr = todayRow.rowData[5].toString();
      var diffHrs = "N/A";
      try {
        var toMins = function(s) {
          var pm = s.toUpperCase().indexOf("PM") >= 0;
          var p  = s.replace(/(AM|PM)/gi,"").trim().split(":");
          var h  = parseInt(p[0]), m = parseInt(p[1]);
          if (pm && h !== 12) h += 12;
          if (!pm && h === 12) h = 0;
          return h * 60 + m;
        };
        var diff = toMins(nowStr) - toMins(inStr);
        if (diff < 0) diff += 1440;
        diffHrs = (diff / 60).toFixed(2);
      } catch(ex) {}
      attSheet.getRange(todayRow.rowIndex, 7).setValue(nowStr);
      attSheet.getRange(todayRow.rowIndex, 8).setValue(diffHrs);
      attSheet.getRange(todayRow.rowIndex, 9).setValue(locStr);
      attSheet.getRange(todayRow.rowIndex, 10).setValue(deviceId);
      return { success:true, action:"out", time:nowStr, duration:diffHrs, timeIn:inStr, date:dateStr, isEarly:isEarly, earlyBy:earlyBy, remainHrs:remainHrs, isHalfDay:isHalfDayOut };
    } else {
      return { success:false, msg:"Aaj ki attendance already complete hai." };
    }
  } catch(err) { return { success:false, msg:err.message }; }
}


// ═══════════════════════════════════════════════════════════════════════════
//  AUTO REFRESH
// ═══════════════════════════════════════════════════════════════════════════
function setupAutoRefresh() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "autoRefreshCurrentMonth") ScriptApp.deleteTrigger(triggers[i]);
  }
  ScriptApp.newTrigger("autoRefreshCurrentMonth").timeBased().everyHours(1).create();
  SpreadsheetApp.getUi().alert("✅ Auto-Refresh ON!\n\nAb teeno sheets har 1 ghante mein automatically update hongi.");
}

function removeAutoRefresh() {
  var triggers = ScriptApp.getProjectTriggers(), count = 0;
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "autoRefreshCurrentMonth") { ScriptApp.deleteTrigger(triggers[i]); count++; }
  }
  SpreadsheetApp.getUi().alert("🛑 Auto-Refresh band. (" + count + " trigger removed)");
}

function autoRefreshCurrentMonth() {
  var now = new Date();
  var m = now.getMonth() + 1, y = now.getFullYear();
  generateMonthlySheet(m, y);
  generateSummarySheet(m, y);
  generateEnhancedSummarySheet(m, y);
  Logger.log("✅ Auto-refreshed all sheets: " + now.toString());
}

// ═══════════════════════════════════════════════════════════════════════════
//  SHARED HELPERS
// ═══════════════════════════════════════════════════════════════════════════
function formatTimeShort(timeStr) {
  if (!timeStr || timeStr.trim() === "") return "";
  try {
    var s = timeStr.toString().trim();
    if (/AM|PM/i.test(s)) {
      var t   = parseTimeStr(s);
      var h12 = t.h % 12 || 12;
      return h12 + ":" + t.m.toString().padStart(2, "0") + " " + (t.h >= 12 ? "PM" : "AM");
    }
    var parts = s.split(":");
    if (parts.length >= 2) {
      var h = parseInt(parts[0]), m = parseInt(parts[1]);
      if (!isNaN(h) && !isNaN(m) && h >= 0 && h <= 23) {
        return (h % 12 || 12) + ":" + m.toString().padStart(2, "0") + " " + (h >= 12 ? "PM" : "AM");
      }
    }
    return timeStr;
  } catch(ex) { return timeStr; }
}

function isLateCI(timeStr) {
  if (!timeStr || timeStr.trim() === "") return false;
  try {
    var t = parseTimeStr(timeStr), totalMins = t.h * 60 + t.m;
    if (totalMins < 360 || totalMins > 840) return false;
    return totalMins > (LATE_CHECKIN_HOUR * 60 + LATE_CHECKIN_MIN);
  } catch(ex) { return false; }
}

function isEarlyCO(timeStr) {
  if (!timeStr || timeStr.trim() === "" || timeStr === "-") return false;
  try {
    var t = parseTimeStr(timeStr), totalMins = t.h * 60 + t.m;
    if (totalMins < 720) return false;
    return totalMins < (EARLY_CHECKOUT_HOUR * 60 + EARLY_CHECKOUT_MIN);
  } catch(ex) { return false; }
}

function parseTimeStr(s) {
  s = s.toString().trim();
  var pm = s.toUpperCase().indexOf("PM") >= 0, am = s.toUpperCase().indexOf("AM") >= 0;
  var clean = s.replace(/(AM|PM)/gi, "").trim().split(":");
  var h = parseInt(clean[0]) || 0, m = parseInt(clean[1]) || 0;
  if (pm && h !== 12) h += 12;
  if (am && h === 12) h = 0;
  return { h: h, m: m };
}

function getMonthName(m) {
  return ["","January","February","March","April","May","June","July","August","September","October","November","December"][m] || m;
}
