/**
 * Telesco Tech — Partner Task Sheet Auto-Sync Script (Code.gs)
 * ضع هذا الكود داخل Extensions > Apps Script في كل شيت من الشيتات الـ 5:
 * 1) يرحّل تلقائياً أي مهمة جديدة يكتبها التيم ليدر في تبويب «مهام_التيم_ليدر» إلى تبويب «المهام_اليومية».
 * 2) يضع علامة «تم الترحيل» لمنع التكرار (Idempotent).
 * 3) يحدّث تاريخ «آخر تحديث» في العمود N تلقائياً عند أي تعديل.
 */

const TAB_DAILY = "المهام_اليومية";
const TAB_LEADER = "مهام_التيم_ليدر";

function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const row = e.range.getRow();
  if (row <= 1) return;

  // 1. Auto-update Timestamp (Col N = 14) on Daily Tasks edits
  if (sheetName === TAB_DAILY && e.range.getColumn() !== 14) {
    const today = Utilities.formatDate(new Date(), "Africa/Cairo", "yyyy-MM-dd");
    sheet.getRange(row, 14).setValue(today);
    return;
  }

  // 2. Auto-mirror new Team Leader assignments to Daily Tasks
  if (sheetName === TAB_LEADER) {
    const values = sheet.getRange(row, 1, 1, 9).getValues()[0];
    const [assignId, assignDate, taskType, product, details, timing, deadline, priority, migrated] = values;

    if (!details || !deadline) return;
    if (String(migrated).indexOf("تم الترحيل") !== -1) return;

    const ss = sheet.getParent();
    const dailySheet = ss.getSheetByName(TAB_DAILY);
    if (!dailySheet) return;

    const nextRow = dailySheet.getLastRow() + 1;
    const today = Utilities.formatDate(new Date(), "Africa/Cairo", "yyyy-MM-dd");
    const taskId = "TL-" + String(nextRow - 1).padStart(3, "0");
    const fullDetails = timing ? `${details} (توقيت التنفيذ: ${timing})` : details;
    const notePriority = priority === "عاجل" ? "هام" : "عادي";

    dailySheet.getRange(nextRow, 1, 1, 14).setValues([[
      taskId,
      assignDate || today,
      "تيم ليدر",
      product || "Telesco Tech عام",
      fullDetails,
      "قيد الانتظار",
      today,
      deadline,
      "",
      `تكليف من التيم ليدر (${taskType || "عام"})`,
      notePriority,
      "لا يوجد",
      "",
      today
    ]]);

    sheet.getRange(row, 9).setValue("تم الترحيل");
  }
}
