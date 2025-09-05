/**
 * ============================
 * Utils.gs - Helper functions
 * ============================
 */

/**
 * Lấy sheet theo tên
 */
function getSheetByName_(shName) {
  return SpreadsheetApp.getActive().getSheetByName(shName);
}

/**
 * Sinh TaskId duy nhất
 */
function generateTaskId_() {
  return "TASK-" + new Date().getTime();
}

/**
 * Sanitize email (chuyển thành lowercase, bỏ khoảng trắng)
 */
function sanitizeEmail_(email) {
  if (!email) return "";
  return String(email).trim().toLowerCase();
}

/**
 * Validate email theo regex chuẩn
 */
function isValidEmail_(email) {
  if (!email) return false;
  const re = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return re.test(String(email).toLowerCase());
}
