// File: API.gs (Phiên bản đã tối ưu)

/**
 * Trả về thông tin người dùng hiện tại (email và vai trò).
 * @param {string} email - Email của người dùng được truyền từ WebApp.gs.
 */
function apiWhoAmI(email) {
  const role = getUserRole(email); // Hàm này nằm trong Code.gs
  return { email, role };
}

/**
 * Lấy danh sách các công việc mà người dùng có quyền xem.
 * @param {string} email - Email của người dùng được truyền từ WebApp.gs.
 */
function apiGetVisibleTasks(email) {
  let tasks = readTasksVisible(email); // Lấy danh sách công việc
  tasks = sanitizeDataForClient_(tasks);
  return tasks;
}

/**
 * LẤY DỮ LIỆU BAN ĐẦU
 * Đọc và trả về danh sách các dự án và thành viên trong nhóm.
 */
function apiGetInitialData() {
  try {
    // [SỬA LỖI] Dùng lại rowsToObjectsSimple_ cho các sheet đơn giản
    const projectRows = getAll_(CONSTANTS.SHEET.PROJECTS);
    let projects = rowsToObjectsSimple_(projectRows); // SỬA LẠI Ở ĐÂY
    projects = sanitizeDataForClient_(projects);

    const teamRows = getAll_(CONSTANTS.SHEET.TEAM);
    let team = rowsToObjectsSimple_(teamRows); // SỬA LẠI Ở ĐÂY
    team = sanitizeDataForClient_(team);
    // [KẾT THÚC SỬA LỖI]

    // ... phần còn lại của hàm giữ nguyên ...
    const taskTypesStr = getConfig_("TaskTypes", "");
    const prioritiesStr = getConfig_("Priorities", "");
    const statusesStr = getConfig_("Status", "");

    const taskTypes = taskTypesStr.split(",").map((s) => s.trim());
    const priorities = prioritiesStr.split(",").map((s) => s.trim());
    const statuses = statusesStr.split(",").map((s) => s.trim());

    return {
      projects: projects,
      team: team,
      taskTypes: taskTypes,
      priorities: priorities,
      statuses: statuses,
    };
  } catch (e) {
    Logger.log("ĐÃ XẢY RA LỖI TRONG apiGetInitialData: " + e.message);
    return {
      projects: [],
      team: [],
      taskTypes: [],
      priorities: [],
      statuses: [],
    };
  }
}

/**
 * Lấy danh sách công việc của người dùng hiện tại (Người thực hiện).
 * @param {string} email - Email của người dùng được truyền từ WebApp.gs.
 */
function apiGetMyTasks(email) {
  let tasks = readTasksVisible(email); // lấy toàn bộ task mà user được phép xem
  tasks = sanitizeDataForClient_(tasks);

  // Chuẩn hóa email so sánh
  const myEmail = sanitizeEmail_(email);

  // Lọc: chỉ lấy công việc do chính người đó thực hiện
  const myTasks = tasks.filter((task) => {
    return sanitizeEmail_(task["Người thực hiện"]) === myEmail;
  });

  return myTasks;
}
// hàm lấy URL
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}
