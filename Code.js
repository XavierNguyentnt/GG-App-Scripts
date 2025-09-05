// File: Code.gs
// File: Code.gs
const CONSTANTS = {
  SHEET: {
    TASKS: "Tasks",
    PROJECTS: "Projects",
    TEAM: "Team",
    CONFIG: "Config",
    REPORTS: "Reports",
  },
  STATUS: {
    TODO: "Cần làm",
    DOING: "Đang làm",
    DONE: "Hoàn thành",
    OVERDUE: "Quá hạn",
    CANCEL: "Đã huỷ",
  },
  HEADER_MAP: {
    TaskID: "Mã Nhiệm vụ",
    ProjectID: "Mã Hợp phần",
    Component: "Hợp phần",
    Stage: "Giai đoạn",
    TaskTitle: "Tiêu đề công việc",
    TaskType: "Phân loại công việc",
    Description: "Mô tả chi tiết",
    AssigneeEmail: "Người thực hiện",
    ReporterEmail: "Người giao việc",
    Priority: "Mức ưu tiên",
    Status: "Trạng thái",
    StartDate: "Ngày bắt đầu",
    DueDate: "Hạn chót",
    CompleteDate: "Ngày hoàn thành công việc",
    Vote: "Đánh giá",
    PercentDone: "% Hoàn thành",
    CreatedAt: "Ngày tạo",
    UpdatedAt: "Ngày cập nhật",
    CalendarEventId: "CalendarEventId",
  },
};

// =================================================================
// SECTION: UI Functions (Triggers & Sidebar)
// =================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("QUẢN LÝ DỰ ÁN")
    .addItem("🚀 Mở Bảng điều khiển", "showSidebar")
    .addSeparator()
    .addItem("📊 Xây dựng Báo cáo", "buildReports")
    .addItem("✉️ Gửi Nhắc nhở Hôm nay", "dailyReminders")
    .addToUi();

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const userEmail = Session.getEffectiveUser().getEmail();
  const ownerEmail = ss.getOwner().getEmail();
  const editors = ss.getEditors().map((editor) => editor.getEmail());

  if (userEmail === ownerEmail || editors.includes(userEmail)) {
    hideConfigSheets_();
    protectDataSheets_();
  }
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile("Sidebar")
    .setTitle("Quản lý công việc")
    .setWidth(700);
  SpreadsheetApp.getUi().showSidebar(html);
}

// =================================================================
// SECTION: Core Business Logic (Task & ACL)
// =================================================================
function upsertTask(task, actorEmail) {
  const sh = getSheetByName_(CONSTANTS.SHEET.TASKS);
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const isNew = !task.TaskID;

  let oldTask = null;
  let foundRow = -1;
  if (!isNew) {
    const iTaskId = head.indexOf(CONSTANTS.HEADER_MAP.TaskID);
    if (iTaskId === -1) throw new Error("Không tìm thấy cột 'Mã Nhiệm vụ'.");
    const taskIds = sh
      .getRange(2, iTaskId + 1, sh.getLastRow() > 1 ? sh.getLastRow() - 1 : 1)
      .getValues();
    for (let r = 0; r < taskIds.length; r++) {
      if (String(taskIds[r][0]).trim() === String(task.TaskID).trim()) {
        foundRow = r + 2;
        const oldRowData = sh.getRange(foundRow, 1, 1, head.length).getValues();
        oldTask = rowsToObjects_([head, oldRowData[0]])[0];
        console.log(
          "3. Đã tìm thấy task cũ tại dòng " +
            foundRow +
            ". Dữ liệu cũ: " +
            JSON.stringify(oldTask, null, 2)
        );
        break;
      }
    }
  }

  if (!canEditTask_(actorEmail, isNew ? task : oldTask)) {
    throw new Error("Bạn không có quyền thực hiện hành động này.");
  }

  if (isNew) {
    task.TaskID = generateTaskId_(); // 🔄 đã refactor
    task.CreatedAt = nowStr_();
    if (!task.Status) task.Status = CONSTANTS.STATUS.TODO;
  }
  task.UpdatedAt = nowStr_();

  const oldStatus = oldTask ? oldTask.Status : null;

  let completeDateValue = oldTask ? oldTask.CompleteDate : "";
  if (
    task.Status === CONSTANTS.STATUS.DONE &&
    oldStatus !== CONSTANTS.STATUS.DONE
  ) {
    completeDateValue = nowStr_();
  } else if (
    oldStatus === CONSTANTS.STATUS.DONE &&
    task.Status !== CONSTANTS.STATUS.DONE
  ) {
    completeDateValue = "";
  } else if (task.Status === CONSTANTS.STATUS.CANCEL) {
    completeDateValue = "";
  }
  task.CompleteDate = completeDateValue;

  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const dueDate = task.DueDate ? new Date(task.DueDate) : null;
  if (dueDate) dueDate.setHours(0, 0, 0, 0);

  switch (task.Status) {
    case CONSTANTS.STATUS.DONE:
      if (task.CompleteDate && dueDate) {
        const completeDate = new Date(task.CompleteDate);
        completeDate.setHours(0, 0, 0, 0);
        if (completeDate.getTime() < dueDate.getTime())
          task.Vote = "Hoàn thành trước hạn";
        else if (completeDate.getTime() > dueDate.getTime())
          task.Vote = "Hoàn thành chậm tiến độ";
        else task.Vote = "Hoàn thành đúng hạn";
      } else {
        task.Vote = "Hoàn thành";
      }
      break;
    case CONSTANTS.STATUS.TODO:
    case CONSTANTS.STATUS.DOING:
      task.Vote =
        dueDate && today > dueDate ? "Chậm tiến độ" : "Chưa hoàn thành";
      break;
    default:
      task.Vote = "";
      break;
  }

  task.PercentDone = task.Status === CONSTANTS.STATUS.DONE ? "100" : "0";

  if (task.ProjectID) {
    const projects = rowsToObjectsSimple_(getAll_(CONSTANTS.SHEET.PROJECTS)); // SỬA LẠI Ở ĐÂY
    const project = projects.find((p) => p.ProjectID === task.ProjectID);
    task.Component = project ? project.ComponentName : "(Không tìm thấy)"; // SỬA LẠI KEY THÀNH "ComponentName"
  }

  const reverseHeaderMap = Object.fromEntries(
    Object.entries(CONSTANTS.HEADER_MAP).map(([k, v]) => [v, k])
  );
  const toWrite = head.map((h) => task[reverseHeaderMap[h]] ?? "");
  console.log(
    "5. Mảng dữ liệu sẽ được ghi vào Sheet: " + JSON.stringify(toWrite)
  );

  if (foundRow === -1) {
    console.log("6. HÀNH ĐỘNG: Không tìm thấy dòng, thực hiện sh.appendRow()");
    sh.appendRow(toWrite);
    notifyOnNewTask_(task);
  } else {
    console.log(
      "6. HÀNH ĐỘNG: Tìm thấy dòng " +
        foundRow +
        ", thực hiện sh.getRange().setValues()"
    );
    sh.getRange(foundRow, 1, 1, head.length).setValues([toWrite]);
  }

  // Đồng bộ với Google Calendar
  const calId = getConfig_("CALENDAR_ID", "");
  if (calId && task.StartDate && task.DueDate) {
    const eventId = syncCalendar_(task, calId);
    if (eventId && !task.CalendarEventId) {
      // Lưu lại ID của event vào sheet nếu là event mới
      task.CalendarEventId = eventId;
      const iEventId = head.indexOf("CalendarEventId");
      if (iEventId > -1) {
        const rowToUpdate = foundRow === -1 ? sh.getLastRow() : foundRow;
        sh.getRange(rowToUpdate, iEventId + 1).setValue(eventId);
      }
    }
  }
  return task;
}

/**
 * Xóa một công việc.
 */
function deleteTask(taskId, actorEmail) {
  const sh = getSheetByName_(CONSTANTS.SHEET.TASKS);
  const rows = sh.getDataRange().getValues();
  const head = rows[0];

  // SỬA LỖI 1: Sử dụng CONSTANTS.HEADER_MAP để lấy đúng tên cột "Mã Nhiệm vụ"
  const iTaskId = head.indexOf(CONSTANTS.HEADER_MAP.TaskID);

  if (iTaskId === -1)
    throw new Error(
      "Cột '" +
        CONSTANTS.HEADER_MAP.TaskID +
        "' không tồn tại trong sheet Tasks."
    );

  for (let r = 1; r < rows.length; r++) {
    // Thêm .trim() để tìm kiếm chính xác hơn
    if (String(rows[r][iTaskId]).trim() === String(taskId).trim()) {
      // SỬA LỖI 2: Chuyển đổi dòng tìm thấy thành đối tượng 'task' đúng chuẩn (với key tiếng Anh)
      // để hàm canEditTask_ hoạt động chính xác.
      const taskObject = rowsToObjects_([head, rows[r]])[0];

      if (!canEditTask_(actorEmail, taskObject)) {
        throw new Error("Bạn không có quyền xóa công việc này.");
      }

      sh.deleteRow(r + 1);
      return { success: true, message: "Đã xóa thành công TaskID: " + taskId };
    }
  }

  throw new Error("Không tìm thấy TaskID: " + taskId);
}
/**
 * Đọc tất cả công việc mà user có quyền xem.
 */
function readTasksVisible(email) {
  const rows = getAll_(CONSTANTS.SHEET.TASKS);
  if (rows.length < 2) return []; // Không có dữ liệu

  const objs = rowsToObjects_(rows);
  return objs.filter((o) => canViewTask_(email, o));
}

// =================================================================
// SECTION: Roles & Access Control List (ACL)
// =================================================================
function getUserRole(email) {
  const teamRows = getAll_(CONSTANTS.SHEET.TEAM);
  if (teamRows.length < 2) return { role: "MEMBER", component: "" }; // Trả về mặc định nếu sheet rỗng

  // Dùng rowsToObjectsSimple_ để chuyển đổi, đảm bảo code dễ đọc
  const team = rowsToObjectsSimple_(teamRows);

  const user = team.find(
    (member) =>
      String(member.Email).trim().toLowerCase() ===
      String(email).trim().toLowerCase()
  );

  if (user) {
    return { role: String(user.Role), component: String(user.Component) };
  }

  return { role: "MEMBER", component: "" };
}
/**
 * [ĐÃ CẬP NHẬT] Kiểm tra người dùng có quyền XEM một công việc hay không.
 * - ADMIN, MANAGER, LEADER: Xem tất cả.
 * - MEMBER: Chỉ xem được task của mình.
 */
function canViewTask_(email, task) {
  const { role } = getUserRole(email);

  // ADMIN, MANAGER, và LEADER có quyền xem tất cả công việc
  if (role === "ADMIN" || role === "MANAGER" || role === "LEADER") {
    return true;
  }

  // Các vai trò còn lại (MEMBER) chỉ có thể xem công việc được giao cho chính họ
  const cleanEmail = String(email).trim().toLowerCase();
  return String(task.AssigneeEmail).trim().toLowerCase() === cleanEmail;
}

/**
 * [ĐÃ CẬP NHẬT] Kiểm tra người dùng có quyền SỬA hoặc XÓA một công việc hay không.
 * - ADMIN: Có toàn quyền.
 * - MANAGER, LEADER, MEMBER: Chỉ có thể sửa/xóa task của chính mình.
 */
function canEditTask_(email, task) {
  const { role } = getUserRole(email);

  // ADMIN, MANAGER, và LEADER có quyền sửa tất cả công việc
  if (role === "ADMIN" || role === "MANAGER" || role === "LEADER") {
    return true;
  }

  // MEMBER chỉ có thể sửa công việc được giao cho chính họ
  const cleanEmail = String(email).trim().toLowerCase();
  return String(task.AssigneeEmail).trim().toLowerCase() === cleanEmail;
}

// =================================================================
// SECTION: Features (Calendar, Reminders, Reports)
// =================================================================
function syncCalendar_(task, calendarId) {
  const cal = CalendarApp.getCalendarById(calendarId);
  if (!cal) return null;

  const start = new Date(task.StartDate);
  const end = new Date(task.DueDate);
  end.setDate(end.getDate() + 1); // Calendar events are exclusive of the end date
  let event;
  if (task.CalendarEventId) {
    try {
      event = cal.getEventById(task.CalendarEventId);
    } catch (e) {
      // Event not found, will create a new one
    }
  }

  const title = `[${task.ProjectID}] ${task.TaskTitle}`;
  const description = `Assignee: ${task.AssigneeEmail}\nStatus: ${
    task.Status
  }\n\n${task.Description || ""}`;
  if (event) {
    event.setTitle(title).setTime(start, end).setDescription(description);
  } else {
    event = cal.createEvent(title, start, end, { description: description });
  }
  return event.getId();
}
// ===== Reminders =====
function dailyReminders() {
  const tz = getConfig_("TIMEZONE", "Asia/Bangkok");
  const rows = getAll_(CONSTANTS.SHEET.TASKS);
  const objs = rowsToObjects_(rows);
  const today = new Date(Utilities.formatDate(new Date(), tz, "yyyy-MM-dd"));
  const from = getConfig_("REMINDER_FROM", "");
  objs.forEach((task) => {
    if (!task.DueDate || !task.StartDate) return;
    const start = new Date(task.StartDate);
    const due = new Date(task.DueDate);
    if (due < today) return;
    const dur = workdaysBetween_(start, due);
    const left = daysUntilDueWorkdays_(due);
    let triggers = [];
    if (dur < 15) triggers = [2];
    else if (dur <= 30) triggers = [7, 2];
    else triggers = [15, 7, 2];
    if (triggers.includes(left)) {
      const subject = `Nhắc nhở: "${task.TaskTitle}" còn ${left} ngày làm việc đến hạn`;
      const body = `Công việc: ${task.TaskTitle}
- Hợp phần: ${task.Component}
- Dự án: ${task.ProjectID}
- Deadline: ${task.DueDate}
- Trạng thái: ${task.Status}
- Ưu tiên: ${task.Priority}
- TaskID: ${task.TaskID}`;
      const assignee = sanitizeEmail_(task.AssigneeEmail || "");
      if (isValidEmail_(assignee)) {
        GmailApp.sendEmail(assignee, subject, body, from ? { from } : {});
      }
    }
  });
}
// ===== Reports =====
function buildReports() {
  const shTasks = getSheetByName_(CONSTANTS.SHEET.TASKS);
  let sh = getSheetByName_(CONSTANTS.SHEET.REPORTS); // Dùng hằng số
  if (!sh) {
    sh = SpreadsheetApp.getActive().insertSheet(CONSTANTS.SHEET.REPORTS); // Dùng hằng số
  }
  sh.clear(); // Xóa báo cáo cũ

  // Vẽ lại tiêu đề
  const headers = ["Email", "Total", "To Do", "In Progress", "Done", "Overdue"];
  sh.getRange(1, 1, 1, headers.length).setValues([headers]);

  // Lấy dữ liệu tasks và chuyển thành đối tượng
  const tasks = rowsToObjects_(shTasks.getDataRange().getValues());
  const tz = getConfig_("TIMEZONE", "Asia/Bangkok");
  const today = new Date(Utilities.formatDate(new Date(), tz, "yyyy-MM-dd"));

  // Bắt đầu tổng hợp dữ liệu
  const aggregation = {};

  tasks.forEach((task) => {
    const email = task.AssigneeEmail || "(chưa gán)";
    // Khởi tạo đối tượng đếm cho email mới
    if (!aggregation[email]) {
      aggregation[email] = {
        Total: 0,
        "To Do": 0,
        "In Progress": 0,
        Done: 0,
        Overdue: 0,
      };
    }

    // Bắt đầu đếm
    aggregation[email].Total++;

    // --- PHẦN SỬA LỖI QUAN TRỌNG ---
    // Chuyển đổi trạng thái Tiếng Việt sang key Tiếng Anh tương ứng để đếm cho đúng
    let statusKey;
    switch (task.Status) {
      case CONSTANTS.STATUS.TODO: // "Cần làm"
        statusKey = "To Do";
        break;
      case CONSTANTS.STATUS.DOING: // "Đang làm"
        statusKey = "In Progress";
        break;
      case CONSTANTS.STATUS.DONE: // "Hoàn thành"
        statusKey = "Done";
        break;
    }
    if (statusKey) {
      aggregation[email][statusKey]++;
    }
    // --- KẾT THÚC PHẦN SỬA LỖI ---

    // Đếm công việc quá hạn
    if (
      task.DueDate &&
      new Date(task.DueDate) < today &&
      task.Status !== CONSTANTS.STATUS.DONE
    ) {
      aggregation[email].Overdue++;
    }
  });

  // Chuyển đối tượng tổng hợp thành mảng để ghi vào sheet
  const data = Object.entries(aggregation).map(([email, metrics]) => {
    return [
      email,
      metrics.Total,
      metrics["To Do"],
      metrics["In Progress"],
      metrics.Done,
      metrics.Overdue,
    ];
  });

  // Ghi dữ liệu và vẽ biểu đồ
  if (data.length > 0) {
    sh.getRange(2, 1, data.length, headers.length).setValues(data);

    // Xóa biểu đồ cũ nếu có
    const charts = sh.getCharts();
    charts.forEach((chart) => sh.removeChart(chart));

    // Tạo biểu đồ cột mới
    const chart = sh
      .newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(sh.getRange(1, 1, data.length + 1, headers.length))
      .setPosition(2, 8, 0, 0) // Vị trí biểu đồ
      .setOption("title", "Hiệu suất theo nhân viên")
      .setOption("legend", { position: "top" })
      .build();
    sh.insertChart(chart);
  }
}
// =================================================================
// SECTION: Utility Functions
// =================================================================
function rowsToObjectsSimple_(rows) {
  if (!rows || rows.length < 2) return [];
  const head = rows[0].map((h) => String(h).trim());
  return rows
    .slice(1)
    .filter((r) =>
      r.some((cell) => cell !== "" && cell !== null && cell !== undefined)
    )
    .map((r) => Object.fromEntries(head.map((k, idx) => [k, r[idx]])));
}
/**
 * [KHÔI PHỤC] Lấy giá trị từ sheet Config.
 */
function getConfig_(key, defVal) {
  try {
    const rows = getAll_(CONSTANTS.SHEET.CONFIG);
    const head = rows[0];
    const idxKey = head.indexOf("Key");
    const idxVal = head.indexOf("Value");
    if (idxKey === -1 || idxVal === -1) return defVal;
    for (let i = 1; i < rows.length; i++) {
      if ((rows[i][idxKey] + "").trim() === key) {
        return (rows[i][idxVal] + "").trim();
      }
    }
    return defVal;
  } catch (e) {
    return defVal;
  }
}
function getSheetByName_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error("Missing sheet: " + name);
  return sh;
}
function getAll_(name) {
  return getSheetByName_(name).getDataRange().getValues();
}
function nowStr_() {
  return Utilities.formatDate(
    new Date(),
    getConfig_("TIMEZONE", "Asia/Ho_Chi_Minh"),
    "yyyy-MM-dd HH:mm:ss"
  );
}
function genTaskId_() {
  return "TASK-" + Utilities.formatDate(new Date(), "UTC", "yyyyMMddHHmmssSSS");
}
function rowsToObjects_(rows) {
  const headers = rows[0].map((h) => String(h));
  const reverseHeaderMap = Object.fromEntries(
    Object.entries(CONSTANTS.HEADER_MAP).map((a) => a.reverse())
  );
  return rows.slice(1).map((row) => {
    const obj = {};
    headers.forEach((vietnameseHeader, index) => {
      const englishKey = reverseHeaderMap[vietnameseHeader];
      if (englishKey) {
        obj[englishKey] = row[index];
      }
    });
    return obj;
  });
}
function notifyOnNewTask_(task) {
  const toEmail = task.AssigneeEmail;
  if (!toEmail) return;

  // Lấy URL của trang tính hiện tại
  const spreadsheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  // Lấy ID của sheet 'Tasks' để tạo link trực tiếp
  const tasksSheetId = getSheetByName_(CONSTANTS.SHEET.TASKS).getSheetId();
  const directLink = `${spreadsheetUrl}#gid=${tasksSheetId}`;

  const subject = `[CÔNG VIỆC MỚI] ${task.TaskTitle}`;

  // Sử dụng HTML để email đẹp và có link
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; font-size: 14px;">
      <p>Xin chào,</p>
      <p>Bạn vừa được giao một công việc mới:</p>
      <ul style="list-style-type: none; padding-left: 0;">
        <li><strong>Hợp phần:</strong> ${task.Component}</li>
        <li><strong>Giai đoạn:</strong> ${task.Stage}</li>
        <li><strong>Tiêu đề:</strong> ${task.TaskTitle}</li>
        <li><strong>Hạn chót:</strong> ${task.DueDate}</li>
        <li><strong>Mức ưu tiên:</strong> ${task.Priority}</li>
        <li><strong>Mô tả:</strong> ${
          task.Description || "(không có mô tả)"
        }</li>
      </ul>
      <p>
        <a href="${directLink}" 
           style="background-color: #1a73e8; color: white; padding: 10px 15px; text-decoration: none; border-radius: 5px; display: inline-block;">
           Mở Google Sheet để xem chi tiết
        </a>
      </p>
    </div>
  `;

  // Gửi email với nội dung HTML
  MailApp.sendEmail({
    to: toEmail,
    subject: subject,
    htmlBody: htmlBody,
  });
}

/**
 * [KHÔI PHỤC] Các hàm phụ trợ tính toán ngày làm việc.
 */
function isWorkday_(d) {
  const day = d.getDay(); // 0 Sun ... 6 Sat
  return day !== 0 && day !== 6;
}
function workdaysBetween_(startDate, endDate) {
  let count = 0;
  let d = new Date(
    startDate.getFullYear(),
    startDate.getMonth(),
    startDate.getDate()
  );
  const end = new Date(
    endDate.getFullYear(),
    endDate.getMonth(),
    endDate.getDate()
  );
  while (d <= end) {
    if (isWorkday_(d)) count++;
    d.setDate(d.getDate() + 1);
  }
  return count;
}
function daysUntilDueWorkdays_(due) {
  const tz = getConfig_("TIMEZONE", "Asia/Ho_Chi_Minh");
  const today = new Date(Utilities.formatDate(new Date(), tz, "yyyy-MM-dd"));
  let d = new Date(Utilities.formatDate(due, tz, "yyyy-MM-dd"));
  let count = 0;
  while (today < d) {
    d.setDate(d.getDate() - 1);
    if (isWorkday_(d)) count++;
  }
  return count;
}
/**
 * Hàm này dùng để kiểm tra giá trị đọc được từ sheet Config.
 */
function testGetConfig() {
  const timeZoneValue = getConfig_("TIMEZONE", "KHÔNG TÌM THẤY");
}
function testDataLoading() {
  apiGetInitialData();
}

/**
 * Làm sạch dữ liệu trước khi gửi về client.
 * Chuyển đổi Date objects thành chuỗi 'yyyy-MM-dd' và đảm bảo các giá trị khác là nguyên thủy.
 * @param {Array<Object>} arrayOfObjects Mảng các đối tượng cần làm sạch.
 * @returns {Array<Object>} Mảng các đối tượng đã được làm sạch.
 */
function sanitizeDataForClient_(arrayOfObjects) {
  if (!arrayOfObjects) return [];
  const timezone = getConfig_("TIMEZONE", "Asia/Ho_Chi_Minh");

  return arrayOfObjects.map((obj) => {
    const sanitizedObj = {};
    for (const key in obj) {
      if (obj[key] instanceof Date) {
        // Nếu là đối tượng Date, định dạng lại
        sanitizedObj[key] = Utilities.formatDate(
          obj[key],
          timezone,
          "yyyy-MM-dd"
        );
      } else {
        // Giữ nguyên các giá trị khác
        sanitizedObj[key] = obj[key];
      }
    }
    return sanitizedObj;
  });
}

/**
 * Ẩn các sheet cấu hình khỏi người dùng thông thường.
 * Chỉ chủ sở hữu file mới thấy tất cả.
 */
function hideConfigSheets_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const ownerEmail = spreadsheet.getOwner().getEmail();
  const currentUserEmail = Session.getEffectiveUser().getEmail();

  // Nếu người dùng không phải là chủ sở hữu, thì ẩn các sheet này
  if (currentUserEmail !== ownerEmail) {
    const sheetsToHide = [
      CONSTANTS.SHEET.PROJECTS,
      CONSTANTS.SHEET.TEAM,
      CONSTANTS.SHEET.CONFIG,
    ];
    sheetsToHide.forEach((sheetName) => {
      const sheet = spreadsheet.getSheetByName(sheetName);
      if (sheet) {
        sheet.hideSheet();
      }
    });
  }
}

/**
 * Khóa sheet 'Tasks', chỉ cho phép chỉnh sửa thông qua script (sidebar).
 * Chỉ chủ sở hữu file mới có thể chỉnh sửa trực tiếp trên sheet.
 */
function protectDataSheets_() {
  const sheet = getSheetByName_(CONSTANTS.SHEET.TASKS);
  const protection = sheet
    .protect()
    .setDescription("Chỉ được chỉnh sửa thông qua Sidebar");

  // Lấy danh sách người có quyền chỉnh sửa hiện tại
  const editors = protection.getEditors();
  // Xóa tất cả mọi người khỏi danh sách có quyền chỉnh sửa trực tiếp
  protection.removeEditors(editors);

  // Chỉ chủ sở hữu file mới có thể chỉnh sửa trực tiếp (để gỡ lỗi nếu cần)
  const owner = SpreadsheetApp.getActiveSpreadsheet().getOwner();
  protection.addEditor(owner);

  // Hiển thị cảnh báo cho những người khác khi họ cố gắng sửa
  protection.setWarningOnly(false);
}
