// File: WebApp.gs

// [HÀM MỚI] - Hàm trung chuyển để google.script.run có thể gọi
function globalRouter(payload) {
  try {
    const actorEmail = Session.getEffectiveUser().getEmail();
    const action = payload.action;
    const data = payload.data;
    let result;

    switch (action) {
      case "getInitialData":
        result = apiGetInitialData();
        break;
      case "getVisibleTasks":
        result = apiGetVisibleTasks(actorEmail);
        break;
      case "getMyTasks":
        result = apiGetMyTasks(actorEmail);
        break;
      case "whoAmI":
        result = apiWhoAmI(actorEmail);
        break;
      case "upsertTask":
        result = upsertTask(data, actorEmail); // upsertTask nằm trong Code.gs
        break;
      case "deleteTask":
        result = deleteTask(data.taskId, actorEmail); // deleteTask nằm trong Code.gs
        break;
      default:
        // Thay vì throw Error, trả về một đối tượng lỗi để client xử lý
        return {
          status: "error",
          message: "Hành động không hợp lệ: " + action,
        };
    }

    // Trả về dữ liệu thành công
    return { status: "success", data: result };
  } catch (error) {
    console.error(error);
    return { status: "error", message: error.message };
  }
}

/**
 * Đây là hàm chính xử lý các yêu cầu POST từ Sidebar.
 * Nó hoạt động như một "tổng đài", nhận yêu cầu và điều phối đến đúng hàm xử lý.
 */
function doPost(e) {
  const payload = JSON.parse(e.postData.contents);
  const result = globalRouter(payload); // Gọi hàm trung chuyển

  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function doGetMyTasks(request) {
  const email = request.parameter.email;
  return ContentService.createTextOutput(
    JSON.stringify(apiGetMyTasks(email))
  ).setMimeType(ContentService.MimeType.JSON);
}
