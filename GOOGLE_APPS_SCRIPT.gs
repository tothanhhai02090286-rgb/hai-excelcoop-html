// ============================================================
// HAI Excel 2 — CO.OPMART · Google Drive Sync (Apps Script Web App)
//
// CÁCH DÙNG:
//  1. Vào https://script.google.com → New project (Dự án mới).
//  2. Dán toàn bộ file này vào Code.gs.
//  3. Bấm Deploy → New deployment → Chọn loại "Web app".
//  4. Cấu hình:
//       - Execute as: Me (Chính tôi)
//       - Who has access: Anyone (Bất kỳ ai - để app HTML gọi được)
//  5. Deploy, sao chép Web App URL (dạng https://script.google.com/macros/s/.../exec)
//  6. Dán URL đó vào phần "Đồng bộ Google Drive" trong app.
//
// DỮ LIỆU được lưu vào Google Drive dưới dạng JSON:
//   - Thư mục: "HAI Excel Coop backups"
//   - File: "hai-excelcoop-data.json" (chứa products, prices, daily)
// ============================================================

const FOLDER_NAME = "HAI Excel Coop backups";
const FILE_NAME = "hai-excelcoop-data.json";

function getOrCreateFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(FOLDER_NAME);
}

function getDataFile_(folder) {
  const it = folder.getFilesByName(FILE_NAME);
  return it.hasNext() ? it.next() : null;
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || "load_all";
    if (action === "load_all") {
      const folder = getOrCreateFolder_();
      const file = getDataFile_(folder);
      if (!file) {
        return ContentService.createTextOutput(JSON.stringify({ payload: null }))
          .setMimeType(ContentService.MimeType.JSON);
      }
      const payload = JSON.parse(file.getBlob().getDataAsString("UTF-8"));
      return ContentService.createTextOutput(JSON.stringify({ payload }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "UNKNOWN_ACTION" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    const body = e.postData && e.postData.contents ? e.postData.contents : "";
    let data;
    try {
      data = JSON.parse(body);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "BAD_JSON" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    if (!data || data.action !== "save_all" || !data.payload) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: "BAD_PAYLOAD" }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const folder = getOrCreateFolder_();
    const payloadStr = JSON.stringify(data.payload);
    const file = getDataFile_(folder);
    if (file) {
      file.setContent(payloadStr);
    } else {
      folder.createFile(FILE_NAME, payloadStr, "application/json");
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
