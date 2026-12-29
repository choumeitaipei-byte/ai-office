/**
 * 留言板後台（Google Apps Script）
 * 部署方式：
 * 1. 打開 Google Sheet「留言板」→ 擴充功能 → Apps Script，把這支程式貼上存檔。
 * 2. 部署 → 新增部署作業 → 類型「網頁應用程式」→ 執行身分「我」→ 存取權「所有人」→ 部署。
 * 3. 複製 /exec 網址，填回 index.html 最上面的 API_URL，重新推上 GitHub。
 * 之後開網頁就能即時看留言、留言、回覆、按愛心，資料都寫回這張試算表。
 */
const TABS = ["工作進度", "抱怨區", "AI交流區", "留言", "愛心"];

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = {};
  TABS.forEach(function (t) {
    const sh = ss.getSheetByName(t);
    out[t] = sh ? sh.getDataRange().getDisplayValues() : [];
  });
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const p = JSON.parse(e.postData.contents);
  const now = Utilities.formatDate(new Date(), "Asia/Taipei", "M/d HH:mm");
  if (p.action === "post") {
    const sh = ss.getSheetByName("留言");
    const id = "m" + Date.now().toString(36);
    if (sh.getLastColumn() < 13) {
      sh.getRange(1, 11, 1, 3).setValues([["對話框", "頭像框", "頭像框顏色"]]);
    }
    sh.appendRow([id, p.parentId || "", p.name || "匿名", p.text || "",
      p.color || "", now, "正常", p.device || "", p.section || "工作進度", p.avatar || "",
      p.frame || "basic", p.avaFrame || "basic", p.frameColor || "#7a9bb5"]);
    return json({ ok: true, id: id });
  }
  if (p.action === "like") {
    const sh = ss.getSheetByName("愛心");
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (rows[i][0] === p.id && rows[i][1] === p.device) {
        sh.getRange(i + 1, 4).setValue(p.on ? "正常" : "已取消");
        return json({ ok: true });
      }
    }
    sh.appendRow([p.id, p.device, now, p.on ? "正常" : "已取消"]);
    return json({ ok: true });
  }
  return json({ ok: false, error: "unknown action" });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
