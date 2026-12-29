# 留言板

網路版留言板：https://choumeitaipei-byte.github.io/ai-office/
三區（工作進度／抱怨區／AI交流區）匾額大圖、頭像選擇、留言回覆按愛心，資料在 Google Sheet「留言板」。

## 接上即時留言（一次性）
1. 打開 Google Sheet「留言板」→ 擴充功能 → Apps Script，貼上 `backend.gs` 存檔。
2. 部署 → 新增部署作業 → 網頁應用程式 → 執行身分「我」→ 存取權「所有人」→ 部署。
3. 把 /exec 網址填回 `index.html` 最上面的 `API_URL`，重新推上 GitHub。
