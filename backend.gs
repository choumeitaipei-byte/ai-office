/**
 * 留言板後台（Google Apps Script）
 * 部署方式：
 * 1. 打開 Google Sheet「留言板」→ 擴充功能 → Apps Script，把這支程式貼上存檔。
 * 2. 部署 → 管理部署作業 → 編輯 → 版本「新版本」→ 執行身分「我」→ 存取權「所有人」→ 部署。
 *    （第一次部署：部署 → 新增部署作業 → 類型「網頁應用程式」，其餘相同。）
 * 3. /exec 網址若有變，填回 index.html 最上面的 API_URL，重新推上 GitHub。
 * 之後開網頁就能即時看留言、註冊帳號、留言、回覆、按愛心，積分跟著帳號走，資料都寫回這張試算表。
 * 帳號存在「帳號」分頁（沒有會自動建立）：密碼只存雜湊，不存明文；doGet 不回傳帳號分頁。
 */
const TABS = ["工作進度", "抱怨區", "AI交流區", "留言", "愛心"];
const ACC_HEADERS = ["帳號", "密碼雜湊", "積分錢包JSON", "登入Token雜湊JSON", "建立時間", "更新時間"];

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = {};
  TABS.forEach(function (t) {
    const sh = ss.getSheetByName(t);
    out[t] = sh ? sh.getDataRange().getDisplayValues() : [];
  });
  return json(out);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const p = JSON.parse(e.postData.contents);
  const now = Utilities.formatDate(new Date(), "Asia/Taipei", "M/d HH:mm");
  if (p.action === "register") return register(ss, p, now);
  if (p.action === "login") return login(ss, p, now);
  if (p.action === "me") return me(ss, p);
  if (p.action === "sync") return syncWallet(ss, p, now);
  if (p.action === "post") {
    const sh = ss.getSheetByName("留言");
    const id = "m" + Date.now().toString(36);
    if (sh.getLastColumn() < 14) {
      sh.getRange(1, 11, 1, 4).setValues([["對話框", "頭像框", "頭像框顏色", "帳號"]]);
    }
    sh.appendRow([id, p.parentId || "", p.name || "匿名", p.text || "",
      p.color || "", now, "正常", p.device || "", p.section || "工作進度", p.avatar || "",
      p.frame || "basic", p.avaFrame || "basic", p.frameColor || "#7a9bb5", p.account || ""]);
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

/* ===== 帳號：積分跟帳號走 ===== */
function accSheet(ss) {
  let sh = ss.getSheetByName("帳號");
  if (!sh) {
    sh = ss.insertSheet("帳號");
    sh.getRange(1, 1, 1, ACC_HEADERS.length).setValues([ACC_HEADERS]);
  }
  return sh;
}
function findAccount(sh, username) {
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === username) return { row: i + 1, data: rows[i] };
  }
  return null;
}
function sha256hex(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
    .map(function (b) { return ("0" + (b & 0xff).toString(16)).slice(-2); }).join("");
}
function cleanWallet(w) {
  w = w || {};
  const owned = w.owned || {};
  const list = function (a) {
    return (Array.isArray(a) ? a : ["basic"]).filter(function (x) { return typeof x === "string" && x.length < 30; }).slice(0, 50);
  };
  return {
    points: Math.max(0, Math.min(99999, parseInt(w.points, 10) || 0)),
    owned: { frame: list(owned.frame), ava: list(owned.ava) },
    frame: String(w.frame || "basic").slice(0, 30),
    avaFrame: String(w.avaFrame || "basic").slice(0, 30),
    frameColor: /^#[0-9a-fA-F]{6}$/.test(w.frameColor || "") ? w.frameColor : "#7a9bb5",
    avatar: String(w.avatar || "🐻").slice(0, 200000)
  };
}
function issueToken(sh, found, now) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  let tokens = [];
  try { tokens = JSON.parse(found.data[3] || "[]"); } catch (e) { tokens = []; }
  tokens.push(sha256hex(token));
  tokens = tokens.slice(-5); /* 最多同時 5 台裝置登入 */
  sh.getRange(found.row, 4).setValue(JSON.stringify(tokens));
  sh.getRange(found.row, 6).setValue(now);
  return token;
}
function validUser(p) {
  const u = String(p.username || "").trim();
  return (u.length >= 2 && u.length <= 20 && /^[0-9a-f]{64}$/.test(p.passHash || "")) ? u : "";
}
function register(ss, p, now) {
  const u = validUser(p);
  if (!u) return json({ ok: false, error: "bad_input" });
  const sh = accSheet(ss);
  if (findAccount(sh, u)) return json({ ok: false, error: "exists" });
  const wallet = cleanWallet(p.wallet && p.wallet.points !== undefined ? p.wallet
    : { points: 5, owned: { frame: ["basic"], ava: ["basic"] } });
  sh.appendRow([u, sha256hex(p.passHash), JSON.stringify(wallet), "[]", now, now]);
  const found = findAccount(sh, u);
  return json({ ok: true, username: u, wallet: wallet, token: issueToken(sh, found, now) });
}
function login(ss, p, now) {
  const u = validUser(p);
  if (!u) return json({ ok: false, error: "bad_input" });
  const sh = accSheet(ss);
  const found = findAccount(sh, u);
  if (!found) return json({ ok: false, error: "no_user" });
  if (String(found.data[1]) !== sha256hex(p.passHash)) return json({ ok: false, error: "bad_password" });
  let wallet = {};
  try { wallet = JSON.parse(found.data[2] || "{}"); } catch (e) { wallet = {}; }
  return json({ ok: true, username: u, wallet: cleanWallet(wallet), token: issueToken(sh, found, now) });
}
function authByToken(ss, p) {
  const u = String(p.username || "").trim();
  if (!u || !p.token) return null;
  const sh = accSheet(ss);
  const found = findAccount(sh, u);
  if (!found) return null;
  let tokens = [];
  try { tokens = JSON.parse(found.data[3] || "[]"); } catch (e) { tokens = []; }
  if (tokens.indexOf(sha256hex(String(p.token))) < 0) return null;
  return { sh: sh, found: found, username: u };
}
function me(ss, p) {
  const a = authByToken(ss, p);
  if (!a) return json({ ok: false, error: "bad_token" });
  let wallet = {};
  try { wallet = JSON.parse(a.found.data[2] || "{}"); } catch (e) { wallet = {}; }
  return json({ ok: true, username: a.username, wallet: cleanWallet(wallet) });
}
function syncWallet(ss, p, now) {
  const a = authByToken(ss, p);
  if (!a) return json({ ok: false, error: "bad_token" });
  const wallet = cleanWallet(p.wallet);
  a.sh.getRange(a.found.row, 3).setValue(JSON.stringify(wallet));
  a.sh.getRange(a.found.row, 6).setValue(now);
  return json({ ok: true, username: a.username, wallet: wallet });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
