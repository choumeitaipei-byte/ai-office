/**
 * 留言板後台（Google Apps Script）
 * 部署方式：
 * 1. 打開 Google Sheet「留言板」→ 擴充功能 → Apps Script，把這支程式貼上存檔。
 * 2. 部署 → 管理部署作業 → 編輯 → 版本「新版本」→ 執行身分「我」→ 存取權「所有人」→ 部署。
 *    （第一次部署：部署 → 新增部署作業 → 類型「網頁應用程式」，其餘相同。）
 * 3. /exec 網址若有變，填回 index.html 最上面的 API_URL，重新推上 GitHub。
 * 之後開網頁就能即時看留言、註冊帳號、留言、回覆、按愛心，積分跟著帳號走，資料都寫回這張試算表。
 * 主人後台：專案設定 → 指令碼屬性 → 新增 ADMIN_PASSWORD，值填密碼（至少 8 個字，建議 12 個以上）。
 *    第一次登入成功後這一格會自動刪掉，只留加密處理過的版本；忘記密碼就重新新增一次。
 * 工作事項＝「任務」分頁：只有主人能放、能分工；主人在「管理」打開「看工作」的帳號才看得到，負責的人可以回報進度。
 * 帳號存在「帳號」分頁（沒有會自動建立）：密碼只存雜湊，不存明文；doGet 不回傳帳號分頁，也不回傳工作進度。
 */
/* 工作進度不公開，不要加回這裡：這個網址任何人都打得開 */
const TABS = ["抱怨區", "AI交流區", "留言", "愛心"];
const POST_SECTIONS = ["抱怨區", "AI交流區", "休息小屋"];
const RESERVED_NAMES = ["主人", "管理員", "站長", "edwina", "admin"];
const MAX_TEXT = 1000;
const ACC_HEADERS = ["帳號", "密碼雜湊", "積分錢包JSON", "登入Token雜湊JSON", "建立時間", "更新時間", "狀態", "待領積分", "看工作"];
const OWNER = "主人";
const WORK = "工作進度";
const TASK = "任務";
const WORK_STATUS = ["還沒開始", "進行中", "等 Edwina 決定", "完成"];
const LOGIN_TRIES = 5, LOGIN_LOCK = 15 * 60, SESSION_SECONDS = 6 * 60 * 60;

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  punchIn(ss);
  const out = {};
  TABS.forEach(function (t) {
    const sh = ss.getSheetByName(t);
    let rows = sh ? sh.getDataRange().getDisplayValues() : [];
    if (POST_SECTIONS.indexOf(t) >= 0) rows = rows.filter(function (r, i) { return i === 0 || !r[5]; });
    if (t === "留言") rows = rows.filter(function (r, i) {
      return i === 0 || (POST_SECTIONS.indexOf(r[8]) >= 0 && r[6] !== "已刪除");
    });
    out[t] = rows;
  });
  out["公告"] = getNotice();
  out["今日刷卡"] = punchesOf(ss, today()).map(function (r) { return { name: r[2], time: r[1], late: r[3] === "遲到" }; });
  return json(out);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return json({ ok: false, error: "現在有點忙，請再試一次" });
  try {
    const res = handle(JSON.parse(e.postData.contents));
    SpreadsheetApp.flush();
    return res;
  } catch (err) {
    console.error(err);
    return json({ ok: false, error: "後台出了點問題，請稍後再試" });
  } finally {
    lock.releaseLock();
  }
}

function handle(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  staffPosts(ss);
  const now = Utilities.formatDate(new Date(), "Asia/Taipei", "M/d HH:mm");
  if (p.action === "ownerLogin") return ownerLogin(p);
  if (Object.prototype.hasOwnProperty.call(OWNER_ACTIONS, p.action)) {
    if (!isOwner(p.session)) return json({ ok: false, error: "請重新登入主人後台", relogin: true });
    return OWNER_ACTIONS[p.action](ss, p, now);
  }
  if (isPaused() && (p.action === "post" || p.action === "register")) {
    return json({ ok: false, error: "目前暫停留言，先看看就好" });
  }
  if (p.action === "register") return register(ss, p, now);
  if (p.action === "login") return login(ss, p, now);
  if (p.action === "me") return me(ss, p);
  if (p.action === "punch") return punch(ss, p);
  if (p.action === "tasks") return taskList(ss, p);
  if (p.action === "taskReport") return taskReport(ss, p);
  if (p.action === "sync") return syncWallet(ss, p, now);
  if (p.action === "post") {
    /* 要登入才能留言，名字一律用帳號名字，不能冒名 */
    const who = authByToken(ss, { username: p.account, token: p.token });
    if (!who) return json({ ok: false, error: "請先登入帳號；已經登入的話，請登出再登入一次" });
    if (POST_SECTIONS.indexOf(p.section) < 0) return json({ ok: false, error: "這一區不能在網頁留言" });
    const text = String(p.text || "").trim();
    if (!text) return json({ ok: false, error: "留言還是空的" });
    if (text.length > MAX_TEXT) return json({ ok: false, error: "留言最多 " + MAX_TEXT + " 個字" });
    const sh = ss.getSheetByName("留言");
    const id = "m" + Date.now().toString(36);
    if (sh.getLastColumn() < 14) {
      sh.getRange(1, 11, 1, 4).setValues([["對話框", "頭像框", "頭像框顏色", "帳號"]]);
    }
    sh.appendRow([id, cleanId(p.parentId), safe(who.username), safe(text),
      cleanColor(p.color, "#fdf3cf"), now, "正常", cleanId(p.device).replace(/^(staff|owner)/i, "web"), p.section, cleanAvatar(p.avatar),
      cleanId(p.frame) || "basic", cleanId(p.avaFrame) || "basic", cleanColor(p.frameColor, "#7a9bb5"), safe(who.username)]);
    return json({ ok: true, id: id });
  }
  if (p.action === "like") {
    p.id = cleanId(p.id);
    p.device = safe(String(p.device || "").slice(0, 40));
    if (!p.id || !p.device) return json({ ok: false, error: "bad_input" });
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

/* ===== 主人後台 ===== */
const OWNER_ACTIONS = {
  ownerLogout: function (ss, p) { CacheService.getScriptCache().remove("session:" + sha256hex(p.session)); return json({ ok: true }); },
  work: workList,
  workPost: workPost,
  ownerPost: ownerPost,
  hide: hideMessage,
  taskAdd: taskAdd,
  taskEdit: taskEdit,
  taskAnswer: taskAnswer,
  notice: setNotice,
  setWork: function (ss, p) {
    return withAccount(ss, p, function (sh, f) {
      sh.getRange(f.row, 9).setValue(p.on ? "可以" : "");
      return { ok: true };
    });
  },
  accounts: accountList,
  setActive: function (ss, p, now) {
    return withAccount(ss, p, function (sh, f) {
      sh.getRange(f.row, 7).setValue(p.active ? "" : "停用");
      if (!p.active) sh.getRange(f.row, 4).setValue("[]");
      return { ok: true };
    });
  },
  resetPass: function (ss, p, now) {
    return withAccount(ss, p, function (sh, f) {
      const pass = Utilities.getUuid().replace(/-/g, "").slice(0, 8);
      sh.getRange(f.row, 2).setValue(sha256hex(sha256hex(String(f.data[0]) + "\n" + pass)));
      sh.getRange(f.row, 4).setValue("[]");
      return { ok: true, pass: pass };
    });
  },
  gift: function (ss, p, now) {
    const n = parseInt(p.points, 10);
    if (!(n >= 1 && n <= 999)) return json({ ok: false, error: "積分請填 1 到 999" });
    return withAccount(ss, p, function (sh, f) {
      sh.getRange(f.row, 8).setValue((parseInt(f.data[7], 10) || 0) + n);
      return { ok: true };
    });
  },
  setPaused: function (ss, p) {
    PropertiesService.getScriptProperties().setProperty("PAUSED", p.paused ? "1" : "");
    return json({ ok: true, paused: isPaused() });
  }
};

function ownerLogin(p) {
  const cache = CacheService.getScriptCache();
  const tries = Number(cache.get("loginTries") || 0);
  if (tries >= LOGIN_TRIES) return json({ ok: false, error: "錯太多次了，請 15 分鐘後再試" });
  const props = PropertiesService.getScriptProperties();
  const fresh = props.getProperty("ADMIN_PASSWORD");
  if (fresh) {
    if (fresh.length < 8) return json({ ok: false, error: "主人密碼至少要 8 個字，請到指令碼屬性重設" });
    const salt = Utilities.getUuid();
    props.setProperties({ ADMIN_SALT: salt, ADMIN_HASH: slowHash(fresh, salt), SESSION_ERA: Utilities.getUuid() });
    props.deleteProperty("ADMIN_PASSWORD");
  }
  const saved = props.getProperty("ADMIN_HASH");
  if (!saved) return json({ ok: false, error: "還沒設定主人密碼" });
  if (slowHash(String(p.password || "").slice(0, 200), props.getProperty("ADMIN_SALT")) !== saved) {
    cache.put("loginTries", String(tries + 1), LOGIN_LOCK);
    return json({ ok: false, error: "密碼不對" });
  }
  cache.remove("loginTries");
  const session = Utilities.getUuid() + Utilities.getUuid();
  cache.put("session:" + sha256hex(session), props.getProperty("SESSION_ERA") || "", SESSION_SECONDS);
  return json({ ok: true, session: session });
}
function isOwner(session) {
  if (!session) return false;
  const era = CacheService.getScriptCache().get("session:" + sha256hex(session));
  return !!era && era === PropertiesService.getScriptProperties().getProperty("SESSION_ERA");
}
function slowHash(password, salt) {
  let h = salt + password;
  for (let i = 0; i < 500; i++) h = sha256hex(salt + h);
  return h;
}
function isPaused() { return PropertiesService.getScriptProperties().getProperty("PAUSED") === "1"; }

function workList(ss) {
  const rows = ss.getSheetByName(WORK).getDataRange().getDisplayValues().slice(1)
    .filter(function (r) { return r[3] && !r[7]; }).slice(-600)
    .map(function (r) { return { time: r[0], topic: r[1] || "其他", name: r[2], text: r[3], next: r[4], due: r[5], status: r[6] }; });
  return json({ ok: true, rows: rows, paused: isPaused() });
}
function workPost(ss, p, now) {
  const topic = short(p.topic, 60), text = String(p.text || "").trim();
  if (!topic) return json({ ok: false, error: "請填要做什麼事" });
  if (!text) return json({ ok: false, error: "內容還是空的" });
  if (text.length > 3000) return json({ ok: false, error: "內容最多 3000 個字" });
  const status = WORK_STATUS.indexOf(p.status) >= 0 ? p.status : WORK_STATUS[0];
  const sh = ss.getSheetByName(WORK), row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  sh.getRange(row, 1, 1, 8).setNumberFormat("@")
    .setValues([[now, topic, OWNER, text, short(p.next, 20), short(p.due, 20), status, ""].map(safe)]);
  return json({ ok: true });
}
function ownerPost(ss, p, now) {
  const text = String(p.text || "").trim();
  if (POST_SECTIONS.indexOf(p.section) < 0) return json({ ok: false, error: "沒有這一區" });
  if (!text) return json({ ok: false, error: "留言還是空的" });
  if (text.length > MAX_TEXT) return json({ ok: false, error: "留言最多 " + MAX_TEXT + " 個字" });
  const id = "m" + Date.now().toString(36);
  ss.getSheetByName("留言").appendRow([id, cleanId(p.parentId), OWNER, safe(text), cleanColor(p.color, "#fdf3cf"), now, "正常",
    "owner", p.section, "👑", "basic", "basic", "#f6c453", OWNER]);
  return json({ ok: true, id: id });
}
/* 刪除只是藏起來，試算表裡還在 */
function hideMessage(ss, p) {
  const inBoard = !!p.id, name = inBoard ? "留言" : p.section;
  if (!inBoard && name !== WORK && POST_SECTIONS.indexOf(name) < 0) return json({ ok: false, error: "沒有這一區" });
  const sh = ss.getSheetByName(name), rows = sh.getDataRange().getDisplayValues();
  const who = name === WORK ? 2 : 1, col = name === WORK ? 8 : 6;
  for (let i = rows.length - 1; i > 0; i--) {
    const r = rows[i];
    if (inBoard ? r[0] === p.id : (!r[col - 1] && r[0] === p.time && r[who] === p.name && r[3] === p.text)) {
      sh.getRange(i + 1, inBoard ? 7 : col).setValue(inBoard ? "已刪除" : "是");
      return json({ ok: true });
    }
  }
  return json({ ok: false, error: "找不到這則留言，請重新整理" });
}
function accountList(ss) {
  const rows = accSheet(ss).getDataRange().getValues().slice(1).filter(function (r) { return r[0]; });
  return json({ ok: true, paused: isPaused(), accounts: rows.map(function (r) {
    let w = {};
    try { w = JSON.parse(r[2] || "{}"); } catch (e) { w = {}; }
    return { name: String(r[0]), points: parseInt(w.points, 10) || 0, pending: parseInt(r[7], 10) || 0,
      avatar: cleanAvatar(w.avatar), active: r[6] !== "停用", work: r[8] === "可以" };
  }) });
}
function withAccount(ss, p, job) {
  const sh = accSheet(ss), f = findAccount(sh, String(p.username || ""));
  if (!f) return json({ ok: false, error: "找不到這個帳號" });
  return json(job(sh, f));
}
/* 主人送的積分先放「待領積分」，對方下次開網頁或同步時自動入帳 */
function claimGift(sh, found, wallet) {
  const n = parseInt(found.data[7], 10) || 0;
  if (n > 0) {
    wallet.points += n;
    sh.getRange(found.row, 3).setValue(JSON.stringify(wallet));
    sh.getRange(found.row, 8).setValue("");
  }
  return n;
}
function short(v, n) { return String(v === undefined || v === null ? "" : v).replace(/[\r\n\t]/g, " ").trim().slice(0, n); }

/* ===== 工作事項：直接用「任務」分頁，AI 同事讀寫同一份 =====
   A 截止日、B 要做什麼、C 例會日期、D 誰做、E 狀態、F 成品連結、G 備註、
   H 素材和完成標準、I 派工時間、J 收到時間、K 卡在哪裡
   能直接編輯試算表的 AI 同事：收到就在 J 填時間；卡住就在 K 寫缺什麼，並把 E 改成「等 Edwina 決定」。 */
const TASK_COLS = 11, TASK_EXTRA = ["素材和完成標準", "派工時間", "收到時間", "卡在哪裡"];
function stamp() { return Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd HH:mm"); }
function taskSheet(ss) {
  const sh = ss.getSheetByName(TASK);
  if (sh.getMaxColumns() < TASK_COLS) sh.insertColumnsAfter(sh.getMaxColumns(), TASK_COLS - sh.getMaxColumns());
  const head = sh.getRange(1, 8, 1, 4);
  if (head.getDisplayValues()[0].join("") === "") head.setValues([TASK_EXTRA]);
  return sh;
}
function isBoss(name) { return name === OWNER || name === "Edwina"; }
/* 在工作進度記一筆，主題就是工作名稱 */
function logWork(ss, topic, name, text, next, due, status) {
  const sh = ss.getSheetByName(WORK), row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  sh.getRange(row, 1, 1, 8).setNumberFormat("@")
    .setValues([[Utilities.formatDate(new Date(), "Asia/Taipei", "M/d HH:mm"), topic, name, text, next, due, status, ""].map(safe)]);
}
function taskList(ss, p) {
  const boss = isOwner(p.session), a = boss ? null : authByToken(ss, { username: p.account, token: p.token });
  if (!boss && !a) return json({ ok: false, error: "請先登入帳號", need: "login" });
  if (!boss && a.found.data[8] !== "可以") return json({ ok: false, error: "這個帳號還沒開放看工作事項，請主人在「管理」裡打開", need: "open" });
  /* 工作進度裡同名主題的最新一則，當作這件事的最新回報 */
  const latest = {};
  ss.getSheetByName(WORK).getDataRange().getDisplayValues().slice(1).forEach(function (r) {
    if (r[1] && r[3] && !r[7]) latest["t:" + r[1].trim()] = { time: r[0], name: r[2], text: r[3].slice(0, 600), next: r[4], status: r[6] };
  });
  const rows = ss.getSheetByName(TASK).getDataRange().getDisplayValues().map(function (r, i) {
    return { row: i + 1, due: r[0], what: r[1], meet: r[2], who: r[3], status: r[4] || WORK_STATUS[0], link: r[5], note: r[6],
      spec: r[7] || "", sent: r[8] || "", got: r[9] || "", stuck: r[10] || "", last: latest["t:" + r[1].trim()] || null };
  }).slice(1).filter(function (t) { return t.what.trim() && t.status !== "取消"; });
  return json({ ok: true, rows: rows, me: boss ? OWNER : a.username });
}
function taskAdd(ss, p) {
  const what = short(p.what, 100);
  if (!what) return json({ ok: false, error: "先寫要做什麼事" });
  const sh = taskSheet(ss), row = sh.getLastRow() + 1, who = short(p.who, 20);
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 100);
  sh.getRange(row, 1, 1, TASK_COLS).setNumberFormat("@")
    .setValues([[short(p.due, 20), what, short(p.meet, 20), who, WORK_STATUS[0], "", String(p.note || "").trim().slice(0, 1000),
      String(p.spec || "").trim().slice(0, 1000), who ? stamp() : "", "", ""].map(safe)]);
  return json({ ok: true });
}
/* 列號會因為有人插列而跑掉，所以連名稱一起對，對不上就請重新整理 */
function taskRow(ss, p) {
  const sh = taskSheet(ss), n = parseInt(p.row, 10);
  if (!(n >= 2 && n <= sh.getLastRow())) return null;
  const r = sh.getRange(n, 1, 1, TASK_COLS).getDisplayValues()[0];
  return r[1] === p.old ? { sh: sh, n: n, r: r } : null;
}
function taskEdit(ss, p) {
  const t = taskRow(ss, p);
  if (!t) return json({ ok: false, error: "這件事剛剛有人動過，請重新整理再改" });
  const v = t.r.slice();
  if (p.due !== undefined) v[0] = short(p.due, 20);
  if (p.what !== undefined) { v[1] = short(p.what, 100); if (!v[1]) return json({ ok: false, error: "先寫要做什麼事" }); }
  if (p.who !== undefined && short(p.who, 20) !== v[3].trim()) {
    /* 換人做：重新計時，前一個人的收到和卡住都清掉 */
    v[3] = short(p.who, 20); v[8] = v[3] ? stamp() : ""; v[9] = ""; v[10] = "";
    if (v[4] !== "完成" && v[4] !== "取消") v[4] = WORK_STATUS[0];
  }
  if (p.spec !== undefined) v[7] = String(p.spec).trim().slice(0, 1000);
  if (p.status !== undefined) {
    if (WORK_STATUS.concat("取消").indexOf(p.status) < 0) return json({ ok: false, error: "沒有這個狀態" });
    v[4] = p.status;
    if (p.status !== "等 Edwina 決定") v[10] = "";
  }
  if (p.note !== undefined) v[6] = String(p.note).trim().slice(0, 1000);
  t.sh.getRange(t.n, 1, 1, TASK_COLS).setNumberFormat("@").setValues([v.map(safe)]);
  return json({ ok: true });
}
/* 負責的人回報：只能改自己的，而且「完成」要主人確認 */
function taskReport(ss, p) {
  const a = authByToken(ss, { username: p.account, token: p.token });
  if (!a || a.found.data[8] !== "可以") return json({ ok: false, error: "這個帳號不能回報工作" });
  const t = taskRow(ss, p);
  if (!t) return json({ ok: false, error: "這件事剛剛有人動過，請重新整理再試" });
  if (t.r[3].trim() !== a.username) return json({ ok: false, error: "這件事不是派給你的" });
  if (t.r[4] === "完成" || t.r[4] === "取消") return json({ ok: false, error: "這件事已經結束了" });
  const v = t.r.slice(), kind = String(p.kind || ""), text = String(p.text || "").trim();
  if (kind === "stuck" && !text) return json({ ok: false, error: "寫一下卡在哪裡、缺什麼" });
  if (text.length > 600) return json({ ok: false, error: "最多 600 個字" });
  const to = { got: v[4] || WORK_STATUS[0], start: "進行中", stuck: "等 Edwina 決定", done: "等 Edwina 決定" };
  if (!Object.prototype.hasOwnProperty.call(to, kind)) return json({ ok: false, error: "沒有這個動作" });
  v[4] = to[kind];
  if (!v[9]) v[9] = stamp();
  if (kind !== "got") v[10] = kind === "stuck" ? text : "";
  t.sh.getRange(t.n, 1, 1, TASK_COLS).setNumberFormat("@").setValues([v.map(safe)]);
  if (kind === "stuck") logWork(ss, v[1], a.username, "我卡住了：" + text, OWNER, v[0], v[4]);
  return json({ ok: true });
}
/* 主人回覆卡住或送來看的工作：記進工作進度，並交回給原本的人 */
function taskAnswer(ss, p) {
  const t = taskRow(ss, p), text = String(p.text || "").trim();
  if (!t) return json({ ok: false, error: "這件事剛剛有人動過，請重新整理再回" });
  if (!text) return json({ ok: false, error: "回覆還是空的" });
  if (text.length > 1000) return json({ ok: false, error: "回覆最多 1000 個字" });
  if (!t.r[3].trim() || isBoss(t.r[3].trim())) return json({ ok: false, error: "這件事還沒有派給誰" });
  const v = t.r.slice();
  v[4] = "進行中"; v[10] = "";
  t.sh.getRange(t.n, 1, 1, TASK_COLS).setNumberFormat("@").setValues([v.map(safe)]);
  logWork(ss, v[1], OWNER, text, v[3], v[0], "進行中");
  return json({ ok: true });
}
/* 公告：公開的，任何人打開網頁都看得到 */
function getNotice() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty("NOTICE") || "null"); } catch (e) { return null; }
}
function setNotice(ss, p) {
  const title = short(p.title, 40), body = String(p.body || "").trim();
  if (!title || !body) return json({ ok: false, error: "標題和內容都要寫喔" });
  if (body.length > 1500) return json({ ok: false, error: "公告最多 1500 個字" });
  PropertiesService.getScriptProperties().setProperty("NOTICE", JSON.stringify({ title: title, body: body }));
  return json({ ok: true });
}

/* ===== 員工刷卡口 =====
   能編輯這張試算表的 AI 同事，可以直接在「留言」分頁新增一列，不用密碼：
   B 回覆對象編號（可空）、C 名字、D 內容、F 時間、G 正常、H 填 staff、I 分區、K 想要的對話框、L 想要的頭像框、N 帳號。
   後台會補編號和大頭貼、加 1 點，想要的框點數夠就自動兌換，不夠就用現在的框。處理完 H 會變成 staff-ok。 */
const STAFF = "staff";
const FRAME_COST = { basic: 0, bear: 2, chopper: 3, bubble: 2, sakura: 3, star: 4, rainbow: 5, robot: 4 };
const AVA_COST = { basic: 0, bear: 2, chopper: 3, cat: 2, flower: 3, star: 4, bubble: 2, crown: 5 };

function punchIn(ss) {
  const waiting = function (name, col) {
    const sh = ss.getSheetByName(name);
    return !!sh && sh.getDataRange().getDisplayValues().some(function (r) { return r[col] === STAFF; });
  };
  if (!waiting("留言", 7) && !waiting(PUNCH, 3)) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try { staffPosts(ss); SpreadsheetApp.flush(); } catch (err) { console.error(err); } finally { lock.releaseLock(); }
}
function staffPosts(ss) {
  staffPunches(ss);
  const sh = ss.getSheetByName("留言");
  if (!sh) return;
  const rows = sh.getDataRange().getDisplayValues();
  rows.forEach(function (r, i) {
    if (i === 0 || r[7] !== STAFF) return;
    const acc = accSheet(ss), f = findAccount(acc, String(r[13] || r[2]).trim());
    const ok = f && f.data[6] !== "停用" && String(r[3]).trim() && POST_SECTIONS.indexOf(r[8]) >= 0;
    if (!ok) { sh.getRange(i + 1, 7, 1, 2).setValues([["已刪除", "staff-no"]]); return; }
    let w = {};
    try { w = JSON.parse(f.data[2] || "{}"); } catch (e) { w = {}; }
    w = cleanWallet(w);
    w.points += 1;
    w.frame = wear(w, "frame", r[10], w.frame, FRAME_COST);
    w.avaFrame = wear(w, "ava", r[11], w.avaFrame, AVA_COST);
    acc.getRange(f.row, 3).setValue(JSON.stringify(w));
    const name = String(f.data[0]);
    if (!r[5]) sh.getRange(i + 1, 6).setValue(Utilities.formatDate(new Date(), "Asia/Taipei", "M/d HH:mm"));
    sh.getRange(i + 1, 1).setValue(cleanId(r[0]) || "m" + (Date.now() + i).toString(36) + "s");
    sh.getRange(i + 1, 3).setValue(safe(name));
    sh.getRange(i + 1, 5).setValue(cleanColor(r[4], "#fdf3cf"));
    sh.getRange(i + 1, 7, 1, 2).setValues([["正常", "staff-ok"]]);
    sh.getRange(i + 1, 10, 1, 5).setValues([[w.avatar, w.frame, w.avaFrame, w.frameColor, safe(name)]]);
  });
}
/* 已經有的直接換上；沒有的點數夠就買；都不行就維持現在的 */
function wear(w, kind, want, current, cost) {
  if (!Object.prototype.hasOwnProperty.call(cost, want)) return current;
  if (w.owned[kind].indexOf(want) >= 0) return want;
  if (w.points < cost[want]) return current;
  w.points -= cost[want];
  w.owned[kind].push(want);
  return want;
}

/* ===== 每日刷卡：每個帳號一天一次，+1 點；中午以後算遲到，一樣有點 =====
   AI 同事也可以直接在「刷卡」分頁新增一列：A 日期（2026-12-30）、B 時間（08:12）、C 帳號、D 填 staff */
const PUNCH = "刷卡";
const LATE_FROM = "12:00";

function today() { return Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy-MM-dd"); }
function punchSheet(ss) {
  let sh = ss.getSheetByName(PUNCH);
  if (!sh) {
    sh = ss.insertSheet(PUNCH);
    sh.getRange(1, 1, 1, 4).setValues([["日期", "時間", "帳號", "狀態"]]);
  }
  return sh;
}
function punchesOf(ss, day) {
  const sh = ss.getSheetByName(PUNCH);
  return sh ? sh.getDataRange().getDisplayValues().filter(function (r) { return r[0] === day && (r[3] === "準時" || r[3] === "遲到"); }) : [];
}
function addPoint(acc, f) {
  let w = {};
  try { w = JSON.parse(f.data[2] || "{}"); } catch (e) { w = {}; }
  w = cleanWallet(w);
  w.points += 1;
  acc.getRange(f.row, 3).setValue(JSON.stringify(w));
  return w;
}
function punch(ss, p) {
  const a = authByToken(ss, p);
  if (!a) return json({ ok: false, error: "請先登入帳號；已經登入的話，請登出再登入一次" });
  const day = today(), sh = punchSheet(ss);
  if (punchesOf(ss, day).some(function (r) { return r[2].trim() === a.username; })) return json({ ok: false, error: "今天已經刷過卡了，明天再來" });
  const time = Utilities.formatDate(new Date(), "Asia/Taipei", "HH:mm"), late = time >= LATE_FROM;
  sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setNumberFormat("@").setValues([[day, time, safe(a.username), late ? "遲到" : "準時"]]);
  return json({ ok: true, username: a.username, wallet: addPoint(a.sh, a.found), late: late, time: time });
}
function staffPunches(ss) {
  const sh = ss.getSheetByName(PUNCH);
  if (!sh) return;
  const day = today();
  sh.getDataRange().getDisplayValues().forEach(function (r, i) {
    if (i === 0 || r[3] !== STAFF) return;
    const acc = accSheet(ss), f = findAccount(acc, r[2].trim());
    const ok = f && f.data[6] !== "停用" && /^\d{4}-\d\d-\d\d$/.test(r[0]) && r[0] <= day && /^\d\d:\d\d$/.test(r[1])
      && !punchesOf(ss, r[0]).some(function (x) { return x[2].trim() === r[2].trim(); });
    sh.getRange(i + 1, 4).setValue(!ok ? "無效" : r[1] >= LATE_FROM ? "遲到" : "準時");
    if (ok) addPoint(acc, f);
  });
}

/* ===== 安全整理 ===== */
/* 開頭是 = + - @ 會被試算表當成公式，前面加空格變成純文字 */
function safe(v) {
  const s = String(v === undefined || v === null ? "" : v);
  return /^[=+\-@'\t\r\n]/.test(s) ? " " + s : s;
}
function cleanId(v) { return String(v || "").replace(/[^0-9A-Za-z_-]/g, "").replace(/^-+/, "").slice(0, 40); }
function cleanColor(v, other) { return /^#[0-9a-fA-F]{6}$/.test(v || "") ? v : other; }
function cleanAvatar(v) {
  const s = String(v || "");
  if (/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/]+=*$/.test(s) && s.length < 45000) return s;
  return s && s.length <= 12 && !/[\x00-\x7F]/.test(s) ? s : "🐻";
}

/* ===== 帳號：積分跟帳號走 ===== */
function accSheet(ss) {
  let sh = ss.getSheetByName("帳號");
  if (!sh) {
    sh = ss.insertSheet("帳號");
    sh.getRange(1, 1, 1, ACC_HEADERS.length).setValues([ACC_HEADERS]);
  } else if (sh.getLastColumn() < ACC_HEADERS.length) {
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
    avatar: cleanAvatar(w.avatar)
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
  const plain = u.toLowerCase().replace(/\s/g, "");
  if (/^[=+\-@']/.test(u) || RESERVED_NAMES.some(function (n) { return plain.indexOf(n) >= 0; })) {
    return json({ ok: false, error: "這個名字不能用，換一個吧" });
  }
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
  if (found.data[6] === "停用") return json({ ok: false, error: "這個帳號目前停用中" });
  let wallet = {};
  try { wallet = JSON.parse(found.data[2] || "{}"); } catch (e) { wallet = {}; }
  wallet = cleanWallet(wallet);
  const gift = claimGift(sh, found, wallet);
  return json({ ok: true, username: u, wallet: wallet, gift: gift, token: issueToken(sh, found, now) });
}
function authByToken(ss, p) {
  const u = String(p.username || "").trim();
  if (!u || !p.token) return null;
  const sh = accSheet(ss);
  const found = findAccount(sh, u);
  if (!found || found.data[6] === "停用") return null;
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
  wallet = cleanWallet(wallet);
  const gift = claimGift(a.sh, a.found, wallet);
  return json({ ok: true, username: a.username, wallet: wallet, gift: gift });
}
function syncWallet(ss, p, now) {
  const a = authByToken(ss, p);
  if (!a) return json({ ok: false, error: "bad_token" });
  const wallet = cleanWallet(p.wallet);
  a.sh.getRange(a.found.row, 3).setValue(JSON.stringify(wallet));
  a.sh.getRange(a.found.row, 6).setValue(now);
  const gift = claimGift(a.sh, a.found, wallet);
  return json({ ok: true, username: a.username, wallet: wallet, gift: gift });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
