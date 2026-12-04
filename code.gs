/* =====================================================
   學生會公告系統 — 後端（Google Apps Script）

   使用方式：
   1. 在 Google 試算表點「擴充功能 > Apps Script」，貼上本檔案
   2. 「專案設定 > 指令碼屬性」新增 ADMIN_PASSWORD（幹部密碼只存在這裡）
   3. 執行一次 setup() 並授權（會建立三個工作表）
   4. 「部署 > 新增部署作業 > 網頁應用程式」
      執行身分：我　存取權：所有人
   5. 之後改程式要「部署 > 管理部署作業 > 編輯 > 新版本」，網址不會變
   ===================================================== */

/* ---------- 設定 ---------- */

// 組別名單（要與 common.js 的 GROUPS 一致）
// 「全部」= 不分組（全體公告、不指定組別的意見）
const GROUPS = ['公關組', '研發組', '活動組', '文書組', '美宣組', '總務組', '全部'];

// 工作表名稱 → 欄位（第一列標題就是這些英文欄位名）
const SHEETS = {
  '公告區': ['id', 'group', 'title', 'body', 'imgs', 'created', 'updated'],
  '意見區': ['id', 'created', 'title', 'name', 'body', 'group', 'studentId'],   // 後兩欄是新加的，舊資料這兩格會是空的
  '活動區': ['id', 'date', 'end', 'time', 'title', 'group'],
};

const MAX_LOGIN_FAILS = 5;          // 密碼錯幾次會鎖
const LOCK_SECONDS    = 600;        // 鎖多久（秒）
const SESSION_SECONDS = 21600;      // 登入有效時間（秒，6 小時）
const LIST_CACHE_SECONDS = 300;     // 公告列表的快取時間（寫入時會立刻清掉，所以不會看到舊資料）
const IMAGE_FOLDER    = '學生會公告圖片';

const props = PropertiesService.getScriptProperties();
const cache = CacheService.getScriptCache();


/* ---------- 入口 ---------- */

function setup() {
  // 建立工作表，並把標題列更新成最新欄位（改版後請再執行一次）
  Object.keys(SHEETS).forEach((name) => {
    getSheet(name).getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]);
  });
  DriveApp.getRootFolder();         // 觸發雲端硬碟授權
}

function doGet() {
  return output({ ok: 1 });
}

function doPost(e) {
  try {
    return output(handle(JSON.parse(e.postData.contents)));
  } catch (err) {
    return output({ error: err.message });
  }
}

function output(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


/* ---------- 動作分派 ---------- */

function handle(q) {
  const action = q.action;

  // ===== 不需登入（學生端）=====
  if (action === 'list') return listAll();

  if (action === 'feedback') {
    const studentId = String(q.studentId || '').trim();
    if (!q.title || !q.name || !q.body) throw new Error('請填寫完整');
    if (!/^[A-Za-z0-9]{3,20}$/.test(studentId)) throw new Error('學號格式不正確');

    saveRow('意見區', {
      title: q.title.slice(0, 100),
      name: q.name.slice(0, 50),
      studentId,
      group: GROUPS.includes(q.group) ? q.group : '全部',
      body: q.body,
    }, ['title', 'name', 'studentId', 'group', 'body']);
    return { ok: 1 };
  }

  if (action === 'login') return login(q.password);

  // ===== 以下都需要登入 =====
  if (!cache.get('t_' + q.token)) throw new Error('登入已過期，請重新登入');

  if (action === 'saveAnn') {
    if (!GROUPS.includes(q.group) || !q.title || !q.body) throw new Error('資料不完整');
    saveRow('公告區', q, ['group', 'title', 'body', 'imgs']);
    return { ok: 1 };
  }

  if (action === 'saveEvent') {
    if (!q.date || !q.title) throw new Error('資料不完整');
    saveRow('活動區', q, ['date', 'end', 'time', 'title', 'group']);
    return { ok: 1 };
  }

  if (action === 'del') {
    const name = { ann: '公告區', event: '活動區', fb: '意見區' }[q.kind];
    if (!name) throw new Error('未知操作');
    deleteRow(name, q.id);
    return { ok: 1 };
  }

  if (action === 'listFb') return { items: readRows('意見區').reverse() };

  if (action === 'upload') return { id: uploadImage(q.data) };

  throw new Error('未知操作');
}


/* ---------- 登入 ---------- */

function login(password) {
  const fails = Number(cache.get('fail')) || 0;
  if (fails >= MAX_LOGIN_FAILS) throw new Error('密碼錯誤次數過多，請 10 分鐘後再試');

  // 兩邊都去掉頭尾空白，避免貼上密碼時多帶了空格
  const correct = String(props.getProperty('ADMIN_PASSWORD') || '').trim();
  if (!correct) throw new Error('後端還沒設定 ADMIN_PASSWORD（專案設定 > 指令碼屬性）');

  if (String(password || '').trim() !== correct) {
    cache.put('fail', String(fails + 1), LOCK_SECONDS);
    throw new Error('密碼錯誤（還能嘗試 ' + (MAX_LOGIN_FAILS - fails - 1) + ' 次）');
  }

  cache.remove('fail');                       // 登入成功就清掉錯誤次數
  const token = Utilities.getUuid();
  cache.put('t_' + token, '1', SESSION_SECONDS);
  return { token };
}


/* ---------- 試算表讀寫 ---------- */

const sheets = {};                            // 同一次執行只開一次工作表（開表很慢）

// 取得工作表，沒有就自動建立並寫入標題列
function getSheet(name) {
  if (!sheets[name]) {
    const ss = SpreadsheetApp.getActive();
    let sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      sheet.appendRow(SHEETS[name]);
    }
    sheets[name] = sheet;
  }
  return sheets[name];
}

// 讀出所有資料列，每列變成物件
function readRows(name) {
  const sheet = getSheet(name);
  const cols = SHEETS[name];
  const last = sheet.getLastRow();
  if (last < 2) return [];

  return sheet.getRange(2, 1, last - 1, cols.length).getValues().map((values) => {
    const obj = {};
    cols.forEach((key, i) => { obj[key] = String(values[i]); });
    return obj;
  });
}

// 公告＋活動列表。先看快取，沒有才讀試算表
function listAll() {
  const hit = cache.get('list');
  if (hit) return JSON.parse(hit);

  const data = { announcements: readRows('公告區').reverse(), events: readRows('活動區') };
  try { cache.put('list', JSON.stringify(data), LIST_CACHE_SECONDS); } catch (err) { /* 資料太大放不進快取就算了 */ }
  return data;
}

// 只讀 id 那一欄來找列號（比讀整張表快很多），找不到回傳 0
function findRow(name, id) {
  const sheet = getSheet(name);
  const last = sheet.getLastRow();
  if (last < 2 || !id) return 0;

  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] == id) return i + 2;
  }
  return 0;
}

// 新增或更新一列；fields 是允許寫入的欄位
function saveRow(name, q, fields) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);                       // 避免兩人同時寫入互相覆蓋
  try {
    const cols = SHEETS[name];
    const sheet = getSheet(name);
    const now = new Date().toISOString();

    let row = findRow(name, q.id);
    let rec;

    if (row) {                                // 更新：先讀出這一列，保留建立時間
      const values = sheet.getRange(row, 1, 1, cols.length).getValues()[0];
      rec = {};
      cols.forEach((key, i) => { rec[key] = values[i]; });
      rec.updated = now;
    } else {                                  // 新增：網頁端先產生的 id 如果格式正確就沿用
      const id = /^[\w-]{8,64}$/.test(q.id || '') ? q.id : Utilities.getUuid();
      rec = { id, created: now, updated: now };
      row = sheet.getLastRow() + 1;
    }

    fields.forEach((key) => { rec[key] = String(q[key] ?? '').slice(0, 20000); });

    sheet.getRange(row, 1, 1, cols.length)
      .setNumberFormat('@')                   // 設成純文字，日期才不會被自動轉格式
      .setValues([cols.map((key) => rec[key] ?? '')]);

    cache.remove('list');
  } finally {
    lock.releaseLock();
  }
}

function deleteRow(name, id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const row = findRow(name, id);
    if (row) getSheet(name).deleteRow(row);
    cache.remove('list');
  } finally {
    lock.releaseLock();
  }
}


/* ---------- 圖片上傳 ---------- */

// 存進 Google 雲端硬碟，並開放「知道連結的人可檢視」，回傳檔案 ID
function uploadImage(base64) {
  const folders = DriveApp.getFoldersByName(IMAGE_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(IMAGE_FOLDER);

  const blob = Utilities.newBlob(Utilities.base64Decode(base64), 'image/jpeg', 'img_' + Date.now() + '.jpg');
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}