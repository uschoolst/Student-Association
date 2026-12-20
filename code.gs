/* =====================================================
   學生會公告系統 — 後端（Google Apps Script）

   使用方式：
   1. 在 Google 試算表點「擴充功能 > Apps Script」，貼上本檔案
   2. 「專案設定 > 指令碼屬性」新增 ADMIN_PASSWORD（幹部密碼只存在這裡）
   3. 執行一次 setup() 並授權（會建立三個工作表）
   4. 「部署 > 新增部署作業 > 網頁應用程式」
      執行身分：我　存取權：所有人
   5. （Email 功能）到「專案設定 > 指令碼屬性」可新增：
        SITE_URL  = 學生端網址（寄出的信會附「到公告網站查看」按鈕，可不填）
        REPLY_TO  = 收到回信的信箱（可不填）
      收件人 Email 請貼在試算表的「收件名單」工作表（第一欄 email）
   6. 之後改程式要「部署 > 管理部署作業 > 編輯 > 新版本」，網址不會變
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
  '收件名單': ['email', 'name'],            // 全校 Email 名單（name 可空白）
};

const MAX_LOGIN_FAILS = 5;          // 密碼錯幾次會鎖
const LOCK_SECONDS    = 600;        // 鎖多久（秒）
const SESSION_SECONDS = 21600;      // 登入有效時間（秒，6 小時）
const LIST_CACHE_SECONDS = 300;     // 公告列表的快取時間（寫入時會立刻清掉，所以不會看到舊資料）
const IMAGE_FOLDER    = '學生會公告圖片';
const MAIL_BATCH     = 50;          // 每封信最多密件收件人數（Google 限制每封最多 50 人）
const MAIL_SENDER    = '學生會公告系統';   // 收件人看到的寄件人名稱

const props = PropertiesService.getScriptProperties();
const cache = CacheService.getScriptCache();


/* ---------- 入口 ---------- */

function setup() {
  // 建立工作表，並把標題列更新成最新欄位（改版後請再執行一次）
  Object.keys(SHEETS).forEach((name) => {
    getSheet(name).getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]);
  });
  DriveApp.getRootFolder();         // 觸發雲端硬碟授權
  MailApp.getRemainingDailyQuota(); // 觸發寄信授權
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
    // 勾選「寄 Email」才寄；寄信失敗不影響公告本身，錯誤原因會回傳給前端顯示
    return q.mail ? { ok: 1, mail: sendAnnouncementMail(q) } : { ok: 1 };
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

  if (action === 'mailInfo') {
    const count = getRecipients().length;
    return { count, need: count + Math.ceil(count / MAIL_BATCH), remaining: MailApp.getRemainingDailyQuota() };
  }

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


/* ---------- 寄 Email ---------- */

// 讀出「收件名單」的 Email（去掉空白、格式錯誤、重複的）
function getRecipients() {
  const sheet = getSheet('收件名單');
  const last = sheet.getLastRow();
  if (last < 2) return [];

  const seen = {};
  return sheet.getRange(2, 1, last - 1, 1).getValues()
    .map((row) => String(row[0]).trim().toLowerCase())
    .filter((email) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) && !seen[email] && (seen[email] = true));
}

// 以密件副本（BCC）分批寄給全校，收件人看不到彼此的信箱。回傳 { sent } 或 { sent, error }
function sendAnnouncementMail(a) {
  let sent = 0;
  try {
    const list = getRecipients();
    if (!list.length) return { sent, error: '收件名單是空的（請在「收件名單」工作表貼上 Email）' };

    const need = list.length + Math.ceil(list.length / MAIL_BATCH);   // 每封信的「收件人」也算一個額度
    const remaining = MailApp.getRemainingDailyQuota();
    if (need > remaining) return { sent, error: '今日寄信額度不足（需要 ' + need + '、剩 ' + remaining + '）' };

    const options = {
      to: Session.getEffectiveUser().getEmail(),
      subject: ('【學生會公告】' + a.group + '｜' + a.title).replace(/[\r\n]+/g, ' '),
      htmlBody: buildMail(a),
      body: a.title + '\n\n' + htmlToText(a.body),
      name: MAIL_SENDER,
    };
    const replyTo = props.getProperty('REPLY_TO');
    if (replyTo) options.replyTo = replyTo;

    for (let i = 0; i < list.length; i += MAIL_BATCH) {
      const batch = list.slice(i, i + MAIL_BATCH);
      MailApp.sendEmail(Object.assign({}, options, { bcc: batch.join(',') }));
      sent += batch.length;
    }
    return { sent };
  } catch (err) {
    return { sent, error: err.message };
  }
}

// 信件版型（信箱不支援細螢光筆，所以螢光筆改成整塊黃底）
function buildMail(a) {
  const siteUrl = props.getProperty('SITE_URL') || '';
  const time = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm');

  let ids = [];
  try { ids = JSON.parse(a.imgs || '[]'); } catch (err) { /* 沒有附圖 */ }
  const images = ids
    .filter((id) => /^[\w-]+$/.test(id))
    .map((id) => '<img src="https://lh3.googleusercontent.com/d/' + id + '" style="max-width:100%;border-radius:8px;margin-top:10px">')
    .join('');

  const button = siteUrl
    ? '<p style="margin:24px 0 0"><a href="' + escapeHtml(siteUrl) + '" style="display:inline-block;padding:10px 22px;border-radius:10px;background:#5C6F91;color:#fff;text-decoration:none">到公告網站查看</a></p>'
    : '';

  return '<div style="max-width:600px;margin:0 auto;font-family:\'Noto Sans TC\',\'Microsoft JhengHei\',sans-serif;color:#2B3445;line-height:1.75">' +
    '<div style="padding:16px 22px;background:#2F3A52;color:#fff;border-radius:14px 14px 0 0;font-size:15px;letter-spacing:.08em">學生會公告</div>' +
    '<div style="padding:22px;border:1px solid #E6E3DC;border-top:0;border-radius:0 0 14px 14px">' +
      '<div style="font-size:13px;color:#7A8294">' + escapeHtml(a.group) + '　' + time + '</div>' +
      '<h2 style="margin:6px 0 12px;font-size:20px;color:#2F3A52">' + escapeHtml(a.title) + '</h2>' +
      '<div>' + cleanMailHtml(a.body) + '</div>' + images + button +
    '</div>' +
    '<p style="font-size:12px;color:#7A8294;text-align:center">這是學生會公告系統自動寄出的通知信</p></div>';
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

// 只留下粗體、項目符號、換行、螢光筆，其他標籤一律去掉
function cleanMailHtml(html) {
  return String(html).replace(/<\/?([a-z0-9]+)[^>]*>/gi, (tag, name) => {
    name = name.toLowerCase();
    const closing = tag.charAt(1) === '/';
    if (name === 'span') return closing ? '</span>' : (/class="hl"/.test(tag) ? '<span style="background-color:#FAE148;">' : '<span>');
    if (['b', 'strong', 'ul', 'ol', 'li', 'br', 'div', 'p'].indexOf(name) >= 0) return closing ? '</' + name + '>' : '<' + name + '>';
    return '';
  });
}

// 純文字版本（給不支援 HTML 的信箱）
function htmlToText(html) {
  return String(html).replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li)>/gi, '\n').replace(/<[^>]+>/g, '');
}