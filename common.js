/* =====================================================
   共用程式（學生端 index.html、公告端 admin.html 都會載入）
   ===================================================== */

/* ---------- 設定 ---------- */

// 部署 Apps Script 後，把「網頁應用程式網址」貼在這裡
const API = 'https://script.google.com/macros/s/AKfycbw6V6t3_bT5Fq6-AKRCPaVtoT-A_zGMgS2LMlO5DZgz1Iw1K4FWscryZWfKQe1-_Gj69A/exec';

// 「全部」= 不分組（全體公告、不指定組別的意見）
const ALL = '全部';

// 組別標籤顏色：[背景色, 文字色]（低飽和、各組各自不同）
// 要新增或改名組別，記得 code.gs 的 GROUPS 也要同步改
const GROUPS = {
  公關組: ['#F1DCE0', '#8A4856'],   // 玫瑰
  研發組: ['#D8E6EC', '#3F6879'],   // 灰藍
  活動組: ['#F2E6CC', '#8A6A2A'],   // 沙金
  文書組: ['#E3DEF0', '#5E4F8A'],   // 薰衣草
  美宣組: ['#F3DDD1', '#9A5A3C'],   // 陶土
  總務組: ['#DDE8DA', '#4F6F4A'],   // 鼠尾草
  全部:   ['#E6E3DC', '#4A4F5C'],   // 暖灰（全體）
};


/* ---------- 小工具 ---------- */

const $ = (selector, parent = document) => parent.querySelector(selector);

const today = new Date().toLocaleDateString('sv');   // 格式：YYYY-MM-DD

// 轉義文字，避免使用者輸入的內容被當成 HTML 執行
const ESCAPES = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' };
const esc = (s) => String(s ?? '').replace(/[&<>"]/g, (c) => ESCAPES[c]);

const fmt = (time) =>
  new Date(time).toLocaleString('zh-TW', { dateStyle: 'medium', timeStyle: 'short', hour12: false });

// 組別小標籤
function tag(group) {
  const [bg, fg] = GROUPS[group] || ['#E5E7EB', '#4B5563'];
  return `<span class="tag" style="background:${bg};color:${fg}">${esc(group)}</span>`;
}


// 組別下拉選單的選項；selected 是預設選中的組別
const groupOptions = (selected) =>
  Object.keys(GROUPS).map((g) => `<option${g === selected ? ' selected' : ''}>${g}</option>`).join('');

// 把組別顏色變成 CSS 變數，卡片用它來上色（--gb 淡底色、--gc 主色）
function groupVars(group) {
  const [bg, fg] = GROUPS[group] || ['#E5E7EB', '#4B5563'];
  return `--gb:${bg};--gc:${fg}`;
}

// 一張公告卡片；extra 可放按鈕等額外內容
const annCard = (a, extra = '') =>
  `<div class="card ann" style="${groupVars(a.group)}">${annHTML(a)}${extra}</div>`;


/* ---------- 提示訊息（取代 alert / confirm）---------- */

// 畫面下方浮出一則訊息，3 秒後消失
function toast(message) {
  const el = document.createElement('div');
  el.className = 'toast';
  el.textContent = message;
  document.body.append(el);
  setTimeout(() => el.remove(), Math.max(3000, message.length * 180));   // 字越多停留越久
}

// 確認視窗：回傳 Promise，按「確定」得到 true，按「取消」得到 false
function ask(message) {
  return new Promise((resolve) => {
    const modal = document.createElement('div');
    modal.className = 'modal';
    modal.innerHTML =
      `<div class="card dialog"><p>${esc(message)}</p>` +
      '<div class="row" style="justify-content:center">' +
      '<button class="btn" id="yes">確定</button><button class="btn ghost" id="no">取消</button></div></div>';
    document.body.append(modal);

    const done = (answer) => { modal.remove(); resolve(answer); };
    $('#yes', modal).onclick = () => done(true);
    $('#no', modal).onclick = () => done(false);
  });
}


/* ---------- 呼叫後端 ---------- */

// 用 POST 傳純文字，可避開瀏覽器的 CORS 預檢，Apps Script 才收得到
async function api(action, data = {}) {
  let json;
  try {
    const res = await fetch(API, { method: 'POST', body: JSON.stringify({ action, ...data }) });
    json = await res.json();
  } catch (err) {
    // 網址錯誤、沒部署給「所有人」、或沒網路，都會到這裡
    throw new Error('無法連線到後端，請檢查 API 網址，以及部署的存取權是否為「所有人」');
  }
  if (json.error) throw new Error(json.error);
  return json;
}


/* ---------- 內容清理（防止惡意程式碼）---------- */

// 只保留：粗體、項目符號、換行、螢光筆。其他標籤一律拆掉
const ALLOWED_TAGS = ['b', 'strong', 'ul', 'ol', 'li', 'br', 'div', 'p'];
const OLD_HIGHLIGHT_STYLE = /250,\s*225,\s*72|fae148/i;     // 相容舊版存下來的螢光筆

function clean(html) {
  const root = new DOMParser().parseFromString('<body>' + html, 'text/html').body;

  (function walk(node) {
    [...node.childNodes].forEach((child) => {
      if (child.nodeType === 3) return;                       // 純文字，保留
      if (child.nodeType !== 1) return child.remove();        // 註解等，刪掉
      walk(child);

      const name = child.tagName.toLowerCase();
      const isHighlight = name === 'span' &&
        (child.classList.contains('hl') || OLD_HIGHLIGHT_STYLE.test(child.getAttribute('style') || ''));
      const stripAttrs = () => [...child.attributes].forEach((a) => child.removeAttribute(a.name));

      if (ALLOWED_TAGS.includes(name)) {
        stripAttrs();
      } else if (isHighlight) {
        stripAttrs();
        child.className = 'hl';                               // 螢光筆
      } else {
        child.replaceWith(...child.childNodes);               // 其他標籤：留內容、去標籤
      }
    });
  })(root);

  return root.innerHTML;
}


/* ---------- 螢光筆（自己處理選取範圍，可開關）---------- */

// 選取的文字全都已有螢光筆 → 取消；否則 → 套上螢光筆
function toggleHighlight(ed) {
  const sel = getSelection();
  if (!sel.rangeCount || sel.isCollapsed) return;
  const range = sel.getRangeAt(0);
  if (!ed.contains(range.commonAncestorContainer)) return;

  // 先記下起訖位置（切割文字節點後位置會變）
  const { startContainer, startOffset, endContainer, endOffset } = range;

  // 1. 找出選取範圍內的文字節點
  const nodes = [];
  const walker = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const n = walker.currentNode;
    const isListGap = !n.textContent.trim() && /^(UL|OL)$/.test(n.parentNode.nodeName);
    if (range.intersectsNode(n) && !isListGap) nodes.push(n);
  }
  if (nodes[0] === startContainer && startOffset >= nodes[0].length) nodes.shift();   // 起點在節點尾端 = 沒選到
  if (nodes.length && nodes.at(-1) === endContainer && endOffset <= 0) nodes.pop();   // 終點在節點開頭 = 沒選到
  if (!nodes.length) return;

  // 2. 頭尾兩個節點只選到一部分時，從選取點切開
  const first = nodes[0];
  const last = nodes.at(-1);
  const from = first === startContainer ? startOffset : 0;
  const to = last === endContainer ? endOffset : last.length;
  if (to < last.length) last.splitText(to);
  if (from > 0) nodes[0] = first.splitText(from);

  // 3. 開或關
  const inHighlight = (n) => n.parentElement.closest('.hl');
  const removing = nodes.every(inHighlight);
  const touched = [];

  nodes.forEach((n) => {
    if (removing) {
      unwrapHighlight(n);
      touched.push(n);
    } else if (!inHighlight(n)) {
      const span = document.createElement('span');
      span.className = 'hl';
      n.replaceWith(span);
      span.append(n);
      touched.push(span);
    } else {
      touched.push(n);
    }
  });

  // 4. 還原選取範圍，方便連續操作
  const after = document.createRange();
  after.setStartBefore(touched[0]);
  after.setEndAfter(touched.at(-1));
  sel.removeAllRanges();
  sel.addRange(after);
}

// 只拿掉這一段文字的螢光筆；同一個螢光筆裡的前後文字保留螢光筆
function unwrapHighlight(node) {
  const span = node.parentElement.closest('.hl');

  if (node.parentNode === span) {
    const before = span.cloneNode(false);
    const behind = span.cloneNode(false);
    while (span.firstChild !== node) before.append(span.firstChild);
    while (node.nextSibling) behind.append(node.nextSibling);
    if (before.firstChild) span.before(before);
    if (behind.firstChild) span.after(behind);
    span.replaceWith(node);
  } else {
    span.replaceWith(...span.childNodes);                     // 文字被包在粗體等標籤裡：整段取消
  }
}


/* ---------- 文字編輯器（項目符號、粗體、螢光筆）---------- */

const SVG = (inner) =>
  `<svg viewBox="0 0 24 24" width="19" height="19" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${inner}</svg>`;

const ICON = {
  list: SVG('<circle cx="5" cy="7" r="1" fill="currentColor"/><circle cx="5" cy="12" r="1" fill="currentColor"/><circle cx="5" cy="17" r="1" fill="currentColor"/><path d="M10 7h10M10 12h10M10 17h10"/>'),
  bold: '<b style="font-size:18px;line-height:1">B</b>',
  pen:  SVG('<path d="M4 21h16" stroke="#FAE148" stroke-width="4"/><path d="M14.5 4.5l5 5L11 18H6v-5z"/>'),
};

// 用法：mkEditor(容器, 初始HTML)；之後 容器.get() 取得內容、容器.text() 取得純文字
function mkEditor(host, html = '') {
  host.innerHTML =
    '<div class="tb">' +
      `<button type="button" data-c="insertUnorderedList" title="項目符號" aria-label="項目符號">${ICON.list}</button>` +
      `<button type="button" data-c="bold" title="粗體" aria-label="粗體">${ICON.bold}</button>` +
      `<button type="button" data-c="hl" title="螢光筆" aria-label="螢光筆">${ICON.pen}</button>` +
    '</div>' +
    '<div class="ed" contenteditable></div>';

  const ed = $('.ed', host);
  ed.innerHTML = html;

  host.querySelectorAll('button').forEach((btn) => {
    // 用 mousedown 並阻止預設，才不會讓選取的文字失焦
    btn.onmousedown = (e) => {
      e.preventDefault();
      if (btn.dataset.c === 'hl') toggleHighlight(ed);
      else document.execCommand(btn.dataset.c);
    };
  });

  // 貼上時只留純文字，避免帶入 Word／網頁的雜亂格式
  ed.onpaste = (e) => {
    e.preventDefault();
    document.execCommand('insertText', false, e.clipboardData.getData('text/plain'));
  };

  host.get  = () => clean(ed.innerHTML).trim();
  host.text = () => ed.innerText.trim();
}


/* ---------- 公告、活動的顯示 ---------- */

// 一則公告的內容（標籤、時間、標題、內文、附圖）
function annHTML(a) {
  const images = JSON.parse(a.imgs || '[]')
    .map((id) => `<img loading="lazy" src="https://lh3.googleusercontent.com/d/${esc(id)}">`)
    .join('');

  return (
    tag(a.group) +
    `<span class="meta">${fmt(a.created)}${a.updated !== a.created ? ' · 已編輯' : ''}</span>` +
    `<h3>${esc(a.title)}</h3>` +
    `<div class="body">${clean(a.body)}</div>` +
    (images ? `<div class="imgs">${images}</div>` : '')
  );
}

// 一筆活動（近期活動清單用）；extra 可放按鈕
const evRow = (e, extra = '') =>
  `<div class="card ann" style="${groupVars(e.group)}">${tag(e.group)}<b>${esc(e.date)}${e.end ? ' ~ ' + esc(e.end) : ''} ${esc(e.time)}</b>　${esc(e.title)}${extra}</div>`;


/* ---------- 行事曆（純 HTML/CSS 製作）---------- */

function cal(host, events) {
  const view = new Date();
  view.setDate(1);

  function draw() {
    const year = view.getFullYear();
    const month = view.getMonth();
    const firstWeekday = view.getDay();
    const daysInMonth = new Date(year, month + 1, 0).getDate();

    // 標題列與星期
    let html =
      `<div class="ch"><button id="pv">‹</button><b>${year} 年 ${month + 1} 月</b><button id="nx">›</button></div>` +
      '<div class="cg">' +
      [...'日一二三四五六'].map((w) => `<i class="wd">${w}</i>`).join('') +
      '<i></i>'.repeat(firstWeekday);                          // 月初前的空格

    // 每一天
    for (let day = 1; day <= daysInMonth; day++) {
      const date = `${year}-${String(month + 1).padStart(2, 0)}-${String(day).padStart(2, 0)}`;

      const bars = events
        .filter((e) => e.date <= date && date <= (e.end || e.date))
        .map((e) => {
          const [bg, fg] = GROUPS[e.group] || ['#E5E7EB', '#4B5563'];
          return `<em style="background:${bg};color:${fg}" title="${esc(e.time + ' ' + e.title)}">${esc(e.title)}</em>`;
        })
        .join('');

      html += `<div class="cd${date === today ? ' td' : ''}"><span>${day}</span>${bars}</div>`;
    }

    host.innerHTML = html + '</div>';
    $('#pv', host).onclick = () => { view.setMonth(month - 1); draw(); };
    $('#nx', host).onclick = () => { view.setMonth(month + 1); draw(); };
  }

  draw();
}