/* =====================================================
   共用程式（學生端 index.html、公告端 admin.html 都會載入）
   ===================================================== */

/* ---------- 設定 ---------- */

// 部署 Apps Script 後，把「網頁應用程式網址」貼在這裡
const API = 'https://script.google.com/macros/s/AKfycbxSjvsWWRVfmEVmd_sLd-TQRSf90INd6nZppuZAE8gy288WjwFFzogcAx59nwWlVlDWTg/exec';

// 組別標籤顏色：[背景色, 文字色]。要新增或改名組別，記得 code.gs 的 GROUPS 也要同步改
const GROUPS = {
  公關組: ['#0F766E', '#fff'],
  研發組: ['#4F6BED', '#fff'],
  活動組: ['#F4A261', '#12332F'],
  文書組: ['#64748B', '#fff'],
  美宣組: ['#C44D7A', '#fff'],
  總務組: ['#8A6D3B', '#fff'],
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
  const [bg, fg] = GROUPS[group] || ['#888', '#fff'];
  return `<span class="tag" style="background:${bg};color:${fg}">${esc(group)}</span>`;
}


/* ---------- 呼叫後端 ---------- */

// 用 POST 傳純文字，可避開瀏覽器的 CORS 預檢，Apps Script 才收得到
async function api(action, data = {}) {
  const res = await fetch(API, { method: 'POST', body: JSON.stringify({ action, ...data }) });
  const json = await res.json();
  if (json.error) throw new Error(json.error);
  return json;
}


/* ---------- 內容清理（防止惡意程式碼）---------- */

// 只保留：粗體、項目符號、換行、螢光筆。其他標籤一律拆掉
const ALLOWED_TAGS = ['b', 'strong', 'ul', 'ol', 'li', 'br', 'div', 'p'];
const HIGHLIGHT_STYLE = /250,\s*225,\s*72|fae148/i;

function clean(html) {
  const root = new DOMParser().parseFromString('<body>' + html, 'text/html').body;

  (function walk(node) {
    [...node.childNodes].forEach((child) => {
      if (child.nodeType === 3) return;                       // 純文字，保留
      if (child.nodeType !== 1) return child.remove();        // 註解等，刪掉
      walk(child);

      const name = child.tagName.toLowerCase();
      const stripAttrs = () => [...child.attributes].forEach((a) => child.removeAttribute(a.name));

      if (ALLOWED_TAGS.includes(name)) {
        stripAttrs();
      } else if (name === 'span' && HIGHLIGHT_STYLE.test(child.getAttribute('style') || '')) {
        stripAttrs();
        child.className = 'hl';                               // 螢光筆
      } else {
        child.replaceWith(...child.childNodes);               // 其他標籤：留內容、去標籤
      }
    });
  })(root);

  return root.innerHTML;
}


/* ---------- 文字編輯器（項目符號、粗體、螢光筆）---------- */

// 用法：mkEditor(容器, 初始HTML)；之後 容器.get() 取得內容、容器.text() 取得純文字
function mkEditor(host, html = '') {
  host.innerHTML =
    '<div class="tb">' +
      '<button data-c="insertUnorderedList">• 項目</button>' +
      '<button data-c="bold"><b>B</b></button>' +
      '<button data-c="hl">螢光筆</button>' +
    '</div>' +
    '<div class="ed" contenteditable></div>';

  const ed = $('.ed', host);
  ed.innerHTML = html;

  host.querySelectorAll('button').forEach((btn) => {
    // 用 mousedown 並阻止預設，才不會讓選取的文字失焦
    btn.onmousedown = (e) => {
      e.preventDefault();
      const cmd = btn.dataset.c;

      if (cmd === 'hl') {
        // 已經是螢光筆就取消，否則套用 #FAE148
        document.execCommand('styleWithCSS', false, true);
        const isOn = /250,\s*225,\s*72/.test(document.queryCommandValue('hiliteColor'));
        document.execCommand('hiliteColor', false, isOn ? 'transparent' : '#FAE148');
        document.execCommand('styleWithCSS', false, false);
      } else {
        document.execCommand(cmd);
      }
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

// 一筆活動（近期活動清單用）
const evRow = (e) =>
  `<div class="card">${tag(e.group)}<b>${esc(e.date)}${e.end ? ' ~ ' + esc(e.end) : ''} ${esc(e.time)}</b>　${esc(e.title)}</div>`;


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
          const [bg, fg] = GROUPS[e.group] || ['#888', '#fff'];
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