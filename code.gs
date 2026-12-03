// 貼到「Google 試算表 > 擴充功能 > Apps Script」。
// 專案設定 > 指令碼屬性：新增 ADMIN_PASSWORD（幹部密碼只存在這裡）。先執行一次 setup() 並授權，再部署為網頁應用程式（執行身分：我；存取權：所有人）。
const GROUPS=['公關組','研發組','活動組','文書組','美宣組','總務組'];
const S={'公告區':['id','group','title','body','imgs','created','updated'],'意見區':['id','created','title','name','body'],'活動區':['id','date','end','time','title','group']};
const P=PropertiesService.getScriptProperties(),C=CacheService.getScriptCache();
function sh(n){const ss=SpreadsheetApp.getActive();let s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.appendRow(S[n])}return s}
function setup(){Object.keys(S).forEach(sh);DriveApp.getRootFolder()}
function rows(n){return sh(n).getDataRange().getValues().slice(1).map((r,i)=>{const o={_r:i+2};S[n].forEach((k,j)=>o[k]=String(r[j]));return o})}
function save(n,o,keys){const L=LockService.getScriptLock();L.waitLock(10000);try{
 const H=S[n],ex=o.id&&rows(n).find(x=>x.id==o.id),now=new Date().toISOString(),rec=ex||{id:Utilities.getUuid(),created:now};
 keys.forEach(k=>rec[k]=String(o[k]??'').slice(0,20000));rec.updated=ex?now:rec.created;
 sh(n).getRange(ex?ex._r:sh(n).getLastRow()+1,1,1,H.length).setNumberFormat('@').setValues([H.map(k=>rec[k]??'')])}finally{L.releaseLock()}}
const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
function doGet(){return out({ok:1})}
function doPost(e){try{return out(run(JSON.parse(e.postData.contents)))}catch(x){return out({error:x.message})}}
function run(q){const a=q.action;
 if(a=='list')return{announcements:rows('公告區').reverse(),events:rows('活動區')};
 if(a=='feedback'){if(!q.title||!q.name||!q.body)throw Error('請填寫完整');save('意見區',{title:q.title.slice(0,100),name:q.name.slice(0,50),body:q.body},['title','name','body']);return{ok:1}}
 if(a=='login'){const f=+C.get('fail')||0;if(f>=5)throw Error('嘗試次數過多，請 10 分鐘後再試');
  if(q.password!==P.getProperty('ADMIN_PASSWORD')){C.put('fail',String(f+1),600);throw Error('密碼錯誤')}
  const t=Utilities.getUuid();C.put('t_'+t,'1',21600);return{token:t}}
 if(!C.get('t_'+q.token))throw Error('登入已過期，請重新登入');
 if(a=='saveAnn'){if(!GROUPS.includes(q.group)||!q.title||!q.body)throw Error('資料不完整');save('公告區',q,['group','title','body','imgs']);return{ok:1}}
 if(a=='saveEvent'){if(!q.date||!q.title)throw Error('資料不完整');save('活動區',q,['date','end','time','title','group']);return{ok:1}}
 if(a=='del'){const n={ann:'公告區',event:'活動區',fb:'意見區'}[q.kind],r=rows(n).find(x=>x.id==q.id);if(r)sh(n).deleteRow(r._r);return{ok:1}}
 if(a=='listFb')return{items:rows('意見區').reverse()};
 if(a=='upload'){const it=DriveApp.getFoldersByName('學生會公告圖片'),f=it.hasNext()?it.next():DriveApp.createFolder('學生會公告圖片');
  const file=f.createFile(Utilities.newBlob(Utilities.base64Decode(q.data),'image/jpeg','img_'+Date.now()+'.jpg'));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK,DriveApp.Permission.VIEW);return{id:file.getId()}}
 throw Error('未知操作')}
