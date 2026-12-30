/**
 * 師大附中美術班｜教師專用入校活動管理
 * 部署成 Web app：Execute as me / Who has access: Only myself.
 * 不要以 Anyone 向外部署教師後台；公開的是個別 Google 報名表。
 * 所有報名資料保存在表單及私人試算表；未呼叫外部服務。
 */
const TITLE = '師大附中美術班｜教師專用入校活動管理';
const EVENT_KEY = 'hsnu_art_entry_event_v1_';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const ROLE_OPTIONS = ['校友','校外人士','校外師生','校內學生','校內教師'];
const EXTERNAL = ['校友','校外人士','校外師生'];
const PAGE_SIZE = 19;
// Install-time setting: user pastes the Drive folder ID (not a password).
const STORAGE_FOLDER_ID = '';

function guard_() {
  const active = Session.getActiveUser().getEmail();
  const owner = Session.getEffectiveUser().getEmail();
  if (!active || !owner || active.toLowerCase() !== owner.toLowerCase()) throw Error('教師後台僅限部署者自己的 Google 帳戶。');
}
function text_(value) {return String(value == null ? '' : value).trim();}
function clean_(value,n,label) {
  const s=text_(value).replace(/[\r\n]+/g,' ');
  if ([...s].length>n) throw Error(label+'超過 '+n+' 字');
  return s;
}
function privateFolder_(id) {
  if(!id)throw Error('尚未設定雲端資料夾，請在 Code.gs 的 STORAGE_FOLDER_ID 貼入資料夾 ID。');
  const f=DriveApp.getFolderById(id);
  const owner=Session.getEffectiveUser().getEmail().toLowerCase();
  const other=[...f.getEditors(),...f.getViewers()].some(u=>String(u.getEmail()||'').toLowerCase()!==owner);
  if (f.getSharingAccess()!==DriveApp.Access.PRIVATE || other || String(f.getOwner()?.getEmail()||'').toLowerCase()!==owner) throw Error('資料夾並非僅管理帳戶所有，請確認分享權限後再操作。');
  return f;
}
function date_(slot) {
  const m=text_(slot).match(/^(\d{4})-(\d\d)-(\d\d)(?:\s|$)/);
  if(!m)throw Error('時段需以 YYYY-MM-DD 開頭，例如 2027-01-11 14:00–16:00');
  const y=Number(m[1]),mo=Number(m[2]),d=Number(m[3]);
  if(y<2020||y>2150||mo<1||mo>12||d<1||d>new Date(y,mo,0).getDate())throw Error('日期不合法：'+m[0]);
  return {iso:m[1]+'-'+m[2]+'-'+m[3],roc:(y-1911)+'.'+mo+'.'+d};
}
function events_(){
  return Object.entries(PropertiesService.getUserProperties().getProperties()).filter(([key])=>key.startsWith(EVENT_KEY)).map(([,value])=>JSON.parse(value)).sort((a,b)=>b.created.localeCompare(a.created));
}
function event_(id) {
  const v=events_().find(e=>e.id===id);
  if(!v)throw Error('無此活動，請返回活動列表。');
  return v;
}
function doGet() {
  guard_();
  return HtmlService.createHtmlOutput(HTML).setTitle(TITLE);
}
function listActivities(){
  guard_();
  return events_().map(e=>({id:e.id,title:e.title,slots:e.slots,created:e.created,formUrl:e.formUrl,editUrl:e.editUrl,sheetUrl:e.sheetUrl,folderUrl:e.folderUrl}));
}
function createActivity(input) {
  guard_();
  const title=clean_(input.title,80,'活動名稱');
  if(!title)throw Error('請填活動名稱。');
  const location=clean_(input.location,80,'地點');
  const slots=[...new Set(String(input.slots||'').split(/\r?\n/).map(text_).filter(Boolean))];
  if(!slots.length||slots.length>60)throw Error('請填 1 到 60 個開放時段，每行一個。');
  slots.forEach(s=>{date_(s);if(s.length>100)throw Error('時段字數太長。');});
  if(JSON.stringify(slots).length>6500)throw Error('活動時段資料太多，請分為數個活動。');
  const detail=String(input.detail||'').trim();
  if(detail.length>1500)throw Error('活動說明最多 1500 字。');
  const lock=LockService.getUserLock(); lock.waitLock(25000);
  try {
    const parent=privateFolder_(STORAGE_FOLDER_ID);
    const list=events_();
    if(list.length>=80)throw Error('活動設定已達 80 筆，請先另建管理專案保存後續活動。');
    const event={id:Utilities.getUuid(),title,slots,location,created:new Date().toISOString(),fields:{},mixed:!!input.mixed};
    const form=FormApp.create('師大附中美術班｜'+title+' 入校登記',false);
    event.formId=form.getId();event.editUrl=form.getEditUrl();
    form.setDescription([
      location?'活動地點：'+location:'',
      detail,
      '請登入 Google 帳戶填寫。每個帳戶每場活動限填一次；一位參加者一份報名。',
      '資料僅供本次入校申請、活動管理及必要聯繫，由美術班承辦老師使用。請勿填寫身分證、金融等不必要的個人資料。',
      '填寫不代表已獲准入校，實際依校方審核及公告為準。'
    ].filter(Boolean).join('\n\n'));
    form.setLimitOneResponsePerUser(true).setCollectEmail(false).setPublishingSummary(false).setAllowResponseEdits(false).setConfirmationMessage('已收到報名。入校仍須經學校程序確認。');
    const folder=parent.createFolder(title+'｜'+date_(slots[0]).iso);
    event.folderId=folder.getId();event.folderUrl=folder.getUrl();
    DriveApp.getFileById(event.formId).moveTo(folder);
    event.fields.name=form.addTextItem().setTitle('姓名').setRequired(true).getId();
    if(event.mixed)event.fields.identity=form.addMultipleChoiceItem().setTitle('參加者身分').setChoiceValues(ROLE_OPTIONS).setRequired(true).getId();
    if(input.phone)event.fields.phone=form.addTextItem().setTitle('聯絡電話（供活動必要聯繫）').setRequired(false).getId();
    event.fields.slots=form.addCheckboxItem().setTitle('參觀時間／入校時段').setChoiceValues(slots).setRequired(true).setHelpText('可以複選；同一天的多時段僅列一次入校名單。').getId();
    event.fields.plate=form.addTextItem().setTitle('備註／車號（選填）').setHelpText('不超過 25 字；不開車可留白。填寫車號不等於已核准停車。').setRequired(false).getId();
    const spreadsheet=SpreadsheetApp.create('師大附中美術班｜'+title+' 報名回覆');
    event.sheetId=spreadsheet.getId(); event.sheetUrl=spreadsheet.getUrl();
    DriveApp.getFileById(event.sheetId).moveTo(folder);
    form.setDestination(FormApp.DestinationType.SPREADSHEET,event.sheetId);
    form.setPublished(true);form.setAcceptingResponses(true);
    event.formUrl=form.getPublishedUrl();
    PropertiesService.getUserProperties().setProperty(EVENT_KEY+event.id,JSON.stringify(event));
    return {id:event.id,title:event.title,formUrl:event.formUrl,editUrl:event.editUrl,sheetUrl:event.sheetUrl,folderUrl:event.folderUrl};
  } finally {lock.releaseLock();}
}
function getRows_(event,responses) {
  const rows=[],issues=[],duplicates=[],seen=new Set();
  let responseCount=0,inside=0;
  for(const response of responses){
    responseCount++;
    const vals={};for(const ir of response.getItemResponses())vals[String(ir.getItem().getId())]=ir.getResponse();
    const person=text_(vals[String(event.fields.name)]);
    const role=event.mixed?text_(vals[String(event.fields.identity)]):'校外參觀者';
    if(event.mixed&&!EXTERNAL.includes(role)){if(ROLE_OPTIONS.includes(role))inside++;else issues.push('有未辨認的身分：'+person);continue;}
    try {
      const name=clean_(person,16,'姓名'),note=clean_(vals[String(event.fields.plate)],25,'備註／車號');
      if(!name||/^\d+$/.test(name))throw Error('姓名空白或無效');
      const chosen=vals[String(event.fields.slots)];
      const slots=Array.isArray(chosen)?chosen:[chosen];
      if(!slots.length||!slots[0])throw Error('沒有選擇時段');
      const unique=new Set();
      for(const slot of slots){
        if(!event.slots.includes(slot))throw Error('時段不在原活動設定');
        const date=date_(slot);
        if(unique.has(date.iso))continue;unique.add(date.iso);
        const key=response.getId()+'|'+date.iso;
        const dup=name+'|'+date.iso;
        if(seen.has(dup))duplicates.push(name+'／'+date.roc);seen.add(dup);
        rows.push({key,date:date.roc,iso:date.iso,name,note,role});
      }
    }catch(e){issues.push((person||'未填姓名')+'：'+e.message);}
  }
  rows.sort((a,b)=>a.iso.localeCompare(b.iso));
  return {rows,issues,duplicates,responseCount,inside};
}
function previewActivity(id){
  guard_();
  const event=event_(id);
  privateFolder_(STORAGE_FOLDER_ID);privateFolder_(event.folderId);
  return getRows_(event,FormApp.openById(event.formId).getResponses());
}
function setActivityOpen(id,open){
  guard_();const event=event_(id);
  const form=FormApp.openById(event.formId); form.setAcceptingResponses(!!open);
  return form.isAcceptingResponses();
}
function xmlEscape_(s){return String(s).replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[ch]));}
function cellXml_(cell,value){
  const pr=cell.match(/<w:tcPr(?=[\s>])[^>]*>[\s\S]*?<\/w:tcPr>/);
  if(!pr)throw Error('Word 範本欄位屬性不符，停止輸出');
  const head=cell.match(/^<w:tc(?=[\s>])[^>]*>/)[0];
  let props=pr[0].replace(/<w:vAlign\b[^>]*\/>/g,'');
  props=props.replace('</w:tcPr>','<w:vAlign w:val="center"/></w:tcPr>');
  const body='<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="290" w:lineRule="exact"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="DFKai-SB" w:hAnsi="DFKai-SB" w:eastAsia="標楷體" w:cs="DFKai-SB"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr><w:t xml:space="preserve">'+xmlEscape_(value)+'</w:t></w:r></w:p>';
  return head+props+body+'</w:tc>';
}
function entryXml_(xml,rows){
  if(rows.length>PAGE_SIZE)throw Error('單張不得超過 19 人次');
  const tbl=xml.match(/<w:tbl(?=[\s>])[^>]*>[\s\S]*?<\/w:tbl>/);
  if(!tbl)throw Error('找不到原版入校表格');
  let n=0;
  const table=tbl[0].replace(/<w:tr(?=[\s>])[^>]*>[\s\S]*?<\/w:tr>/g,row=>{
    const cells=row.match(/<w:tc(?=[\s>])[^>]*>[\s\S]*?<\/w:tc>/g);
    if(!cells||cells.length!==3)throw Error('入校 Word 表格欄數不符');
    if(n===0){
      const headers=cells.map(c=>[...c.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(m=>m[1]).join('').replace(/\s/g,''));
      if(headers.join('|')!=='日期|姓名|備註(車號)')throw Error('原始表格標題已改變，停止輸出');
      n++;return row;
    }
    const data=rows[n-1];n++;
    if(!data)return row;
    const vals=[data.date,data.name,data.note];
    let i=0;
    return row.replace(/<w:tc(?=[\s>])[^>]*>[\s\S]*?<\/w:tc>/g,cell=>{
      if([...cell.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].some(m=>m[1].trim()))throw Error('預期的空白儲存格已有內容，停止輸出');
      return cellXml_(cell,vals[i++]);
    });
  });
  if(n!==20)throw Error('原版表格應為 1 個標題列＋19 個名單列');
  return xml.slice(0,tbl.index)+table+xml.slice(tbl.index+tbl[0].length);
}
function word_(rows,name){
  const blank=Utilities.newBlob(Utilities.base64Decode(ENTRY_TEMPLATE),'application/zip','template.zip');
  const files=Utilities.unzip(blank);
  let found=false;
  const entries=files.map(f=>{
    if(f.getName()!=='word/document.xml')return f;
    found=true;return Utilities.newBlob(entryXml_(f.getDataAsString('UTF-8'),rows),'application/xml','word/document.xml');
  });
  if(!found)throw Error('原版 Word 範本缺少文件內容');
  return Utilities.zip(entries,name).setContentType(DOCX_MIME).setName(name);
}
function exportActivity(id,keys){
  guard_();const event=event_(id);
  const folder=privateFolder_(event.folderId);
  privateFolder_(STORAGE_FOLDER_ID);
  const p=getRows_(event,FormApp.openById(event.formId).getResponses());
  if(p.issues.length)throw Error('有問題的報名資料，請先在 Google 表單核對：'+p.issues.join('；'));
  if(!Array.isArray(keys)||!keys.length)throw Error('請先選取入校名單');
  const wanted=new Set(keys),rows=p.rows.filter(r=>wanted.has(r.key));
  if(rows.length!==wanted.size)throw Error('名單已變動，請重新整理後核對');
  const title=event.title.replace(/[\\/:*?"<>|]/g,'_').slice(0,60);
  const docs=[];for(let i=0;i<rows.length;i+=PAGE_SIZE)docs.push(word_(rows.slice(i,i+PAGE_SIZE),title+'_入校申請_'+(i/PAGE_SIZE+1)+'.docx'));
  const stamp=Utilities.formatDate(new Date(),'Asia/Taipei','yyyyMMdd_HHmmss');
  const exportFolder=folder.createFolder('入校申請_Word_'+stamp);
  for(const doc of docs)exportFolder.createFile(doc.copyBlob());
  const blob=docs.length===1?docs[0]:Utilities.zip(docs,title+'_入校申請_共'+docs.length+'張.zip');
  return {filename:blob.getName(),mime:blob.getContentType(),base64:Utilities.base64Encode(blob.getBytes()),count:rows.length,folderUrl:exportFolder.getUrl()};
}
const HTML = `<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><base target="_blank"><style>
*{box-sizing:border-box}body{margin:0;background:#f2f6f8;color:#19364a;font:15px/1.6 system-ui,"Noto Sans TC","Microsoft JhengHei",sans-serif}header{padding:22px 24px;background:#183149;color:#fff}header h1{font-size:21px;margin:0}header p{margin:5px 0 0;font-size:12px;color:#d7e7ef}main{max-width:1000px;margin:auto;padding:20px}.card{background:#fff;border:1px solid #d9e2e9;border-radius:13px;padding:20px;margin:0 0 18px}h2{font-size:18px;margin:0 0 15px}label{display:block;font-weight:650;font-size:13px;margin:10px 0 5px}input,textarea,select{font:inherit;width:100%;padding:10px;border:1px solid #c6d3da;border-radius:7px}textarea{min-height:80px}button,a.button{display:inline-block;font:inherit;font-weight:650;color:#fff;background:#236b89;border:none;border-radius:8px;padding:10px 15px;cursor:pointer;text-decoration:none}button.secondary,a.button.secondary{background:#eaf1f5;color:#244b60}button:disabled{opacity:.45;cursor:not-allowed}input[type=checkbox]{width:auto;margin-right:8px}.row{display:flex;gap:8px;flex-wrap:wrap;align-items:center}.note{color:#60768a;font-size:13px}.error{color:#a22c28;white-space:pre-wrap}.ok{color:#256b4f}table{width:100%;border-collapse:collapse;font-size:13px}th,td{text-align:left;padding:8px;border-bottom:1px solid #e2e9ed;overflow-wrap:anywhere}th{background:#eaf1f5;position:sticky;top:0}.table{max-height:360px;overflow:auto}.hidden{display:none}a{color:#236b89}button{margin-top:6px}#events button{display:block;width:100%;text-align:left;margin:7px 0}
</style></head><body><header><h1>師大附中美術班｜教師專用</h1><p>活動報名與入校名單 · 限部署者 Google 帳戶</p></header><main>
<div class="card"><h2>新增活動</h2><form id="maker"><label for="title">活動名稱</label><input id="title" required placeholder="例如：段沐講座｜從水墨到新媒體"><label for="location">地點</label><input id="location" placeholder="美術三教室"><label for="slots">開放日期及時間（每行一個，以西元日期開頭）</label><textarea id="slots" required placeholder="2027-01-11 14:00–16:00"></textarea><label for="detail">活動說明、報名期限</label><textarea id="detail" placeholder="例如：請於活動前兩天完成報名"></textarea><label><input id="mixed" type="checkbox">同時開放校內師生報名（產出 Word 時會排除校內師生）</label><label><input id="phone" type="checkbox">收集聯絡電話（選填，不輸出至入校 Word）</label><p class="note">外部參加者須登入 Google 帳戶，每帳戶每一活動限填一份。不收集 Email；如需聯絡請勾選電話。報名表、回覆與 Word 會集中保存在你設定的私人 Google Drive 資料夾。</p><button id="create">建立 Google 報名表與回覆試算表</button></form>
<div id="message" role="status"></div></div><div class="card"><h2>已建立活動</h2><button id="refresh" class="secondary">重新整理</button><div id="events"></div></div>
<div id="detailCard" class="card hidden"><h2 id="eventTitle"></h2><div id="links" class="row"></div><p class="note">分享前請在 Google 表單的發布管理確認「任何知道連結的人」皆可回覆。校外 Google 帳戶可報名、教師資料後台不可公開。</p><div class="row"><button id="load">讀取最新名單</button><button id="close" class="secondary">停止接受報名</button><button id="reopen" class="secondary">重新開放報名</button></div><div id="preview"></div><div class="row"><button id="export" disabled>下載已選入校申請 Word</button><button id="selectAll" class="secondary">全選</button><button id="selectNone" class="secondary">取消全選</button></div><p id="downloadInfo" class="note"></p></div>
</main><script>
const $=id=>document.getElementById(id);let event=null,preview=null,selected=new Set();
const say=(s,bad=false)=>{$('message').className=bad?'error':'ok';$('message').textContent=s;};
function run(method,...args){return new Promise((yes,no)=>google.script.run.withSuccessHandler(yes).withFailureHandler(e=>no(Error(e.message||String(e))))[method](...args));}
async function safe(btn,fn){btn.disabled=true;try{await fn()}catch(e){say(e.message,true)}finally{btn.disabled=false;}}
function link(label,url){const a=document.createElement('a');a.className='button secondary';a.href=url;a.rel='noopener noreferrer';a.textContent=label;return a;}
async function list(){const data=await run('listActivities');const el=$('events');el.replaceChildren();if(!data.length)el.textContent='尚無活動';data.forEach(x=>{const b=document.createElement('button');b.className='secondary';b.textContent=x.title+' ｜ '+x.slots[0];b.onclick=()=>choose(x);el.append(b);});}
function choose(x){event=x;preview=null;selected=new Set();$('eventTitle').textContent=x.title;$('detailCard').classList.remove('hidden');$('links').replaceChildren(link('公開報名連結',x.formUrl),link('編輯 Google 表單',x.editUrl),link('私人回覆試算表',x.sheetUrl));if(x.folderUrl)$('links').append(link('活動資料夾',x.folderUrl));$('preview').replaceChildren();$('export').disabled=true;$('downloadInfo').textContent='點選讀取最新名單。';}
function render(){const box=$('preview');box.replaceChildren();if(!preview)return;const p=document.createElement('p');p.textContent='共 '+preview.responseCount+' 份回覆；排除校內 '+preview.inside+' 份；入校 '+preview.rows.length+' 人次。';box.append(p);for(const [label,items] of [['請先修正',preview.issues],['同名同日（請核對）',preview.duplicates]])if(items.length){const a=document.createElement('p');a.className='error';a.textContent=label+'：'+items.join('；');box.append(a);}const scroll=document.createElement('div');scroll.className='table';const table=document.createElement('table'),tr=document.createElement('tr');['選取','日期（民國）','姓名','備註／車號','身分'].forEach(s=>{const th=document.createElement('th');th.textContent=s;tr.append(th)});table.append(tr);
preview.rows.forEach(r=>{const tr=document.createElement('tr'),td=document.createElement('td'),c=document.createElement('input');c.type='checkbox';c.checked=selected.has(r.key);c.setAttribute('aria-label','選取 '+r.name+' '+r.date);c.onchange=()=>{c.checked?selected.add(r.key):selected.delete(r.key);count()};td.append(c);tr.append(td);[r.date,r.name,r.note,r.role].forEach(s=>{const x=document.createElement('td');x.textContent=s;tr.append(x)});table.append(tr)});scroll.append(table);box.append(scroll);count();}
function count(){$('export').disabled=!selected.size||!!preview?.issues.length;$('downloadInfo').textContent='已選 '+selected.size+' 人次，預計 '+Math.ceil(selected.size/19)+' 張。每張 19 列；超過會產生 ZIP，不截斷。';}
$('maker').onsubmit=e=>{e.preventDefault();safe($('create'),async()=>{say('正在建立 Google 報名表…');const x=await run('createActivity',{title:$('title').value,location:$('location').value,slots:$('slots').value,detail:$('detail').value,mixed:$('mixed').checked,phone:$('phone').checked});say('已建立活動。請先確認公開報名連結的外部存取權限，再分享。');await list();choose(x);});};
$('refresh').onclick=()=>safe($('refresh'),list);
$('load').onclick=()=>safe($('load'),async()=>{if(!event)return;preview=await run('previewActivity',event.id);selected=new Set(preview.rows.map(r=>r.key));render();});
$('selectAll').onclick=()=>{if(preview){selected=new Set(preview.rows.map(r=>r.key));render()}};
$('selectNone').onclick=()=>{selected.clear();render()};
$('close').onclick=()=>{if(event&&confirm('確認停止這場活動接受報名？'))safe($('close'),async()=>{const open=await run('setActivityOpen',event.id,false);say(open?'未能停止':'已停止接受報名');})};
$('reopen').onclick=()=>{if(event&&confirm('確認重新開放這場活動？'))safe($('reopen'),async()=>{const open=await run('setActivityOpen',event.id,true);say(open?'已重新開放報名':'未能重新開放');})};
$('export').onclick=()=>safe($('export'),async()=>{const out=await run('exportActivity',event.id,[...selected]);const bytes=Uint8Array.from(atob(out.base64),c=>c.charCodeAt(0));const url=URL.createObjectURL(new Blob([bytes],{type:out.mime}));const a=document.createElement('a');a.href=url;a.download=out.filename;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),5000);say('已產生 '+out.count+' 人次的名單，已備份於活動的私人資料夾。請核對 Word 版面後送件。');});
list().catch(e=>say(e.message,true));
</script></body></html>`;

const ENTRY_TEMPLATE = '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';
