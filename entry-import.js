/* 入校名單匯入；全部資料只在本機瀏覽器處理，不上傳、不使用 localStorage。 */
(() => {
  'use strict';
  const LIMIT = 19;
  const S = { book: null, sheet: 0, fields: {}, year: '', fixed: '', dateMode: 'column', commonNote: '', identity: '', allowed: new Set(), excluded: new Set(), manual: new Map(), batch: 0, source: '', applied: '' };
  const by = id => document.getElementById(id);
  const clean = s => String(s ?? '').trim();
  const norm = s => clean(s).normalize('NFKC').replace(/[\s*＊✅：:]/g, '').toLowerCase();
  const fields = [
    ['name','姓名',['姓名','入校人姓名','入校人員姓名','參觀者姓名','報名者姓名','中文姓名']],
    ['date','參觀日期／時段',['參觀時間勾選','參觀時間','參觀日期','入校日期','參加日期','入校時間','參觀時段','日期']],
    ['note','備註',['備註','備註(車號)','備註／車號']],
    ['plate','車號（選填）',['車號','車牌','車牌號碼','汽車車牌']],
    ['identity','參加者身分（選填）',['參加者身分','身分','身份','參加身分','報名身分','身分類別','參加者身份','報名身份']]
  ];
  const styles = document.createElement('style');
  styles.textContent = '.ei-panel{background:#f7fafc;border:1px solid #c6dce6;border-radius:10px;padding:12px}.ei-panel label{margin-top:8px}.ei-panel .btn{padding:8px 10px}.ei-panel button:disabled{opacity:.45;cursor:not-allowed}.ei-flex{display:flex;gap:6px;flex-wrap:wrap;align-items:center}.ei-panel .ei-check{width:auto;margin:0 5px 0 0;vertical-align:middle}.ei-scroll{max-height:270px;overflow:auto;border:1px solid #d9e2e9;background:white;border-radius:7px}.ei-table{border-collapse:collapse;width:100%;font-size:12px;min-width:440px}.ei-table th,.ei-table td{padding:6px;border-bottom:1px solid #e1e8ed;text-align:left;overflow-wrap:anywhere;vertical-align:top}.ei-table th{position:sticky;top:0;background:#edf3f6}.ei-error{color:#a82c2c;font-size:12px}.ei-good{color:#286653;font-size:12px}.ei-panel textarea{font-size:12px;min-height:62px}.ei-panel summary{cursor:pointer;font-weight:700;font-size:13px;color:#274c62}.ei-panel details{margin:7px 0}.ei-panel .ei-status{margin:8px 0;font-size:12px}.ei-panel .ei-identity label{display:inline-block;margin-right:10px}.ei-panel .ei-note{font-size:12px;color:#516e7c;margin:6px 0}';
  document.head.append(styles);
  const esc = enc;
  const originalEntry = entryEditor;
  entryEditor = function() {
    return block('從 Google 報名名單匯入', '<div id="ei-root" class="ei-panel"></div>', 'Excel／CSV／複製貼上') + originalEntry();
  };
  const originalRefresh = refreshEditor;
  refreshEditor = function() {
    originalRefresh();
    if (current === 'entry') render();
  };
  const error = msg => {const el=by('ei-error'); if(el) el.textContent=msg;};
  function resetData() {
    Object.assign(S,{book:null,sheet:0,fields:{},year:'',fixed:'',dateMode:'column',commonNote:'',identity:'',allowed:new Set(),excluded:new Set(),manual:new Map(),batch:0,source:'',applied:''});
  }
  function parseDelimited(input, delim) {
    const data=[]; let row=[],cell='',quoted=false;
    input=String(input).replace(/^\ufeff/,'');
    for(let i=0;i<input.length;i++){
      const c=input[i];
      if(quoted){if(c==='"'){if(input[i+1]==='"'){cell+='"';i++;}else quoted=false;}else cell+=c;}
      else if(c==='"'&&cell==='')quoted=true;
      else if(c===delim){row.push(cell);cell='';}
      else if(c==='\n'||c==='\r'){if(c==='\r'&&input[i+1]==='\n')i++;row.push(cell);data.push(row);row=[];cell='';}
      else cell+=c;
    }
    if(quoted)throw Error('引號未成對，請重新下載 CSV／複製資料。');
    if(row.length||cell){row.push(cell);data.push(row);}
    return data;
  }
  function cellText(cell) {
    if(cell?.bad) return '';
    return clean(cell?.v ?? cell);
  }
  function makeSheet(name,rows){
    const start=rows.findIndex(row=>row.some(v=>cellText(v)!==''));
    if(start<0)return null;
    const width=rows[start].length;
    if(width>150)throw Error('欄位太多，請選取報名資料表範圍。');
    const headers=Array.from({length:width},(_,i)=>cellText(rows[start][i]));
    const records=rows.slice(start+1).map((values,i)=>({id:start+i+2,values})).filter(r=>r.values.some(v=>cellText(v)!==''||v?.bad));
    if(records.length>3000)throw Error('超過 3,000 筆，請分次匯入。');
    return {name,headers,records};
  }
  function xml(str){
    const doc=new DOMParser().parseFromString(str,'application/xml');
    if(doc.getElementsByTagName('parsererror').length)throw Error('Excel 內部格式無法讀取。');
    return doc;
  }
  const all=(el,tag)=>Array.from(el.getElementsByTagNameNS('*',tag));
  const direct=(el,tag)=>Array.from(el.children).filter(x=>x.localName===tag);
  const plain=(el)=>all(el,'t').filter(t=>!t.closest('rPh')).map(t=>t.textContent).join('');
  const colIndex = ref => {
    const m=String(ref).match(/^([A-Z]+)\d+$/i);
    if(!m)throw Error('Excel 儲存格位置不正確。');
    return [...m[1].toUpperCase()].reduce((v,c)=>v*26+c.charCodeAt(0)-64,0)-1;
  };
  async function readXlsx(file){
    const zip=await JSZip.loadAsync(await file.arrayBuffer());
    const get=async path=>{const f=zip.file(path);if(!f)throw Error('找不到 Excel 工作表資料。');return xml(await f.async('string'));};
    const book=await get('xl/workbook.xml'), rel=await get('xl/_rels/workbook.xml.rels');
    const paths=new Map(all(rel,'Relationship').map(r=>[r.getAttribute('Id'),r.getAttribute('Target')]));
    const strs=zip.file('xl/sharedStrings.xml')?all(await get('xl/sharedStrings.xml'),'si').map(plain):[];
    const dates1904=all(book,'workbookPr')[0]?.getAttribute('date1904')==='1';
    const sheets=[];
    for(const sh of all(book,'sheet')){
      const id=sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id')||sh.getAttribute('r:id');
      let path=paths.get(id); if(!path)continue; path=path.startsWith('/')?path.slice(1):'xl/'+path;
      if(!/^xl\/worksheets\/[^/]+\.xml$/.test(path))continue;
      const ws=await get(path), rows=[];
      for(const row of all(ws,'row')){
        if(rows.length>3001)throw Error('超過 3,000 筆，請分次匯入。');
        const line=[];
        for(const c of direct(row,'c')){
          const p=colIndex(c.getAttribute('r'));if(p>=150)throw Error('欄位太多，請縮小報名資料範圍。');
          const t=c.getAttribute('t'),v=direct(c,'v')[0]?.textContent??'';
          if(direct(c,'f').length||t==='e')line[p]={bad:true,v:''};
          else if(t==='s'){if(!/^\d+$/.test(v)||strs[Number(v)]===undefined)throw Error('Excel 共用字串損毀。');line[p]={v:strs[Number(v)],kind:'text'};}
          else if(t==='inlineStr')line[p]={v:plain(c),kind:'text'};
          else if(t==='b')line[p]={v:v==='1'?'TRUE':'FALSE',kind:'bool'};
          else if(!t||t==='n')line[p]={v,kind:'number',dates1904};
          else line[p]={v,kind:'text'};
        }
        rows.push(line);
      }
      const sheet=makeSheet(sh.getAttribute('name'),rows); if(sheet)sheets.push(sheet);
    }
    if(!sheets.length)throw Error('Excel 找不到含標題列的工作表。');
    return sheets;
  }
  function autoMap(headers, aliases) {
    const matches=headers.map((v,i)=>aliases.includes(norm(v))?i:-1).filter(i=>i>=0);
    return matches.length===1?String(matches[0]):'';
  }
  function loadBook(book,source){
    if(!book.length)throw Error('沒有讀到標題及名單。');
    if(!book.some(s=>s.records.length))throw Error('沒有讀到報名資料。');
    resetData();S.book=book;S.source=source;
    switchSheet(0);
  }
  function sheet(){return S.book?.[S.sheet];}
  function switchSheet(index){
    S.sheet=index;S.manual=new Map();S.batch=0;S.applied='';
    for(const [key,,aliases] of fields)S.fields[key]=autoMap(sheet().headers,aliases);
    S.dateMode=S.fields.date!==''?'column':'fixed';
    resetAllowed();
    render();
  }
  function raw(r,key) {
    const col=S.fields[key];return col===''||col===undefined?null:r.values[Number(col)];
  }
  function roleValues(){
    return [...new Set(sheet().records.map(r=>cellText(raw(r,'identity'))||'（空白）'))];
  }
  function resetAllowed(){
    S.allowed=new Set();S.manual=new Map();
    if(S.fields.identity!=='')for(const v of roleValues()){
      if(['校友','校外人士','校外來賓','外校人士','外校師生','校友／校外人士','校友/校外人士','校外參觀者','校外學生','校外教師'].map(norm).includes(norm(v)))S.allowed.add(v);
    }
  }
  function checked(r){
    return S.manual.has(r.id)?S.manual.get(r.id):S.fields.identity===''?true:S.allowed.has(cellText(raw(r,'identity'))||'（空白）');
  }
  function mkDate(y,m,d){
    y=Number(y);m=Number(m);d=Number(d);
    if(y<1912||y>2150||m<1||m>12||d<1||d>new Date(y,m,0).getDate())throw Error('日期不合法');
    if(!yrs().includes(String(y-1911)))throw Error('日期超出原入校表單可選的年度（'+yrs().join('、')+'）');
    return {year:String(y-1911),month:String(m),day:String(d)};
  }
  function fixedDate(text){
    const m=clean(text).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if(!m)throw Error('請選完整入校日期');
    return mkDate(m[1],m[2],m[3]);
  }
  function datesFor(r){
    if(S.dateMode==='fixed')return [fixedDate(S.fixed)];
    const cell=raw(r,'date');
    if(cell?.bad)throw Error('日期欄為公式或錯誤值，請改為文字');
    if(cell?.kind==='number'&&/^\d{4,6}(\.\d+)?$/.test(cell.v)){
      const n=Math.floor(Number(cell.v));const d=new Date(Date.UTC(cell.dates1904?1904:1899,cell.dates1904?0:11,cell.dates1904?1:30)+n*86400000);
      return [mkDate(d.getUTCFullYear(),d.getUTCMonth()+1,d.getUTCDate())];
    }
    const value=cellText(cell).normalize('NFKC');
    if(!value)throw Error('參觀日期空白');
    const parts=value.split(/[,，、;；\n]+/).map(clean).filter(Boolean);
    const dates=[];
    for(const part of parts){
      // Date must begin the option; never interpret a timestamp/phone/other field as a visit date.
      let m=part.match(/^(?:民國\s*)?(\d{3,4})\s*[\/.-年]\s*(\d{1,2})\s*[\/.-月]\s*(\d{1,2})(?:日|(?=$|\s|\(|[一二三四五六日天上中下早晚放]))/);
      let date;
      if(m)date=mkDate(m[1].length===3?Number(m[1])+1911:m[1],m[2],m[3]);
      else {
        m=part.match(/^(\d{1,2})\s*[\/月]\s*(\d{1,2})(?:日|(?=$|\s|\(|[一二三四五六日天上中下早晚放]))/);
        if(!m)throw Error('無法辨認日期：'+part);
        if(!/^\d{4}$/.test(S.year))throw Error('請指定無年份時段的西元年度');
        date=mkDate(S.year,m[1],m[2]);
      }
      if(!dates.some(d=>d.year===date.year&&d.month===date.month&&d.day===date.day))dates.push(date);
    }
    if(!dates.length)throw Error('沒有讀到參觀日期');
    return dates;
  }
  function previewRows(){
    const data=[],issues=[],warnings=[];let selected=0;
    const seen=new Set();
    for(const r of sheet().records){
      if(!checked(r))continue;selected++;
      try {
        if(S.fields.name==='')throw Error('請對應姓名欄位');
        const value=raw(r,'name'),name=cellText(value);
        if(value?.bad||!name||value?.kind==='number'||value?.kind==='bool'||/^\d+$/.test(name))throw Error('姓名空白或不是文字');
        if([...name].length>16)throw Error('姓名超過原表單 16 字');
        if(raw(r,'note')?.bad||raw(r,'plate')?.bad)throw Error('備註／車號含公式或錯誤值');
        const note=[clean(S.commonNote),cellText(raw(r,'note')),cellText(raw(r,'plate'))].filter(Boolean).join('／').replace(/[\r\n]+/g,' ');
        if([...note].length>25)throw Error('備註／車號超過原表單 25 字，請縮短或取消匯入備註欄');
        for(const dt of datesFor(r)){
          const key=[dt.year,dt.month,dt.day,name].join('|');
          if(seen.has(key))warnings.push('來源第 '+r.id+' 列：同名且同日，請確認是否重複報名。');
          seen.add(key);data.push({...dt,name,plate:note,source:r.id});
        }
      }catch(e){issues.push({row:r.id,error:e.message});}
    }
    return {data,issues,warnings,selected};
  }
  function mapSelect(key,label){
    return '<div><label for="ei-'+key+'">'+esc(label)+'</label><select id="ei-'+key+'" data-ei-map="'+key+'"><option value="">不對應／請選擇</option>'+sheet().headers.map((h,i)=>h?'<option value="'+i+'" '+(S.fields[key]===String(i)?'selected':'')+'>'+esc(h)+'（欄 '+(i+1)+'）</option>':'').join('')+'</select></div>';
  }
  function render(){
    const root=by('ei-root');if(!root)return;
    if(!S.book){
      root.innerHTML='<div class="ei-note">下載 Google 回覆試算表的 .xlsx 或 .csv，或直接複製<strong>標題列及報名資料</strong>貼上。</div><label for="ei-file">匯入檔案</label><input id="ei-file" type="file" accept=".xlsx,.csv,text/csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"><details><summary>直接貼上 Google 試算表</summary><textarea id="ei-paste" placeholder="連同標題列一起複製貼上"></textarea><button type="button" class="btn" id="ei-paste-load">讀取貼上的名單</button></details><div class="ei-error" id="ei-error" role="alert"></div><div class="ei-note">不會讀取未對應的 Email、電話等資料至 Word，也不會上傳名單。</div>';
      return;
    }
    root.innerHTML='<div class="ei-flex"><strong>'+esc(S.source)+'</strong><button type="button" class="btn ghost" id="ei-reset">改用其他名單</button></div><label for="ei-sheet">工作表（第一個非空白列為標題列）</label><select id="ei-sheet">'+S.book.map((s,i)=>'<option value="'+i+'" '+(i===S.sheet?'selected':'')+'>'+esc(s.name)+'｜'+s.records.length+' 筆</option>').join('')+'</select>'+
    '<div class="ei-note">先確認對應欄位。只有標題完全吻合且唯一時才預選；不可使用「時間戳記」作為入校日期。</div><div class="fields">'+mapSelect('name','姓名（必填）')+mapSelect('identity','參加者身分（選填）')+mapSelect('note','備註（選填）')+mapSelect('plate','車號（選填）')+'</div>'+
    '<label for="ei-dateMode">入校日期來源</label><select id="ei-dateMode"><option value="fixed" '+(S.dateMode==='fixed'?'selected':'')+'>統一指定日期（適合單日講座）</option><option value="column" '+(S.dateMode==='column'?'selected':'')+'>依名單中的參觀日期／時段</option></select>'+
    (S.dateMode==='fixed'?'<label for="ei-fixed">入校日期</label><input id="ei-fixed" type="date" value="'+esc(S.fixed)+'">':mapSelect('date','參觀日期／時段')+'<label for="ei-year">時段沒有年份時使用的西元年（例：2026）</label><input id="ei-year" type="number" min="1912" max="2150" placeholder="請自行確認，不會猜測年份" value="'+esc(S.year)+'"><div class="ei-note">可讀取 12/18(五)中午12:00～13:00 等選項；同人同日多時段合併為一列。跨年度活動請使用含年份的欄位。</div>')+
    '<label for="ei-common">統一備註（選填，例如講座／展名）</label><input id="ei-common" maxlength="25" value="'+esc(S.commonNote)+'">'+
    (S.fields.identity!==''?'<div class="ei-identity"><label>允許匯入的身分類別（請核對）</label>'+roleValues().map((v,i)=>'<label><input class="ei-check" type="checkbox" data-ei-role="'+i+'" '+(S.allowed.has(v)?'checked':'')+'>'+esc(v)+'</label>').join('')+'</div>':'<div class="ei-note">未對應身分欄：預設選取所有人，請自行取消校內師生。</div>')+
    '<div id="ei-source"></div><div id="ei-preview"></div><div id="ei-error" class="ei-error" role="alert"></div>';
    renderSource();
    renderPreview();
  }
  function renderSource(){
    const target=by('ei-source');if(!target)return;
    target.innerHTML='<details open><summary>核對報名者（共 '+sheet().records.length+' 筆）</summary><div class="ei-flex"><button type="button" class="btn" id="ei-select-all">全選</button><button type="button" class="btn" id="ei-select-none">取消全選</button><button type="button" class="btn" id="ei-select-filter">還原身分篩選</button></div><div class="ei-scroll"><table class="ei-table"><thead><tr><th>選取</th><th>姓名</th><th>原始時段／身分</th></tr></thead><tbody>'+sheet().records.map(r=>'<tr><td><input aria-label="選取來源第 '+r.id+' 列" class="ei-check" type="checkbox" data-ei-row="'+r.id+'" '+(checked(r)?'checked':'')+'> '+r.id+'</td><td>'+esc(cellText(raw(r,'name'))||'—')+'</td><td>'+esc([cellText(raw(r,'date')),cellText(raw(r,'identity'))].filter(Boolean).join('／'))+'</td></tr>').join('')+'</tbody></table></div></details>';
  }
  function renderPreview(){
    const target=by('ei-preview');if(!target)return;
    const p=previewRows(), pages=Math.ceil(p.data.length/LIMIT);
    if(S.batch>=pages)S.batch=Math.max(0,pages-1);
    const list=p.data.slice(S.batch*LIMIT,(S.batch+1)*LIMIT);
    const mapping=[S.fields.name,S.dateMode==='column'?S.fields.date:'',S.fields.note,S.fields.plate,S.fields.identity].filter(x=>x!=='');
    let invalid=mapping.length!==new Set(mapping).size?'同一來源欄不能對應到兩個位置，請重新選擇。':'';
    if(S.dateMode==='column'&&S.fields.date!==''&&/時間戳記|timestamp|提交時間|填寫時間/.test(norm(sheet().headers[Number(S.fields.date)])))invalid='報名／提交時間不是入校日期，請選正確欄位。';
    target.innerHTML='<hr><strong>正式入校名單預覽</strong><div class="ei-status">選取 '+p.selected+' 筆報名，產生 '+p.data.length+' 列入校資料（'+pages+' 張，每張最多 19 人次）。</div>'+
      (p.issues.length?'<div class="ei-error">以下問題修正前不可套入名單：<ul>'+p.issues.slice(0,12).map(x=>'<li>來源第 '+x.row+' 列：'+esc(x.error)+'</li>').join('')+'</ul>'+(p.issues.length>12?'另有 '+(p.issues.length-12)+' 筆問題。':'')+'</div>':'')+
      (invalid?'<div class="ei-error">'+esc(invalid)+'</div>':'')+
      (p.warnings.length?'<details><summary class="ei-error">有 '+p.warnings.length+' 筆可能重複，請核對，不會自動刪除</summary><ul>'+p.warnings.map(w=>'<li>'+esc(w)+'</li>').join('')+'</ul></details>':'')+
      (pages>1?'<label for="ei-batch">套入批次（每張保留原版 19 格）</label><select id="ei-batch">'+Array.from({length:pages},(_,i)=>'<option value="'+i+'" '+(S.batch===i?'selected':'')+'>第 '+(i+1)+' 張：'+(i*LIMIT+1)+'–'+Math.min((i+1)*LIMIT,p.data.length)+' 人次</option>').join('')+'</select>':'')+
      '<div class="ei-scroll"><table class="ei-table"><thead><tr><th>來源列</th><th>入校日期</th><th>姓名</th><th>備註（車號）</th></tr></thead><tbody>'+list.map(r=>'<tr><td>'+r.source+'</td><td>'+esc(r.year+'.'+r.month+'.'+r.day)+'</td><td>'+esc(r.name)+'</td><td>'+esc(r.plate)+'</td></tr>').join('')+'</tbody></table></div>'+
      '<div class="ei-note">核對後才套入左側可編輯名單。已有名單會先詢問，承辦人及主管欄不變。'+(pages>1?'下載本批 Word 後，再選下一批。':'')+'</div>'+
      '<div class="ei-flex"><button type="button" class="btn primary" id="ei-apply" '+(invalid||p.issues.length||!list.length?'disabled':'')+'>確認並套入第 '+(S.batch+1)+' 張（'+list.length+' 列）</button></div>'+
      (S.applied?'<div class="ei-good">'+esc(S.applied)+'</div>':'');
  }
  function update(){
    S.batch=0; S.applied='';error('');renderPreview();
  }
  const editor=by('editor');
  editor.addEventListener('change',async e=>{
    if(current!=='entry')return;const t=e.target;
    try{
      if(t.id==='ei-file'){
        const f=t.files?.[0];if(!f)return;
        if(f.size>15*1024*1024)throw Error('檔案超過 15 MB，請分批匯入。');
        if(/\.xlsx$/i.test(f.name))loadBook(await readXlsx(f),f.name);
        else if(/\.csv$/i.test(f.name)){const s=makeSheet('CSV',parseDelimited(await f.text(),','));loadBook(s?[s]:[],f.name);}
        else throw Error('請提供 .xlsx 或 .csv；舊版 .xls 請先另存。');
      }else if(t.id==='ei-sheet'){switchSheet(Number(t.value));}
      else if(t.dataset.eiMap){S.fields[t.dataset.eiMap]=t.value;if(t.dataset.eiMap==='identity')resetAllowed();S.batch=0;S.applied='';render();}
      else if(t.id==='ei-dateMode'){S.dateMode=t.value;S.batch=0;S.applied='';render();}
      else if(t.id==='ei-fixed'){S.fixed=t.value;update();}
      else if(t.id==='ei-year'){S.year=t.value;update();}
      else if(t.id==='ei-common'){S.commonNote=t.value;update();}
      else if(t.dataset.eiRole!==undefined){const v=roleValues()[Number(t.dataset.eiRole)];t.checked?S.allowed.add(v):S.allowed.delete(v);S.manual=new Map();renderSource();update();}
      else if(t.dataset.eiRow!==undefined){S.manual.set(Number(t.dataset.eiRow),t.checked);update();}
      else if(t.id==='ei-batch'){S.batch=Number(t.value);renderPreview();}
    }catch(err){error(err.message);}
  });
  editor.addEventListener('click',e=>{
    if(current!=='entry')return;
    const button=e.target.closest('button');if(!button?.id?.startsWith('ei-'))return;
    try{
      if(button.id==='ei-paste-load'){
        const value=by('ei-paste').value; if(value.length>4e6)throw Error('貼上內容太大，請分批。');
        const rows=parseDelimited(value,value.split(/\r?\n/)[0].includes('\t')?'\t':',');const s=makeSheet('貼上名單',rows);loadBook(s?[s]:[],'試算表貼上名單');
      }else if(button.id==='ei-reset'){resetData();render();}
      else if(['ei-select-all','ei-select-none','ei-select-filter'].includes(button.id)){
        S.manual=new Map();if(button.id!=='ei-select-filter')for(const r of sheet().records)S.manual.set(r.id,button.id==='ei-select-all');renderSource();update();
      }else if(button.id==='ei-apply'){
        if(button.disabled)return; const p=previewRows();if(p.issues.length||!p.data.length)throw Error('請先修正名單問題。');
        const list=p.data.slice(S.batch*LIMIT,(S.batch+1)*LIMIT);
        if(model.entry.rows.some(r=>clean(r.name)||clean(r.plate)||clean(r.month)||clean(r.day))&&!confirm('將以本批 '+list.length+' 列取代目前入校名單（承辦人及主管不變）。請先下載尚未儲存的名單。確定繼續？'))return;
        const rows=initialEntry().rows;
        list.forEach(({source,...r},i)=>rows[i]=r);model.entry.rows=rows;
        S.applied='已套入第 '+(S.batch+1)+' 張 '+list.length+' 列。可使用右側預覽及原有 Word 下載功能。';
        refreshEditor();toast(S.applied);
      }
    }catch(err){error(err.message);}
  });
  by('clear').addEventListener('click',()=>{if(current==='entry'&&model.entry.rows.every(r=>!r.name&&!r.month&&!r.day&&!r.plate)){resetData();render();}});
  if(current==='entry')refreshEditor();
})();
