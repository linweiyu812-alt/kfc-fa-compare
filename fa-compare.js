const $=id=>document.getElementById(id); let posRows=[],dmsFiles=[],results=[],dmsReading=false;
const DEFAULT_STORE_NAME_MAP={"中壢領航":"桃園領航","西屯家樂福":"西屯康達盛通"};
const MAP_KEY="kfc_fa_store_name_map_v1";
function norm(s){return String(s??'').trim().replace(/\s+/g,'');}
function loadMap(){try{return {...DEFAULT_STORE_NAME_MAP,...JSON.parse(localStorage.getItem(MAP_KEY)||'{}')}}catch(e){return {...DEFAULT_STORE_NAME_MAP}}}
let STORE_NAME_MAP=loadMap();
function saveMap(){localStorage.setItem(MAP_KEY,JSON.stringify(STORE_NAME_MAP))}
function excelDate(v){if(v instanceof Date)return v;if(typeof v==='number'){const d=XLSX.SSF.parse_date_code(v);return d?new Date(d.y,d.m-1,d.d):null}const d=typeof v==='string'&&/^\d{4}-\d{2}-\d{2}/.test(v)?new Date(v.replace(' ','T')):new Date(v);return isNaN(d)?null:d}
function ymd(v){const d=excelDate(v);if(!d)return '';return `${d.getFullYear()}/${d.getMonth()+1}/${d.getDate()}`}
function num(v){const n=Number(String(v??0).replace(/,/g,''));return Number.isFinite(n)?n:0}
async function readFile(file){const ab=await file.arrayBuffer();const wb=XLSX.read(ab,{type:'array',cellDates:true});const ws=wb.Sheets[wb.SheetNames[0]];return XLSX.utils.sheet_to_json(ws,{header:1,defval:null,raw:true})}
function findHeader(rows,required){for(let i=0;i<Math.min(rows.length,20);i++){const h=rows[i].map(norm);if(required.every(x=>h.includes(norm(x))))return i}return -1}
function objRows(rows,hi){const h=rows[hi].map(norm);return rows.slice(hi+1).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]]))).filter(o=>Object.values(o).some(v=>v!==null&&v!==''))}
function add(map,key,val){map.set(key,(map.get(key)||0)+val)}
function processPOS(rows){const hi=findHeader(rows,['店名','日期','POS金額']);if(hi<0)throw Error('POS 檔找不到「店名、日期、POS金額」欄位');const map=new Map();for(const r of objRows(rows,hi)){const store=norm(r['店名']),date=ymd(r['日期']);if(store&&date)add(map,store+'|'+date,num(r['POS金額']))}return map}
// Parse each file independently so headers may be in different orders.
function parseDMSFile(rows,name){
 const required=['ID','訂單','落單時間','付款方式','自動/手動','結算金額','regorderid'];
 const hi=findHeader(rows,required);
 if(hi<0)throw Error('DMS 檔缺少新版必要欄位：'+required.join('、'));
 const header=rows[hi].map(norm),idx=Object.fromEntries(required.map(k=>[k,header.lastIndexOf(k)]));
 const orders=[];let count=0,min=Infinity,max=-Infinity;
 for(let i=hi+1;i<rows.length;i++){
  const r=rows[i];if(!r.some(v=>v!==null&&v!==undefined&&v!==''))continue;
  count++;
  const rawDate=r[idx['落單時間']],date=ymd(rawDate);
  if(rawDate!==null&&rawDate!==undefined&&rawDate!==''&&date){
   const [y,m,d]=date.split('/').map(Number),n=y*10000+m*100+d;
   if(Number.isFinite(n)){min=Math.min(min,n);max=Math.max(max,n)}
  }
  if(norm(r[idx['訂單']])!=='已送達'||norm(r[idx['付款方式']])!=='現金'||norm(r[idx['自動/手動']])!=='第三方')continue;
  orders.push({order:norm(r[idx.regorderid]),store:norm(r[idx.ID]),date,amount:num(r[idx['結算金額']])});
 }
 const format=n=>[Math.floor(n/10000),Math.floor(n/100)%100,n%100].join('/');
 return {name,count,range:min===Infinity?'無有效落單日期':format(min)+' ～ '+format(max),orders};
}
function collectDMS(files){
 const map=new Map(),seen=new Map();let eligible=0,duplicates=0,missingIDs=0,conflicts=0;
 for(const file of files)for(const r of file.orders){
  if(r.order&&seen.has(r.order)){
   duplicates++;const first=seen.get(r.order);
   if(first.store!==r.store||first.date!==r.date||first.amount!==r.amount)conflicts++;
   continue;
  }
  if(r.order)seen.set(r.order,r);else missingIDs++;
  const store=STORE_NAME_MAP[r.store]||r.store;
  if(store&&r.date){add(map,store+'|'+r.date,r.amount);eligible++}
 }
 return {map,eligible,duplicates,missingIDs,conflicts};
}
function renderDMSStatus(summary=collectDMS(dmsFiles)){
 const fmt=n=>n.toLocaleString('zh-TW');
 $('dmsStatus').textContent=dmsFiles.length?
  `已匯入 ${dmsFiles.length} 個檔案，共 ${fmt(dmsFiles.reduce((sum,f)=>sum+f.count,0))} 筆原始資料；符合條件並計入 ${fmt(summary.eligible)} 筆，排除重複 ${fmt(summary.duplicates)} 筆`:'尚未匯入';
 $('dmsFileList').innerHTML=dmsFiles.map(f=>`<li><strong>${esc(f.name)}</strong><br>${fmt(f.count)} 筆｜落單日期：${esc(f.range)}</li>`).join('');
 const warnings=[];
 if(summary.missingIDs)warnings.push(`${fmt(summary.missingIDs)} 筆符合條件的資料缺少訂單編號，沿用原本比對方式計算，無法去重，請確認來源。`);
 if(summary.conflicts)warnings.push(`${fmt(summary.conflicts)} 筆重複訂單的餐廳、日期或結算金額不同，已保留先匯入的符合條件資料，請核對。`);
 $('dmsWarn').textContent=warnings.join(' ');
}
function processDMS(files){
 return collectDMS(files).map;
}
function storeSets(){const p=processPOS(posRows),d=processDMS(dmsFiles);return {p:new Set([...p.keys()].map(k=>k.split('|')[0])),d:new Set([...d.keys()].map(k=>k.split('|')[0]))}}
function compare(){const p=processPOS(posRows),d=processDMS(dmsFiles),keys=new Set([...p.keys(),...d.keys()]);results=[...keys].map(k=>{const [store,date]=k.split('|'),pos=p.get(k)||0,dms=d.get(k)||0,diff=pos-dms;return {store,date,pos,dms,diff,remark:diff<0?'未輸入FA':diff>0?'多輸入須扣回':'無差異'}}).sort((a,b)=>a.diff-b.diff||a.store.localeCompare(b.store,'zh-Hant'));render();renderUnmatched()}
function render(){const diff=results.filter(x=>x.diff!==0);$('diffCount').textContent=diff.length;$('missingCount').textContent=results.filter(x=>x.diff<0).length;$('overCount').textContent=results.filter(x=>x.diff>0).length;$('result').hidden=false;renderTable()}
function selected(){const f=$('filter').value;return results.filter(x=>f==='all'||(f==='diff'&&x.diff!==0)||(f==='missing'&&x.diff<0)||(f==='over'&&x.diff>0))}
function esc(s){return String(s).replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]))}
function renderTable(){const fmt=n=>Number(n).toLocaleString('zh-TW');$('tbody').innerHTML=selected().map(x=>`<tr><td>${esc(x.store)}</td><td>${x.date}</td><td class="num">${fmt(x.pos)}</td><td class="num">${fmt(x.dms)}</td><td class="num ${x.diff<0?'neg':x.diff>0?'pos':'ok'}">${fmt(x.diff)}</td><td>${x.remark}</td></tr>`).join('')}
function renderUnmatched(){if(!posRows.length||!dmsFiles.length)return;const {p,d}=storeSets(),rows=[];[...p].filter(x=>!d.has(x)).sort().forEach(x=>rows.push(['POS',x]));[...d].filter(x=>!p.has(x)).sort().forEach(x=>rows.push(['DMS',x]));$('unmatchedCard').hidden=!rows.length;$('unmatchedBody').innerHTML=rows.map(([src,name])=>`<tr class="warn"><td>${src}</td><td>${esc(name)}</td><td>確認是否為名稱不一致</td></tr>`).join('')}
function exportExcel(){const rows=selected().map(x=>({'餐廳名稱':x.store,'日期':x.date,'POS金額':x.pos,'DMS金額':x.dms,'差異':x.diff,'備註':x.remark}));const ws=XLSX.utils.json_to_sheet(rows);ws['!cols']=[{wch:18},{wch:13},{wch:12},{wch:12},{wch:12},{wch:18}];const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'FA比對結果');const now=new Date(),stamp=`${now.getFullYear()}${String(now.getMonth()+1).padStart(2,'0')}${String(now.getDate()).padStart(2,'0')}`;XLSX.writeFile(wb,`FA_POS_DMS比對_${stamp}.xlsx`)}
function renderMap(){const entries=Object.entries(STORE_NAME_MAP).sort((a,b)=>a[0].localeCompare(b[0],'zh-Hant'));$('mapBody').innerHTML=entries.map(([d,p])=>`<tr><td>${esc(d)}</td><td>${esc(p)}</td><td><button class="secondary small" onclick="editMap('${encodeURIComponent(d)}')">編輯</button> <button class="danger small" onclick="deleteMap('${encodeURIComponent(d)}')">刪除</button></td></tr>`).join('')}
window.editMap=k=>{const old=decodeURIComponent(k),val=STORE_NAME_MAP[old];$('dmsName').value=old;$('posName').value=val;delete STORE_NAME_MAP[old];saveMap();renderMap();$('mapMsg').textContent='請修改後按「新增名稱對照」儲存。'}
window.deleteMap=k=>{delete STORE_NAME_MAP[decodeURIComponent(k)];saveMap();renderMap();$('mapMsg').textContent='已刪除名稱對照。'}
$('addMapBtn').onclick=()=>{const d=norm($('dmsName').value),p=norm($('posName').value);if(!d||!p){$('mapMsg').innerHTML='<span class="error">請同時輸入 DMS 與 POS 餐廳名稱</span>';return}STORE_NAME_MAP[d]=p;saveMap();renderMap();$('dmsName').value='';$('posName').value='';$('mapMsg').textContent=`已儲存：${d} ＝ ${p}`;}
$('resetMapBtn').onclick=()=>{STORE_NAME_MAP={...DEFAULT_STORE_NAME_MAP};saveMap();renderMap();$('mapMsg').textContent='已恢復預設名稱對照。'}
document.querySelectorAll('.tab').forEach(btn=>btn.onclick=()=>{document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));btn.classList.add('active');document.querySelectorAll('.page').forEach(x=>x.hidden=true);$(btn.dataset.page).hidden=false;});
$('posFile').onchange=async e=>{try{posRows=await readFile(e.target.files[0]);$('posStatus').textContent=`已匯入：${e.target.files[0].name}`}catch(err){$('posStatus').textContent='讀取失敗：'+err.message}};
$('dmsFile').onchange=async e=>{
 const files=Array.from(e.target.files||[]);if(!files.length||dmsReading)return;
 dmsReading=true;$('dmsFile').disabled=true;$('compareBtn').disabled=true;$('resetBtn').disabled=true;
 const errors=[];let added=0;
 $('dmsErrors').textContent='';
 try{
  for(let i=0;i<files.length;i++){
   const file=files[i];$('dmsProgress').textContent=`讀取中 (${i+1}/${files.length})：${file.name}`;
   try{
    // Keep only eligible rows and summaries, not the full source workbook.
    const parsed=parseDMSFile(await readFile(file),file.name);
    dmsFiles.push(parsed);added++;
   }catch(err){errors.push(file.name+'：'+err.message)}
  }
  if(added){
   results=[];$('result').hidden=true;$('unmatchedCard').hidden=true;
   $('msg').textContent='DMS 資料已更新，請重新開始比對。';
  }
  renderDMSStatus();
 }finally{
  $('dmsErrors').textContent=errors.length?'讀取失敗（其他已匯入檔案仍保留）：'+errors.join('；'):'';
  $('dmsProgress').textContent='';e.target.value='';dmsReading=false;
  $('dmsFile').disabled=false;$('compareBtn').disabled=false;$('resetBtn').disabled=false;
 }
};
$('compareBtn').onclick=()=>{try{if(!posRows.length||!dmsFiles.length)throw Error('請先匯入 POS Excel 及至少一個 DMS Excel');compare();$('msg').textContent='比對完成'}catch(err){$('msg').innerHTML=`<span class="error">${esc(err.message)}</span>`}};
$('filter').onchange=renderTable;$('exportBtn').onclick=exportExcel;
$('resetBtn').onclick=()=>{posRows=[];dmsFiles=[];results=[];$('posFile').value='';$('dmsFile').value='';$('posStatus').textContent='尚未匯入';renderDMSStatus();$('dmsErrors').textContent='';$('dmsProgress').textContent='';$('result').hidden=true;$('unmatchedCard').hidden=true;$('msg').textContent='已清除匯入資料';};
renderMap();