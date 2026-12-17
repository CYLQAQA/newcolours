(()=>{
const el=id=>document.getElementById(id),dlg=el('intake'),picker=el('salesFile'),notice=t=>el('notice').textContent=t;
if(IS_SNAPSHOT){el('imports').hidden=true;dlg.remove();return}
capturePageHtml();
let files=[],data,sets,worker,busy=false,timer;
const csv=f=>/\.csv$/i.test(f.name);
function lock(flag){
 busy=flag; for(const id of ['controls','closeImport','merged','openReports'])el(id).disabled=flag;
 if(!flag)el('openReports').disabled=!sets?.Ready?.length;
}
dlg.oncancel=e=>{if(busy)e.preventDefault()};
el('closeImport').onclick=()=>dlg.close();
el('imports').onclick=el('begin').onclick=()=>dlg.showModal();
el('dropSales').onclick=()=>picker.click();
dlg.ondragover=e=>e.preventDefault();
dlg.ondrop=e=>{e.preventDefault();if(!busy)add([...e.dataTransfer.files])};
picker.onchange=()=>{add([...picker.files]);picker.value=''};
function add(list){
 if(!list.length)return;
 if(list.some(f=>!(/\.(csv|xlsx?)$/i.test(f.name))))return notice('Select CSV or Excel files only.');
 if(list.some(f=>!csv(f))&&list.length>1)return notice('Choose one Excel report or multiple CSVs.');
 if(files.length&&csv(files[0])!==csv(list[0]))return notice('Clear the file list before switching formats. Your open dashboard stays available.');
 if(!csv(list[0]))files=list;
 else for(const f of list)if(!files.some(g=>g.name===f.name&&g.size===f.size&&g.lastModified===f.lastModified))files.push(f);
 invalidate();
}
function display(){
 el('files').replaceChildren();
 files.forEach((f,i)=>{
  const line=document.createElement('div'),button=document.createElement('button');
  line.append(f.name+' · '+(data?fmtNum(data.counts[i])+' rows':(f.size/1048576).toFixed(1)+' MB'));
  button.textContent='Remove';button.className='btn-mini';button.onclick=()=>{files.splice(i,1);invalidate()};
  line.append(button);el('files').append(line);
 });
 el('processSales').disabled=!files.length;
 el('csvSettings').hidden=files.length>0&&!csv(files[0]);
}
function invalidate(){el('coverage').textContent='';data=sets=null;notice('');el('review').hidden=true;display()}
el('clearFiles').onclick=()=>{files=[];invalidate()};
for(const id of ['dedup','snapshots','mappingFile'])el(id).onchange=invalidate;
for(const id of ['cancelled','submitted'])el(id).onchange=()=>{if(data)review()};
const state=el('mappingState');
el('mappingFile').onchange=()=>{
 invalidate();
 if(!el('mappingFile').files.length)return refresh();
 state.textContent='Custom mapping · '+el('mappingFile').files[0].name;
};
function start(){
  if(worker)return;
  worker=new Worker('worker.js?v=20261217');
  worker.onerror=e=>{worker.terminate();worker=null;state.textContent='Mapping unavailable';fail(e.message||'Import worker unavailable. Check your connection and retry.')};
  worker.onmessage=({data:d})=>{
   if(d.referenceCount!=null||d.referenceError){
    if(!el('mappingFile').files.length)state.textContent=d.referenceError||'GitHub · '+fmtNum(d.referenceCount)+' SKUs loaded';
    return;
   }
   if(d.error)return fail(d.error);
   if(d.progress)return notice(d.progress+'…');
   el('coverage').textContent=fmtNum(d.rows.length-d.missing.length)+' of '+fmtNum(d.rows.length)+' sales rows matched before filters · '+fmtNum(new Set(d.missing.map(r=>r.SKU.replace(/-[^-]*$/,'').trim().toLowerCase())).size)+' unmatched base SKUs. See Unmapped for details.';
   data=d;display();review();lock(false);
  };
 }
function refresh(){
 invalidate();worker?.terminate();worker=null;el('mappingFile').value='';
 state.textContent='Loading SKU mapping from GitHub…';
 try{start();worker.postMessage({preload:true})}catch(e){state.textContent=e.message}
}
el('refreshMap').onclick=refresh;
el('processSales').onclick=()=>{
 invalidate();lock(true);notice('Starting import…');
 try{
  start();
  worker.postMessage({files,dedup:el('dedup').checked,snapshots:el('snapshots').checked,mapping:el('mappingFile').files[0]});
 }catch(e){fail(e.message)}
};
function fail(msg){notice(msg);lock(false)}
function allowed(r){
 const s=String(r.OrderStatus).trim().toLowerCase();
 return !(el('cancelled').checked&&s==='cancelled'||el('submitted').checked&&s==='order submitted');
}
function review(){
 const {rows,duplicates,conflicts,missing,total}=data;
 const patterns=EXCLUDED_PATTERNS.map(x=>x.toLowerCase()).filter(Boolean);
 const ready=[],excluded=[],companies=[];
 for(const r of rows){
  if(!allowed(r))excluded.push(r);
  else if(patterns.some(p=>String(r.CompanyName).toLowerCase().includes(p)))companies.push(r);
  else ready.push(r);
 }
 sets={Ready:ready,'Removed duplicates':duplicates,'Order audit':conflicts,'Excluded statuses':excluded,'Excluded companies':companies,'Unmapped (all statuses)':missing};
 const unresolved=conflicts.filter(r=>r.Resolution.startsWith('Unresolved')).length;
 notice(unresolved?fmtNum(unresolved)+' conflicting lines withheld. See Order audit.':duplicates.length?'Check removed duplicates before opening. Identical lines can be legitimate.':'Review the totals below.');
 el('numbers').innerHTML=Object.entries({Imported:total,...sets}).map(([k,v])=>'<div>'+k+'<b>'+fmtNum(typeof v==='number'?v:v.length)+'</b></div>').join('');
 el('view').replaceChildren(...Object.keys(sets).map(k=>new Option(k,k)));
 el('findRow').value='';el('review').hidden=false;
 el('openReports').disabled=!ready.length;
 preview();el('review').scrollIntoView({block:'nearest'});
}
function preview(){
 if(!sets)return;
 const q=el('findRow').value.trim().toLowerCase(),list=sets[el('view').value];
 const matches=q?list.filter(r=>[r.ID,r.SKU,r.CompanyName].some(v=>String(v).toLowerCase().includes(q))):list;
 const cols=['ID','CreatedAt','CompanyName','SKU','Quantity','Total','Currency','OrderStatus','Model'];
 if(list===data.conflicts)cols.unshift('Resolution');
 if(list===data.conflicts||list===data.duplicates)cols.unshift('Source');
 paginate(el('reviewPages'),matches,part=>{
  el('preview').innerHTML=part.length?'<table><thead><tr>'+cols.map(k=>'<th>'+k+'</th>').join('')+'</tr></thead><tbody>'+part.map(r=>'<tr>'+cols.map(k=>'<td>'+escapeHtml(r[k]??'')+'</td>').join('')+'</tr>').join('')+'</tbody></table>':'No matching rows.';
  el('preview').scrollTop=0;
 });
}
el('view').onchange=()=>{el('findRow').value='';preview()};
el('findRow').oninput=()=>{clearTimeout(timer);timer=setTimeout(preview,180)};
el('merged').onclick=async()=>{
 lock(true);notice('Preparing Excel…');
 let w;
 try{
  await prepareFX(data.rows);
  w=new Worker('../../salesmerger-export-worker.js');
  w.onerror=e=>{w.terminate();fail(e.message||'Export worker unavailable')};
  w.onmessage=({data:d})=>{
   if(d.progress)return notice(d.text+'…');
   w.terminate();if(d.error)return fail(d.error);
   downloadBlob(new Blob([d.buffer]),'Sales_Merged_'+new Date().toISOString().slice(0,10)+'.xlsx');
   notice('Excel ready.');lock(false);
  };
  const {rows,headers,original,duplicates,conflicts,missing}=data;
  for(const r of rows){
   r.USD_Rate=rateFor(r);r.USD_Total=Number(r.Total)*r.USD_Rate;
   r.FX_Source=overrides.has(String(r.Currency).trim().toUpperCase())?'Manual':fxLabel;
  }
  w.postMessage({rows:rows.filter(allowed),headers:[...headers,'USD_Rate','USD_Total','FX_Source'],original,duplicates,conflicts,unmapped:missing});
 }catch(e){w?.terminate();fail(e.message)}
};
el('openReports').onclick=async()=>{
 lock(true);notice('Preparing reports…');
 await new Promise(r=>setTimeout(r,40));
 try{
  await prepareFX(data.rows);
  const status=new Set(data.rows.filter(allowed).map(r=>String(r.OrderStatus).trim()));
  await buildAll({rows:data.rows.map(r=>({...r})),skuMap:data.skuMap,status});
  el('imports').textContent=csv(files[0])?'Add more CSVs / Review':'Import / Review';
  notice('');dlg.close();
 }catch(e){notice(e.message);console.error(e)}finally{lock(false)}
};
refresh();dlg.showModal();
})();