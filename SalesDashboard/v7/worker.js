importScripts('https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js','https://cdn.jsdelivr.net/npm/papaparse@5.4.1/papaparse.min.js');
const clean=x=>String(x??'').trim(), norm=x=>clean(x).toLowerCase();
const original=['ID','CreatedAt','CompanyName','OrderByName','OrderCreatedByUserType','SKU','Quantity','Total','FloorTotal','Currency','Location','PaymentDate','ShippedDate','OrderStatus','Country','SaleType'];
const extra=['Model','Grade','Model Grade','Pricing SKU','Region'], headers=[...original,...extra];
function region(v){const s=clean(v).toUpperCase();if(s.startsWith('HK_IE_'))return 'IE';if(s.startsWith('SCHJP')||s.startsWith('JP'))return 'JP';if(s.startsWith('DUB')||s.startsWith('IE'))return 'IE';return s.split('_')[0]}
function signature(r){return JSON.stringify(original.map(k=>r[k]))}
function stamp(name){const m=name.match(/(\d{4}-\d{2}-\d{2})T(\d{2})(\d{2})(\d{2})(?:\.(\d{1,3}))?/);if(!m)return NaN;return Date.parse(m[1]+'T'+m[2]+':'+m[3]+':'+m[4]+'.'+(m[5]||'0').padEnd(3,'0')+'Z')}
function groupKey(r){return clean(r.ID)}
function sameMultiset(a,b){if(a.length!==b.length)return false;const m=new Map();for(const r of a){const k=signature(r);m.set(k,(m.get(k)||0)+1)}for(const r of b){const k=signature(r),n=m.get(k)||0;if(!n)return false;m.set(k,n-1)}return true}
function reconcile(sources,allow){const orders=new Map(),out=[],audit=[];for(const source of sources){const local=new Map();for(const r of source.rows){const id=groupKey(r);if(!id)throw Error('Blank order ID in '+source.name);if(!local.has(id))local.set(id,[]);local.get(id).push(r)}for(const [id,lines] of local){if(!orders.has(id))orders.set(id,[]);orders.get(id).push({name:source.name,time:source.time,lines})}}
for(const group of orders.values()){if(group.length===1){out.push(...group[0].lines);continue}const sorted=group.slice().sort((a,b)=>b.time-a.time);const identical=group.every(g=>sameMultiset(group[0].lines,g.lines));const timestamps=group.every(g=>Number.isFinite(g.time))&&new Set(group.map(g=>g.time)).size===group.length;const winner=identical?group[0]:allow&&timestamps?sorted[0]:null;if(winner)out.push(...winner.lines);for(const g of group){if(g===winner)continue;for(const r of g.lines)audit.push({...r,Source:g.name,Resolution:winner?(identical?'Identical snapshot':'Superseded by '+winner.name):'Unresolved — excluded from report'})}}
return {out,audit}}
function splitSkuGrade(sku) {
  sku = (sku==null?'':String(sku)).trim();
  if (!sku || !sku.includes('-')) return [sku, ''];
  const idx = sku.lastIndexOf('-');
  return [sku.slice(0,idx).trim(), sku.slice(idx+1).trim()];
}
function parseSales(buf) {
  const wb = XLSX.read(buf, {type:'array', dense:true, cellDates:true});
  let sheetName = wb.SheetNames.includes('sales_line_item_detail') ? 'sales_line_item_detail' : wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  return XLSX.utils.sheet_to_json(ws, {defval:''});
}
let cached, cacheKey;
async function reference(file){
 const key=file || 'auto';
 if(cached && key===cacheKey)return cached;
 let data;
 if(file)data=await file.arrayBuffer();
 else{
  for(const url of ['https://raw.githubusercontent.com/CYLQAQA/newcolours/main/namematching.xlsx','../../namematching.xlsx']){
   try{
    const res=await fetch(url,{cache:'no-store',signal:AbortSignal.timeout(20000)});
    if(!res.ok)continue;
    const bytes=await res.arrayBuffer();
    if(new Uint8Array(bytes)[0]===80){data=bytes;break}
   }catch{}
  }
  if(!data)throw Error('GitHub mapping unavailable. Refresh mapping or choose a custom workbook.');
 }
 const book=XLSX.read(data,{dense:true,type:'array'});
 const lines=XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]],{header:1,defval:''});
 const h=lines.shift().map(norm), s=h.indexOf('sku'), n=h.indexOf('en_name'),p=h.indexOf('pricing_sku'),c=h.lastIndexOf('en_name')===n?h.indexOf('capacity'):h.lastIndexOf('en_name');
 if(s<0||n<0)throw Error('Mapping needs sku and en_name columns.');
 const map=new Map();
 for(const line of lines){
  const k=norm(line[s]),model=clean(line[n]),capacity=clean(line[c]);
  if(!k||!model)continue;
  const price=clean(line[p]),old=map.get(k);
  if(old===null)continue;
  if(old && (old.model!==model||old.price!==price||old.capacity!==(capacity===model?'':capacity)))map.set(k,null);
  else map.set(k,{model,capacity:capacity===model?'':capacity,price});
 }
 if(!map.size)throw Error('Empty SKU mapping.');
 cacheKey=key;cached=map;return map;
}
function normalizeDate(value){
 if(value instanceof Date)return value;
 const v=clean(value),m=v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(.*)$/);
 return m?m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0')+m[4]:v;
}
async function run({files,dedup,snapshots,mapping}){
 let sources=[],duplicates=[],total=0,counts=[];
 const csv=/\.csv$/i.test(files[0].name);
 for(const file of files){
  postMessage({progress:'Reading '+file.name});
  let rows=[];
  if(csv){
   const parsed=Papa.parse(await file.text(),{delimiter:',',skipEmptyLines:'greedy'});
   if(parsed.errors.length)throw Error(file.name+' • '+parsed.errors[0].message);
   const h=(parsed.data.shift()||[]).map(clean),idx=original.map(k=>h.indexOf(k));
   if(idx.includes(-1)||h.length!==original.length)throw Error(file.name+' • Expected the 16 sales line item columns. Missing '+original.filter(k=>!h.includes(k)).join(', '));
   const seen=new Set();
   for(const line of parsed.data){
    if(line.length!==h.length)throw Error(file.name+' • Invalid field count at data row '+(total+1));
    const r={};for(let j=0;j<idx.length;j++)r[original[j]]=line[idx[j]];
    total++;
    if(dedup){const sig=signature(r);if(seen.has(sig)){duplicates.push({...r,Source:file.name});continue}seen.add(sig)}
    rows.push(r);
   }
   counts.push(parsed.data.length);
  }else{
   rows=parseSales(await file.arrayBuffer());total=rows.length;counts.push(total);
   if(!rows.length||['ID','CompanyName','SKU','CreatedAt','Quantity','Total','OrderStatus'].some(k=>!(k in rows[0])))throw Error('Expected an Excel sales line item report.');
  }
  sources.push({name:file.name,time:stamp(file.name),rows});
 }
 if(!total)throw Error('No sales rows found.');
 postMessage({progress:'Checking overlapping orders'});
 const {out:rows,audit:conflicts}=csv?reconcile(sources,snapshots):{out:sources[0].rows,audit:[]};
 postMessage({progress:'Matching SKUs'});
 const ref=mapping?await reference(mapping):await github(),skuMap=Object.create(null),missing=[];
 for(const r of rows){
  const [base,grade]=splitSkuGrade(r.SKU),key=norm(base),match=ref.get(key);
  if(match)skuMap[base]=match;
  else missing.push(r);
  r.CreatedAt=normalizeDate(r.CreatedAt);
  if(!r.CreatedAt||!Number.isFinite(new Date(r.CreatedAt).getTime()))throw Error('Invalid CreatedAt for order '+r.ID);
  r.SKU=clean(r.SKU);
  r.Model=match?.model||'Unmapped: '+r.SKU;r.Grade=grade;
  r['Model Grade']=match?r.Model+(grade?'-'+grade:''):r.Model;
  r['Pricing SKU']=match?.price||'';r.Region=region(r.Location);
 }
 if(csv)rows.sort((a,b)=>a.CreatedAt.localeCompare(b.CreatedAt)||String(a.ID).localeCompare(String(b.ID)));
 postMessage({rows,counts,total,skuMap,duplicates,conflicts,missing,headers,original});
}
let pending;
function github(){
 if(!pending)pending=reference().then(map=>{
  let count=0;
  for(const entry of map.values())if(entry)count++;
  postMessage({referenceCount:count});
  return map;
 }).catch(err=>{pending=null;postMessage({referenceError:err.message});throw err});
 return pending;
}
self.onmessage=e=>{
 if(e.data.preload){github().catch(()=>{});return}
 run(e.data).catch(err=>postMessage({error:err.message}));
};