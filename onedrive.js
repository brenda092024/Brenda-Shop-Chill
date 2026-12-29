'use strict';
/* Keeps all POS data in one Excel file in the signed-in person's OneDrive: GroceryPOS/POS.xlsx */
const GRAPH='https://graph.microsoft.com/v1.0', PATH='/me/drive/root:/GroceryPOS/POS.xlsx';
const SHEETS={
 Products:['id','name','unit','barcode','category','cost','price','pct','stock','low','exp','status'],
 Sales:['doc','date','uid','no','time','ts','sub','disc','tax','vat','incl','total','method','tendered','change','void','cashier','hold','nostock','manual'],
 SaleItems:['sale_uid','id','name','unit','qty','price','cost','line_total'],
 Settings:['key','value'],
 Users:['id','name','role','hash'],
 Log:['id','ts','time','user','action','detail']};
/* a cell holds about 32,000 characters, so long values (pictures) are split over rows */
const CHUNK=30000;
const split=(o)=>Object.entries(o).flatMap(([key,v])=>{v=String(v);return v.length<=CHUNK?[{key,value:v}]:Array.from({length:Math.ceil(v.length/CHUNK)},(_,i)=>({key:key+'#'+i,value:v.slice(i*CHUNK,(i+1)*CHUNK)}))});

function buildBook(m){
 const rows={Products:Object.entries(m.products).map(([id,p])=>({...p,id})),Sales:[],SaleItems:[],Settings:split(m.settings.store||{}),
  Users:Object.entries(m.users||{}).map(([id,u])=>({...u,id})),
  Log:Object.entries(m.log||{}).map(([id,l])=>({...l,id,time:new Date(l.ts).toLocaleString()})).sort((a,b)=>a.ts-b.ts).slice(-3000)};
 for(const [doc,d] of Object.entries(m.days))for(const s of d.sales){
  rows.Sales.push({...s,doc,date:d.date,time:new Date(s.ts).toLocaleTimeString(),void:s.void?'yes':'',hold:s.hold?'yes':'',nostock:s.nostock?'yes':'',manual:s.manual?'yes':''});
  for(const l of s.items)rows.SaleItems.push({...l,sale_uid:s.uid,line_total:Math.round(l.qty*l.price*100)/100})}
 const wb=XLSX.utils.book_new();
 for(const [name,cols] of Object.entries(SHEETS))XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet([cols,...rows[name].map(r=>cols.map(c=>r[c]??''))]),name);
 return XLSX.write(wb,{type:'array',bookType:'xlsx'})}

function parseBook(buf){
 const wb=XLSX.read(buf,{type:'array'});
 for(const n of ['Products','Sales','SaleItems','Settings'])if(!wb.Sheets[n])throw new Error('POS.xlsx has no "'+n+'" sheet. It was not changed. Restore it from OneDrive version history.');
 const rows=n=>wb.Sheets[n]?XLSX.utils.sheet_to_json(wb.Sheets[n],{defval:''}):[], n0=v=>Number(v)||0, str=v=>String(v??'');
 const m={products:{},days:{},settings:{store:{}},users:{},log:{}};
 /* a date typed by hand in Excel arrives as a day number */
 const day=v=>typeof v==='number'&&v?new Date(Math.round((v-25569)*864e5)).toISOString().slice(0,10):str(v);
 rows('Products').forEach((r,i)=>{if(str(r.name).trim()==='')return;const id=str(r.id)||'row'+(i+2)+'-'+str(r.barcode).replace(/\W/g,'');
  m.products[id]={name:str(r.name),unit:str(r.unit),barcode:str(r.barcode),category:str(r.category),cost:n0(r.cost),price:n0(r.price),pct:n0(r.pct),stock:n0(r.stock),low:n0(r.low),exp:day(r.exp),status:str(r.status)==='hold'?'hold':''}});
 const items={};rows('SaleItems').forEach(r=>(items[r.sale_uid]=items[r.sale_uid]||[]).push({id:str(r.id),name:str(r.name),unit:str(r.unit),qty:n0(r.qty),price:n0(r.price),cost:n0(r.cost)}));
 rows('Sales').forEach(r=>{if(!r.uid)return;const doc=str(r.doc)||str(r.date),d=m.days[doc]=m.days[doc]||{date:str(r.date),sales:[]};
  d.sales.push({uid:str(r.uid),no:str(r.no),ts:n0(r.ts),sub:n0(r.sub),disc:n0(r.disc),tax:n0(r.tax),vat:n0(r.vat),incl:str(r.incl),total:n0(r.total),method:str(r.method),tendered:n0(r.tendered),change:n0(r.change),void:r.void==='yes',hold:r.hold==='yes',nostock:r.nostock==='yes',manual:r.manual==='yes',cashier:str(r.cashier),items:items[r.uid]||[]})});
 const parts={};rows('Settings').forEach(r=>{if(!r.key)return;const [k,i]=String(r.key).split('#');if(i===undefined)m.settings.store[k]=str(r.value);else(parts[k]=parts[k]||[])[+i]=str(r.value)});
 for(const k in parts)m.settings.store[k]=parts[k].join('');
 rows('Users').forEach(r=>{if(r.id&&r.hash)m.users[r.id]={name:str(r.name),role:r.role==='admin'?'admin':'cashier',hash:str(r.hash)}});
 rows('Log').forEach(r=>{if(r.id)m.log[r.id]={ts:n0(r.ts),user:str(r.user),action:str(r.action),detail:str(r.detail)}});
 return m}

function excelStore(getToken,onSaved){
 const copy=o=>JSON.parse(JSON.stringify(o)), subs={};
 const blank=()=>({products:{},days:{},settings:{store:{}},users:{},log:{}});
 let mem=blank(), etag=null, fileId=null;
 const fail=async r=>{const e=new Error('OneDrive error '+r.status);e.status=r.status;throw e};
 const graph=async(url,o={})=>fetch(GRAPH+url,{cache:'no-store',...o,headers:{Authorization:'Bearer '+await getToken(),...o.headers}});
 const emit=()=>{for(const c in subs)subs[c].forEach(f=>f(Object.entries(mem[c]).map(([id,d])=>({...copy(d),id}))))};
 async function upload(data,existing){
  const r=await graph(existing?'/me/drive/items/'+fileId+'/createUploadSession':PATH+':/createUploadSession',{method:'POST',
   headers:{'Content-Type':'application/json',...(existing?{'If-Match':etag}:{})},body:JSON.stringify({item:{'@microsoft.graph.conflictBehavior':existing?'replace':'fail'}})});
  if(!r.ok)await fail(r);const {uploadUrl}=await r.json();
  const u=await fetch(uploadUrl,{method:'PUT',headers:{'Content-Range':`bytes 0-${data.byteLength-1}/${data.byteLength}`},body:data});
  if(!u.ok)await fail(u);const item=await u.json();fileId=item.id;etag=item.eTag}
 async function load(){
  const r=await graph(PATH);
  if(r.status===404){try{await upload(buildBook(mem=blank()),false)}catch(e){if(e.status!==409)throw e;return load()}emit();return}
  if(!r.ok)await fail(r);const item=await r.json();if(item.eTag===etag)return;
  const f=await fetch(item['@microsoft.graph.downloadUrl'],{cache:'no-store'});if(!f.ok)await fail(f);
  mem=parseBook(await f.arrayBuffer());fileId=item.id;etag=item.eTag;emit()}
 let inTx=false;
 /* every change is applied to the newest copy of the file; if another device saved first, start again */
 async function tx(fn){
  for(let i=0;i<6;i++){
   await load();const before=copy(mem);
   try{inTx=true;await fn()}catch(e){mem=before;throw e}finally{inTx=false}
   try{await upload(buildBook(mem),true);emit();onSaved?.();return}
   catch(e){mem=before;etag=null;if(![409,412].includes(e.status))throw e;await new Promise(r=>setTimeout(r,300+Math.random()*900))}}
  const e=new Error('busy');e.status=412;throw e}
 const must=()=>{if(!inTx)throw new Error('write outside a transaction')};
 /* the background picture is its own file beside POS.xlsx, so it keeps full quality */
 const PIC='/me/drive/root:/GroceryPOS/background';
 async function putPicture(file){const r=await graph(PIC+':/createUploadSession',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({item:{'@microsoft.graph.conflictBehavior':'replace'}})});
  if(!r.ok)await fail(r);const {uploadUrl}=await r.json();const u=await fetch(uploadUrl,{method:'PUT',headers:{'Content-Range':`bytes 0-${file.size-1}/${file.size}`},body:file});if(!u.ok)await fail(u)}
 async function getPicture(){const r=await graph(PIC);if(!r.ok)await fail(r);const f=await fetch((await r.json())['@microsoft.graph.downloadUrl']);if(!f.ok)await fail(f);return f.blob()}
 return{load,tx,putPicture,getPicture,backup:()=>buildBook(mem),sub(c,f){(subs[c]=subs[c]||[]).push(f)},
  async get(c,id){return mem[c][id]?copy(mem[c][id]):null},
  async set(c,id,d){must();mem[c][id]=copy(d)},
  async del(c,id){must();delete mem[c][id]}}}
