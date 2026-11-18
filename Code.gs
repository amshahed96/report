// দৈনিক রিপোর্ট — Google Sheet ব্যাকএন্ড (Apps Script)
const FIELDS=['quran','hadith','lit','jamat','dawat','rukon','kormi','books','family','social','time','safor','keep','self'];
const BOOL=['quran','family','social','keep','self'];
const SH={Members:['id','name','mobile','branch','pass'],
  Reports:['id','mid','name','date'].concat(FIELDS),
  Targets:['mid','type','idx','name','enroll','contact']};
const TYPES={d:5,k:4,s:3};

function sheet(n){
  const ss=SpreadsheetApp.getActiveSpreadsheet();let s=ss.getSheetByName(n);
  if(!s){s=ss.insertSheet(n);s.appendRow(SH[n]);s.getRange(1,1,1,SH[n].length).setFontWeight('bold');s.setFrozenRows(1);
    s.getRange(1,1,1000,SH[n].length).setNumberFormat('@');} // সব কলাম টেক্সট (মোবাইলের ০ ও তারিখ ঠিক রাখতে)
  return s}
function rows(n){
  const v=sheet(n).getDataRange().getValues(),h=v.shift();
  return v.filter(r=>r[0]!=='').map(r=>Object.fromEntries(h.map((k,i)=>[k,String(r[i])])))}
function put(n,list){
  const s=sheet(n),h=SH[n],last=s.getLastRow();
  if(last>1)s.getRange(2,1,last-1,h.length).clearContent();
  if(list.length){const rg=s.getRange(2,1,list.length,h.length);rg.setNumberFormat('@');
    rg.setValues(list.map(o=>h.map(k=>o[k]==null?'':String(o[k]))))}}
const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const adminPass=()=>PropertiesService.getScriptProperties().getProperty('AP')||'admin123';
const toRep=o=>{const r={id:o.id,mid:o.mid,date:o.date};FIELDS.forEach(k=>r[k]=BOOL.includes(k)?o[k]=='1':Number(o[k])||0);return r};

function doGet(){return out({ok:true,msg:'চালু আছে'})}
function doPost(e){
  const L=LockService.getScriptLock();L.waitLock(25000);
  try{return out(handle(JSON.parse(e.postData.contents)))}
  catch(x){return out({ok:false,err:String(x)})}
  finally{L.releaseLock()}}

function saveTargets(mid,T){
  const list=rows('Targets').filter(r=>r.mid!=mid);
  Object.keys(TYPES).forEach(t=>{for(let i=0;i<TYPES[t];i++){const x=(T[t]||[])[i]||{};
    list.push({mid,type:t,idx:i,name:x.n||'',enroll:x.e||'',contact:x.c||''})}});
  put('Targets',list)}

function handle(q){
  if(q.a=='names')return{ok:true,names:rows('Members').map(m=>({id:m.id,name:m.name}))};
  const bad={ok:false,err:'ভুল ইউজার/পাসওয়ার্ড'},adm=q.u=='admin';let me=null;
  if(adm){if(q.p!=adminPass())return bad}
  else{me=rows('Members').find(m=>m.id==q.u);if(!me||me.pass!=q.p)return bad}
  const mine=mid=>adm||mid==q.u;

  if(q.a=='data'){
    const targets={};
    rows('Targets').filter(r=>mine(r.mid)).forEach(r=>{
      const T=targets[r.mid]=targets[r.mid]||{d:[],k:[],s:[]};
      T[r.type][+r.idx]={n:r.name,e:r.enroll,c:r.contact}});
    return{ok:true,members:adm?rows('Members'):[me],targets,
      reports:rows('Reports').filter(r=>mine(r.mid)).map(toRep)}}

  if(q.a=='saveReports'){
    const names={};rows('Members').forEach(m=>names[m.id]=m.name);
    const list=rows('Reports');
    (q.reps||[]).forEach(x=>{if(!mine(x.mid))return;
      const o={id:x.id,mid:x.mid,name:names[x.mid]||'',date:x.date};
      FIELDS.forEach(k=>o[k]=BOOL.includes(k)?(x[k]?1:0):(Number(x[k])||0));
      const i=list.findIndex(r=>r.id==o.id);if(i>=0)list[i]=o;else list.push(o)});
    put('Reports',list);
    if(q.T&&mine(q.mid))saveTargets(q.mid,q.T);
    return{ok:true}}

  if(q.a=='delReport'){put('Reports',rows('Reports').filter(r=>!(r.id==q.id&&mine(r.mid))));return{ok:true}}
  if(q.a=='saveTargets'){if(!mine(q.mid))return bad;saveTargets(q.mid,q.T);return{ok:true}}

  if(!adm)return{ok:false,err:'অনুমতি নেই'};
  if(q.a=='saveMember'){
    const m=q.m,list=rows('Members'),i=list.findIndex(r=>r.id==m.id);
    if(i>=0)list[i]=m;else list.push(m);put('Members',list);
    put('Reports',rows('Reports').map(r=>{if(r.mid==m.id)r.name=m.name;return r}));
    return{ok:true}}
  if(q.a=='delMember'){
    put('Members',rows('Members').filter(r=>r.id!=q.id));
    put('Reports',rows('Reports').filter(r=>r.mid!=q.id));
    put('Targets',rows('Targets').filter(r=>r.mid!=q.id));
    return{ok:true}}
  if(q.a=='adminPass'){PropertiesService.getScriptProperties().setProperty('AP',q.np);return{ok:true}}
  return{ok:false,err:'অজানা অনুরোধ'}}
