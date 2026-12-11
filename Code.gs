// দৈনিক রিপোর্ট — Google Sheet ব্যাকএন্ড (Apps Script)
const FIELDS=['quran','hadith','lit','jamat','dawat','ktar','rukon','kormi','books','family','social','time','safor','keep','self'];
const BOOL=['quran','family','social','keep','self'];
const WF=['grp','soh','kb','rb','ek'];
const SH={Members:['id','name','mobile','branch','pass','duty'],
  Reports:['id','mid','name','date'].concat(FIELDS,['cdate','cname','ctext','mcm']),
  Comments:['id','mid','date','name','text'],
  MyWork:['id','mid','name','date'].concat(WF),
  Targets:['mid','type','idx','name','enroll','contact'],
  Config:['key','value']};
const CK=['org','addr','title','note','logo'];
const cfg=()=>{const o={};rows('Config').forEach(r=>o[r.key]=r.value);return o};
const TYPES={d:5,k:4,s:3};

function sheet(n){
  const ss=SpreadsheetApp.getActiveSpreadsheet();let s=ss.getSheetByName(n);
  if(!s){s=ss.insertSheet(n);s.appendRow(SH[n]);s.getRange(1,1,1,SH[n].length).setFontWeight('bold');s.setFrozenRows(1);
    s.getRange(1,1,1000,SH[n].length).setNumberFormat('@');} // সব কলাম টেক্সট (মোবাইলের ০ ও তারিখ ঠিক রাখতে)
  // কলামের গঠন বদলালে পুরনো তথ্য নতুন ক্রমে সাজিয়ে নেয়
  const h=s.getRange(1,1,1,Math.max(1,s.getLastColumn())).getValues()[0].map(String);
  if(String(h)!=String(SH[n])){
    const v=s.getDataRange().getValues(),lr=s.getLastRow(),lc=s.getLastColumn();
    const old=v.slice(1).filter(r=>r[0]!=='').map(r=>Object.fromEntries(h.map((k,i)=>[k,String(r[i])])));
    if(n=='Reports'&&!h.includes('ktar'))old.forEach(o=>{o.ktar=o.kormi||'0';o.kormi='0'});
    if(lr>1)s.getRange(2,1,lr-1,lc).clearContent();
    s.getRange(1,1,1,SH[n].length).setValues([SH[n]]).setFontWeight('bold');
    if(old.length){const rg=s.getRange(2,1,old.length,SH[n].length);rg.setNumberFormat('@');rg.setValues(old.map(o=>SH[n].map(k=>o[k]==null?'':o[k])))}}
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
const toRep=(o,wm)=>{const r={id:o.id,mid:o.mid,date:o.date},w=wm[o.id]||{};WF.forEach(k=>r[k]=Number(w[k])||0);['cdate','cname','ctext'].forEach(k=>r[k]=o[k]||'');r.mcm=o.mcm||'';FIELDS.forEach(k=>r[k]=BOOL.includes(k)?o[k]=='1':Number(o[k])||0);return r};

function doGet(){return out({ok:true,msg:'চালু আছে'})}
function doPost(e){
  const L=LockService.getScriptLock();L.waitLock(25000);
  try{return out(handle(JSON.parse(e.postData.contents)))}
  catch(x){return out({ok:false,err:String(x)})}
  finally{L.releaseLock()}}

function saveTargets(mid,T){
  const list=rows('Targets').filter(r=>r.mid!=mid);
  Object.keys(TYPES).forEach(t=>{for(let i=0;i<TYPES[t];i++){const x=(T[t]||[])[i]||{};
    list.push({mid,type:t,idx:i,name:x.n||'',enroll:x.e||'',contact:Array.isArray(x.c)?x.c.join(','):(x.c||'')})}});
  put('Targets',list)}

// শুধু নতুন সদস্য যোগ করে; পুরনো কোনো তথ্য বদলাতে বা দেখাতে পারে না
function register(m){
  const t=k=>String(m[k]||'').trim().slice(0,100);
  const o={id:Date.now().toString(36)+Math.random().toString(36).slice(2,6),name:t('name'),mobile:t('mobile'),branch:t('branch'),pass:t('pass'),duty:t('duty')};
  if(!o.name||!o.pass)return{ok:false,err:'নাম ও পাসওয়ার্ড দিন'};
  if(!/^0\d{10}$/.test(o.mobile))return{ok:false,err:'সঠিক ১১ সংখ্যার মোবাইল নং দিন'};
  if([o.name,o.branch,o.pass,o.duty].some(v=>/^[=+]/.test(v)))return{ok:false,err:'কোনো ঘর = বা + দিয়ে শুরু করা যাবে না'};
  const list=rows('Members');
  if(list.some(r=>r.mobile==o.mobile))return{ok:false,err:'এই মোবাইল নং দিয়ে আগেই রেজিস্ট্রেশন করা হয়েছে'};
  list.push(o);put('Members',list);
  return{ok:true,id:o.id,name:o.name}}

function handle(q){
  if(q.a=='names')return{ok:true,names:rows('Members').map(m=>({id:m.id,name:m.name})),cfg:cfg()};
  if(q.a=='register')return register(q.m||{}); // লগইন ছাড়াই নতুন সদস্য রেজিস্ট্রেশন
  const bad={ok:false,err:'ভুল ইউজার/পাসওয়ার্ড'},adm=q.u=='admin';let me=null;
  if(adm){if(q.p!=adminPass())return bad}
  else{me=rows('Members').find(m=>m.id==q.u);if(!me||me.pass!=q.p)return bad}
  const mine=mid=>adm||mid==q.u;

  if(q.a=='data'){
    const targets={},wm={};rows('MyWork').forEach(w=>wm[w.id]=w);
    rows('Targets').filter(r=>mine(r.mid)).forEach(r=>{
      const T=targets[r.mid]=targets[r.mid]||{d:[],k:[],s:[]};
      T[r.type][+r.idx]={n:r.name,e:r.enroll,c:r.contact?r.contact.split(','):[]}});
    const cm=rows('Comments').filter(c=>mine(c.mid)).concat(rows('Reports').filter(r=>mine(r.mid)&&r.ctext).map(r=>({id:'L'+r.id,mid:r.mid,date:r.cdate||r.date,name:r.cname,text:r.ctext})));
    return{ok:true,cfg:cfg(),comments:cm,members:adm?rows('Members'):[me],targets,
      reports:rows('Reports').filter(r=>mine(r.mid)).map(r=>toRep(r,wm))}}

  if(q.a=='saveReports'){if(adm)return{ok:false,err:'এডমিন রিপোর্ট এন্ট্রি বা এডিট করতে পারবেন না'};
    const names={};rows('Members').forEach(m=>names[m.id]=m.name);
    const list=rows('Reports'),wl=rows('MyWork');
    (q.reps||[]).forEach(x=>{if(!mine(x.mid))return;
      const o={id:x.id,mid:x.mid,name:names[x.mid]||'',date:x.date};
      FIELDS.forEach(k=>o[k]=BOOL.includes(k)?(x[k]?1:0):(Number(x[k])||0));WF.forEach(k=>o[k]=Number(x[k])||0);const old=list.find(r=>r.id==o.id);['cdate','cname','ctext'].forEach(k=>o[k]=old?old[k]||'':'');o.mcm=x.mcm||'';
      const i=list.findIndex(r=>r.id==o.id);if(i>=0)list[i]=o;else list.push(o);const j=wl.findIndex(r=>r.id==o.id);if(j>=0)wl[j]=o;else wl.push(o)});
    put('Reports',list);put('MyWork',wl);
    if(q.T&&mine(q.mid))saveTargets(q.mid,q.T);
    return{ok:true}}

  if(q.a=='saveComment'){const c=q.c;if(!mine(c.mid))return bad;const L=rows('Comments');L.push({id:c.id,mid:c.mid,date:c.date,name:c.name,text:c.text});put('Comments',L);return{ok:true}}
  if(q.a=='delReport'){put('Reports',rows('Reports').filter(r=>!(r.id==q.id&&mine(r.mid))));put('MyWork',rows('MyWork').filter(r=>!(r.id==q.id&&mine(r.mid))));return{ok:true}}
  if(q.a=='saveTargets'){if(!mine(q.mid))return bad;saveTargets(q.mid,q.T);return{ok:true}}

  if(!adm)return{ok:false,err:'অনুমতি নেই'};
  if(q.a=='delComment'){if(String(q.id).charAt(0)=='L'){const rid=q.id.slice(1);put('Reports',rows('Reports').map(r=>{if(r.id==rid){r.ctext='';r.cname='';r.cdate=''}return r}))}else put('Comments',rows('Comments').filter(c=>c.id!=q.id));return{ok:true}}
  if(q.a=='saveMember'){
    const m=q.m,list=rows('Members'),i=list.findIndex(r=>r.id==m.id);
    if(i>=0)list[i]=m;else list.push(m);put('Members',list);
    put('Reports',rows('Reports').map(r=>{if(r.mid==m.id)r.name=m.name;return r}));put('MyWork',rows('MyWork').map(r=>{if(r.mid==m.id)r.name=m.name;return r}));
    return{ok:true}}
  if(q.a=='delMember'){
    put('Members',rows('Members').filter(r=>r.id!=q.id));
    put('Reports',rows('Reports').filter(r=>r.mid!=q.id));
    put('Targets',rows('Targets').filter(r=>r.mid!=q.id));put('MyWork',rows('MyWork').filter(r=>r.mid!=q.id));put('Comments',rows('Comments').filter(r=>r.mid!=q.id));
    return{ok:true}}
  if(q.a=='saveSettings'){put('Config',CK.map(k=>({key:k,value:(q.cfg||{})[k]||''})));return{ok:true}}
  if(q.a=='adminPass'){PropertiesService.getScriptProperties().setProperty('AP',q.np);return{ok:true}}
  return{ok:false,err:'অজানা অনুরোধ'}}
