/* CeK Lock Kit backend. Paste into Apps Script (Extensions > Apps Script), run setup() once, then Deploy > Web app. */
var SP='Payments',SC='Courses';
var HP=['ID','Time','Name','Email','Plan','Amount','UTR','Status','Code','Device','ActivatedAt','ExpiresAt','Notes'];
var HC=['Slug','Title','Subtitle','Free','Paid','FileId','Updated','Order'];
function setup(){sh_(SP,HP);sh_(SC,HC);Logger.log('Ready. Now set ADMIN_PASS in Project Settings > Script properties, then deploy.')}

function P_(){return PropertiesService.getScriptProperties()}
function cfg_(){var p=P_().getProperties();return{p7:+(p.P7||49),pl:+(p.PL||99),upi:p.UPI||'',pn:p.PN||'CeK Classes',wa:p.WA||'',email:p.EMAIL||'',site:p.SITE||'',repo:p.GH_REPO||'',branch:p.GH_BRANCH||'main'}}
function sh_(n,h){var ss=SpreadsheetApp.getActiveSpreadsheet(),s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.appendRow(h);s.setFrozenRows(1);if(n===SP)s.getRange('G:G').setNumberFormat('@')}return s}
function J_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function rows_(n,h){var v=sh_(n,h).getDataRange().getValues(),o=[];for(var i=1;i<v.length;i++){var r={row:i+1};for(var j=0;j<h.length;j++)r[h[j]]=v[i][j];o.push(r)}return o}
function set_(n,h,row,col,val){sh_(n,h).getRange(row,h.indexOf(col)+1).setValue(val)}
function pay_(){return rows_(SP,HP)}
function findPay_(id){var a=pay_();for(var i=0;i<a.length;i++)if(String(a[i].ID)===String(id))return a[i];return null}

function doGet(e){
 var p=(e&&e.parameter)||{};
 if(p.page==='admin')return HtmlService.createHtmlOutputFromFile('admin').setTitle('CeK Admin');
 try{
  if(p.a==='config'){var c=cfg_();return J_({ok:true,p7:c.p7,pl:c.pl,upi:c.upi,pn:c.pn,wa:c.wa,email:c.email})}
  if(p.a==='submit')return J_(submit_(p));
  if(p.a==='status')return J_(status_(p));
  if(p.a==='content')return content_(p);
 }catch(err){return J_({ok:false,err:'Server error. Please try again.'})}
 return J_({ok:false,err:'CeK Lock Kit'});
}

function submit_(p){
 var name=String(p.name||'').trim().slice(0,80),email=String(p.email||'').trim().toLowerCase().slice(0,120),utr=String(p.utr||'').replace(/\s/g,''),plan=p.plan==='life'?'life':'7d';
 if(name.length<2)return{ok:false,err:'Enter the student name.'};
 if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email))return{ok:false,err:'Enter a valid email.'};
 if(!/^\d{12}$/.test(utr))return{ok:false,err:'UTR must be exactly 12 digits.'};
 var cache=CacheService.getScriptCache(),k='sub_'+email,n=+(cache.get(k)||0);if(n>=5)return{ok:false,err:'Too many requests. Try again later or WhatsApp us.'};
 var lock=LockService.getScriptLock();lock.waitLock(20000);
 try{
  var a=pay_();for(var i=0;i<a.length;i++)if(String(a[i].UTR)===utr&&a[i].Status!=='Rejected')return{ok:false,err:'This UTR was already submitted. If it is yours, tap Check status or WhatsApp us.'};
  var c=cfg_(),amt=plan==='life'?c.pl:c.p7,id=Utilities.getUuid().slice(0,8);
  sh_(SP,HP).appendRow([id,Date.now(),name,email,plan,amt,utr,'Pending','','','','','']);
  cache.put(k,String(n+1),86400);
 }finally{lock.releaseLock()}
 try{if(c.email)MailApp.sendEmail(c.email,'New payment to check: '+name+' ('+amt+')',name+' / '+email+'\nPlan: '+plan+'\nAmount: '+amt+'\nUTR: '+utr+'\n\nCheck your bank statement, then approve in the dashboard.')}catch(e){}
 return{ok:true,msg:'Received. We will approve it after checking the payment, usually within a few hours. Tap Check status later.'};
}
function status_(p){
 var utr=String(p.utr||'').replace(/\s/g,''),email=String(p.email||'').trim().toLowerCase(),a=pay_();
 for(var i=0;i<a.length;i++){var r=a[i];if(String(r.UTR)===utr&&String(r.Email).toLowerCase()===email){
  if(r.Status==='Approved')return{ok:true,status:'Approved',code:r.Code,msg:'Approved'};
  if(r.Status==='Rejected')return{ok:true,status:'Rejected',msg:'We could not match this payment. Check the UTR or WhatsApp us.'};
  if(r.Status==='Revoked')return{ok:true,status:'Revoked',msg:'This access was removed. WhatsApp us.'};
  return{ok:true,status:'Pending',msg:'Still waiting for approval. Please check again later.'}}}
 return{ok:false,err:'No payment found for this UTR and email.'};
}
function code_(){var A='ABCDEFGHJKLMNPQRSTUVWXYZ23456789',h=(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''),s='';for(var i=0;i<10;i++)s+=A.charAt(parseInt(h.substr(i*2,2),16)%32);return'CEK-'+s.slice(0,5)+'-'+s.slice(5)}
function content_(p){
 var cache=CacheService.getScriptCache(),dev=String(p.dev||'').slice(0,64),code=String(p.code||'').trim().toUpperCase(),slug=String(p.course||''),bk='bad_'+dev;
 if(!dev||!code)return J_({ok:false,err:'Enter your code.'});
 if(+(cache.get(bk)||0)>=6)return J_({ok:false,err:'Too many wrong tries. Wait 10 minutes.'});
 var lock=LockService.getScriptLock();lock.waitLock(20000);var rec=null,res;
 try{
  var a=pay_();for(var i=0;i<a.length;i++)if(a[i].Code&&String(a[i].Code)===code){rec=a[i];break}
  if(!rec||rec.Status!=='Approved'){cache.put(bk,String(+(cache.get(bk)||0)+1),600);return J_({ok:false,err:rec&&rec.Status==='Revoked'?'This access was removed. WhatsApp us.':'Wrong code.',fatal:!!rec})}
  var now=Date.now();
  if(rec.Device&&String(rec.Device)!==dev)return J_({ok:false,err:'This code is already used on another device. WhatsApp us to reset it.',fatal:true});
  if(!rec.ActivatedAt){set_(SP,HP,rec.row,'ActivatedAt',now);rec.ActivatedAt=now;if(rec.Plan==='7d'){rec.ExpiresAt=now+7*86400000;set_(SP,HP,rec.row,'ExpiresAt',rec.ExpiresAt)}}
  if(!rec.Device)set_(SP,HP,rec.row,'Device',dev);
  if(rec.ExpiresAt&&now>+rec.ExpiresAt)return J_({ok:false,err:'Your 7-day pass has ended. Buy again to continue.',fatal:true});
 }finally{lock.releaseLock()}
 var c=rows_(SC,HC).filter(function(x){return x.Slug===slug})[0];if(!c)return J_({ok:false,err:'Course not found.'});
 var raw=DriveApp.getFileById(c.FileId).getBlob().getDataAsString();
 return ContentService.createTextOutput('{"ok":true,"plan":'+JSON.stringify(rec.Plan)+',"expires":'+(+rec.ExpiresAt||0)+',"payload":'+raw+'}').setMimeType(ContentService.MimeType.JSON);
}

/* ---------- admin ---------- */
function adminCall(pass,action,a){
 var cache=CacheService.getScriptCache(),f=+(cache.get('adm_fail')||0),real=P_().getProperty('ADMIN_PASS');
 if(f>=5)return{ok:false,err:'Too many wrong passwords. Wait 15 minutes.'};
 if(!real||pass!==real){cache.put('adm_fail',String(f+1),900);return{ok:false,err:'Wrong password.'}}
 cache.remove('adm_fail');a=a||{};
 try{
  if(action==='list')return list_();
  if(action==='approve')return approve_(a.id);
  if(action==='reject'){var r=findPay_(a.id);if(!r)return{ok:false,err:'Not found'};set_(SP,HP,r.row,'Status','Rejected');return{ok:true}}
  if(action==='revoke'){var r2=findPay_(a.id);if(!r2)return{ok:false,err:'Not found'};set_(SP,HP,r2.row,'Status','Revoked');return{ok:true}}
  if(action==='reset'){var r3=findPay_(a.id);if(!r3)return{ok:false,err:'Not found'};set_(SP,HP,r3.row,'Device','');return{ok:true}}
  if(action==='extend'){var r4=findPay_(a.id);if(!r4||!r4.ActivatedAt||r4.Plan!=='7d')return{ok:false,err:'Only a used 7-day pass can be extended.'};set_(SP,HP,r4.row,'ExpiresAt',Math.max(Date.now(),+r4.ExpiresAt)+(+a.days||7)*86400000);return{ok:true}}
  if(action==='settings')return settings_(a);
  if(action==='publish')return publish_(a);
  if(action==='home'){gh_('index.html',Utilities.base64Encode(Utilities.newBlob(home_(rows_(SC,HC))).getBytes()),'Update home page');return{ok:true}}
  if(action==='qr'){gh_('qr.png',String(a.b64||''),'Update QR');return{ok:true}}
 }catch(err){return{ok:false,err:String(err.message||err)}}
 return{ok:false,err:'Unknown action'};
}
function list_(){
 var p=pay_().reverse(),c=cfg_(),tok=!!P_().getProperty('GH_TOKEN'),sum=0,act=0,pend=0;
 p.forEach(function(r){if(r.Status==='Approved'){sum+=+r.Amount||0;if(r.ActivatedAt)act++}if(r.Status==='Pending')pend++;r.Device=r.Device?'set':'';r.Code=r.Code?String(r.Code):''});
 return{ok:true,payments:p,courses:rows_(SC,HC),stats:{collected:sum,pending:pend,active:act},settings:{p7:c.p7,pl:c.pl,upi:c.upi,pn:c.pn,wa:c.wa,email:c.email,site:c.site,repo:c.repo,branch:c.branch,tokenSet:tok}};
}
function approve_(id){
 var lock=LockService.getScriptLock();lock.waitLock(20000);var r;
 try{r=findPay_(id);if(!r)return{ok:false,err:'Not found'};if(r.Status==='Approved')return{ok:true,code:r.Code};
  var code=code_();set_(SP,HP,r.row,'Status','Approved');set_(SP,HP,r.row,'Code',code);r.Code=code}finally{lock.releaseLock()}
 var c=cfg_(),sent=true;
 try{MailApp.sendEmail({to:r.Email,subject:'Your CeK Physics access code',name:'CeK Classes',replyTo:c.email||'',body:'Hi '+r.Name+',\n\nYour payment is confirmed.\n\nAccess code: '+code+'\nPlan: '+(r.Plan==='life'?'Lifetime':'7 days (starts when you first unlock)')+'\n\nOpen '+(c.site||'the course page')+', go to any locked derivation and type the code under "Already have a code?". The code works on one device.\n\nQuestions? WhatsApp '+c.wa+'.\n\nCeK Classes'})}catch(e){sent=false}
 return{ok:true,code:code,emailed:sent};
}
function settings_(a){
 var m={upi:'UPI',pn:'PN',wa:'WA',email:'EMAIL',p7:'P7',pl:'PL',site:'SITE',repo:'GH_REPO',branch:'GH_BRANCH',token:'GH_TOKEN'},p=P_();
 for(var k in m){if(a[k]!==undefined&&String(a[k]).trim()!==''){var v=String(a[k]).trim();if((k==='p7'||k==='pl')&&!/^\d+$/.test(v))return{ok:false,err:'Prices must be numbers'};if(k==='repo'&&!/^[\w.-]+\/[\w.-]+$/.test(v))return{ok:false,err:'Repo must look like owner/name'};p.setProperty(m[k],v)}}
 return{ok:true};
}
function gh_(path,b64,msg){
 var c=cfg_(),tok=P_().getProperty('GH_TOKEN');if(!tok||!c.repo)throw new Error('Set the GitHub repo and token in Settings first.');
 var url='https://api.github.com/repos/'+c.repo+'/contents/'+path,h={Authorization:'Bearer '+tok,Accept:'application/vnd.github+json','X-GitHub-Api-Version':'2022-11-28'};
 var g=UrlFetchApp.fetch(url+'?ref='+encodeURIComponent(c.branch),{headers:h,muteHttpExceptions:true}),body={message:msg,content:b64,branch:c.branch};
 if(g.getResponseCode()===200)body.sha=JSON.parse(g.getContentText()).sha;
 var r=UrlFetchApp.fetch(url,{method:'put',contentType:'application/json',headers:h,payload:JSON.stringify(body),muteHttpExceptions:true});
 if(r.getResponseCode()>=300)throw new Error('GitHub said '+r.getResponseCode()+': '+r.getContentText().slice(0,160));
}
function publish_(a){
 var slug=String(a.slug||'');if(!/^[a-z0-9][a-z0-9-]{2,39}$/.test(slug)||slug==='index'||slug==='admin')return{ok:false,err:'Slug: 3 to 40 letters, digits or dashes.'};
 if(!a.publicHtml||!a.payload)return{ok:false,err:'Missing course data.'};
 JSON.parse(a.payload);
 var pub=String(a.publicHtml).split('__CEK_API__').join(ScriptApp.getService().getUrl()).split('__CEK_COURSE__').join(slug);
 var list=rows_(SC,HC),ex=list.filter(function(x){return x.Slug===slug})[0],fid;
 if(ex){fid=ex.FileId;DriveApp.getFileById(fid).setContent(a.payload)}else fid=DriveApp.createFile('cek-private-'+slug+'.json',a.payload).getId();
 var vals=[slug,a.title||slug,a.subtitle||'',+a.free||0,+a.paid||0,fid,Date.now(),+a.order||list.length+1],s=sh_(SC,HC);
 if(ex)s.getRange(ex.row,1,1,HC.length).setValues([vals]);else s.appendRow(vals);
 gh_(slug+'.html',Utilities.base64Encode(Utilities.newBlob(pub).getBytes()),'Publish '+slug);
 gh_('index.html',Utilities.base64Encode(Utilities.newBlob(home_(rows_(SC,HC))).getBytes()),'Update home page');
 return{ok:true,url:(cfg_().site||'')+slug+'.html'};
}
function esc_(s){return String(s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function home_(cs){
 cs.sort(function(a,b){return a.Order-b.Order});
 var cards=cs.map(function(c,i){return'<a class="card" href="'+esc_(c.Slug)+'.html"><p class="tag">// session '+(i+1)+'</p><h2>'+esc_(c.Title)+'</h2><p class="sb">'+esc_(c.Subtitle)+'</p><span class="go">'+c.Free+' free · '+c.Paid+' locked →</span></a>'}).join('');
 return'<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>CeK Physics 12 · Derivations</title><link rel="preconnect" href="https://fonts.googleapis.com"><link href="https://fonts.googleapis.com/css2?family=Figtree:wght@400&family=Nunito:wght@800&display=swap" rel="stylesheet"><style>'+
 ':root{--bg:#0d0d0f;--pn:#151518;--ink:#ececee;--mut:#9a9aa6;--ln:#2a2a31;--acc:#ff3b46}:root[data-theme=day]{--bg:#fff;--pn:#f5f5f7;--ink:#161616;--mut:#666;--ln:#e2e2e6;--acc:#E50914}'+
 '*{box-sizing:border-box;margin:0}body{background:var(--bg);color:var(--ink);font:400 17px/1.5 Figtree,system-ui,sans-serif;min-height:100vh}main{max-width:1120px;margin:auto;padding:32px 20px 56px}header{display:flex;justify-content:space-between;align-items:center;margin-bottom:40px}'+
 '.logo{font:800 34px/1 Nunito,sans-serif;color:#080808;background:#fff;border-radius:14px;padding:8px 16px 10px}.logo i{font-style:normal;color:#E50914}button{font:400 15px Figtree,sans-serif;color:var(--ink);background:none;border:2px solid var(--ink);border-radius:30px;padding:7px 15px;cursor:pointer}'+
 'h1{font:800 clamp(30px,5vw,48px)/1.15 Nunito,sans-serif}h2{font:800 25px/1.25 Nunito,sans-serif}.sub{color:var(--mut);margin:8px 0 32px}.tag{font:400 14px ui-monospace,Menlo,monospace;color:var(--acc);margin-bottom:8px}.sb{color:var(--mut);margin:10px 0 24px}'+
 '.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:18px}.card{display:flex;flex-direction:column;background:var(--pn);border:1px solid var(--ln);border-radius:18px;padding:24px;color:inherit;text-decoration:none;transition:transform .2s,border-color .2s}.card:hover{transform:translateY(-4px);border-color:var(--acc)}.go{margin-top:auto;color:var(--acc)}.hint{color:var(--mut);font-size:15px;margin-top:28px}</style></head><body><main>'+
 '<header><div class="logo">CeK<i>.</i></div><button id="t">Day mode</button></header><h1>Class 12 Physics · Derivations</h1><p class="sub">Free previews in every session. <span id="pr"></span></p><div class="grid">'+cards+'</div><p class="hint">Best on a laptop. On a phone, turn it sideways.</p></main>'+
 '<script>var r=document.documentElement,b=document.getElementById("t"),v="night";function set(x){r.dataset.theme=x;b.textContent=x==="day"?"Night mode":"Day mode"}try{v=localStorage.getItem("cek-home-theme")||v}catch(e){}set(v);b.onclick=function(){v=v==="day"?"night":"day";set(v);try{localStorage.setItem("cek-home-theme",v)}catch(e){}};'+
 'fetch("'+ScriptApp.getService().getUrl()+'?a=config").then(function(x){return x.json()}).then(function(c){document.getElementById("pr").textContent="Unlock everything: ₹"+c.p7+" for 7 days or ₹"+c.pl+" for lifetime."}).catch(function(){})</script></body></html>';
}
