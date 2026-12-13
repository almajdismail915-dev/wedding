const HEAD=['ID','Name','Message','Date','Status'];
function sheet_(){const s=SpreadsheetApp.getActive(),h=s.getSheetByName('Messages')||s.insertSheet('Messages');if(!h.getLastRow())h.appendRow(HEAD);return h}
function out_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doGet(){const r=sheet_().getDataRange().getValues().slice(1).filter(x=>x[4]==='visible').reverse().slice(0,200);return out_({ok:true,messages:r.map(x=>({name:String(x[1]),message:String(x[2])}))})}
function doPost(e){const lock=LockService.getScriptLock();try{lock.waitLock(10000);
const d=JSON.parse(e.postData.contents),n=String(d.name||'').trim(),m=String(d.message||'').trim();
if(d.website||!n||!m||n.length>50||m.length>400||/https?:|www\./i.test(n+m))return out_({ok:false,error:'تحقق من الاسم والرسالة (بدون روابط)'});
const c=CacheService.getScriptCache(),k=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5,n+'|'+m,Utilities.Charset.UTF_8)),t='t'+Math.floor(Date.now()/60000),count=Number(c.get(t)||0);
if(c.get(k)||count>=15)return out_({ok:false,error:'تم الإرسال مؤخراً، انتظر قليلاً'});
const safe=v=>/^[=+\-@]/.test(v)?"'"+v:v;
sheet_().appendRow([Utilities.getUuid(),safe(n),safe(m),new Date(),'visible']);
c.put(k,'1',600);c.put(t,String(count+1),120);return out_({ok:true})}
catch(x){return out_({ok:false,error:'تعذّر الحفظ، حاول لاحقاً'})}finally{lock.releaseLock()}}
