// PartoIQ v3 shared store. Google Sheet > Extensions > Apps Script > paste this file.
// Set KEY to your own passcode, then Deploy > New deployment > Web app (Execute as: Me, Access: Anyone).
const KEY='CHANGE-ME';
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function store(){const ss=SpreadsheetApp.getActive();let sh=ss.getSheetByName('PartoIQ_Data');if(!sh){sh=ss.insertSheet('PartoIQ_Data');sh.getRange(1,1,1,4).setValues([['id','updated','server_time','json']])}return sh}
function ek(x){return x.id||x.t+':'+[x.fhr,x.dil,x.sbp,x.pulse,x.temp,x.cx,x.oxy].join(',')}
function merge(a,b){const A=(a.u||0)>=(b.u||0),base=A?a:b,o=A?b:a,en={},lg={};
  (o.entries||[]).concat(base.entries||[]).forEach(x=>en[ek(x)]=x);(o.anLog||[]).concat(base.anLog||[]).forEach(x=>lg[x.t+'|'+x.type]=x);
  const log=Object.keys(lg).map(k=>lg[k]).sort((x,y)=>x.t-y.t),L=log[log.length-1];
  return Object.assign({},base,{entries:Object.keys(en).map(k=>en[k]).sort((x,y)=>x.t-y.t),anLog:log,an:L?L.type:(base.an==null?null:base.an),anT:L?(L.type?L.t:null):(base.anT==null?null:base.anT),done:base.done||o.done||null,pushT:base.pushT||o.pushT||undefined,del:base.del||o.del||undefined,u:Math.max(a.u||0,b.u||0)})}
function doGet(){return ContentService.createTextOutput('PartoIQ sync ready')}
function doPost(e){const lock=LockService.getScriptLock();lock.waitLock(20000);
  try{const q=JSON.parse(e.postData.contents);if(q.k!==KEY)return out({error:'Wrong passcode'});
    const sh=store(),n=sh.getLastRow()-1,rows=n>0?sh.getRange(2,1,n,4).getValues():[],idx={},now=Date.now();
    rows.forEach((r,i)=>idx[r[0]]=i);
    (q.patients||[]).forEach(p=>{let m=p;if(idx[p.id]!==undefined)m=merge(JSON.parse(rows[idx[p.id]][3]),p);
      const row=[p.id,m.u||now,now,JSON.stringify(m)];
      if(idx[p.id]!==undefined){rows[idx[p.id]]=row;sh.getRange(idx[p.id]+2,1,1,4).setValues([row])}else{sh.appendRow(row);idx[p.id]=rows.length;rows.push(row)}});
    return out({now:now,patients:rows.filter(r=>r[2]>(q.since||0)).map(r=>JSON.parse(r[3]))});
  }catch(err){return out({error:String(err)})}finally{lock.releaseLock()}}
