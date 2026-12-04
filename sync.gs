// Google Apps Script: Extensions > Apps Script in a Google Sheet, paste, Deploy > Web app (Anyone), copy URL into PartoIQ > Sync.
function doPost(e){
  const ss=SpreadsheetApp.getActive(),sh=ss.getSheetByName('Partograph')||ss.insertSheet('Partograph');
  if(sh.getLastRow()===0)sh.appendRow(['Synced','Patient','UHID','Time','FHR','Ctx/10m','Ctx len','Dilatation','Descent','Liquor','Moulding','Pulse','Temp','SBP','DBP','Oxytocin','Notes','Delivered','Analgesia','Analgesia start']);
  JSON.parse(e.postData.contents).forEach(p=>p.entries.forEach(x=>sh.appendRow([new Date(),p.name,p.uhid,new Date(x.t),x.fhr,x.cx,x.cxd,x.dil,x.ds,x.liq,x.mou,x.pulse,x.temp,x.sbp,x.dbp,x.oxy,x.nt,p.done?p.done.mode:'',p.an||'none',p.anT?new Date(p.anT):''])));
  return ContentService.createTextOutput('ok');
}
