/**
 * SPC Inventory -> Google Sheets archive (Google Apps Script).
 * Deploy as a Web App: Execute as "Me"; access "Anyone".
 * Create Script Property SPC_SYNC_KEY with a long random secret.
 * Never commit the secret to GitHub.
 */
const SPC_SHEETS = Object.freeze({
  "Richmond Hill":"1zNDwUNFh-u6r7uplolt295j2ARCdmLKcobbrwhtjSTQ",
  "Blackshear":"1-mYDzbtseQikCCqkme4NByKoKeZACw8a6anp3WKxPEs"
});
function asText(v) {
  const t=String(v == null ? "" : v).slice(0,500);
  return /^[=+@-]/.test(t) ? "'"+t : t; // prevent accidental sheet formulas
}
function response(result){
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}
function doGet(){ return response({app:"SPC Inventory",status:"ready"}); }
function doPost(e){
  const lock=LockService.getScriptLock();
  try {
    const data=JSON.parse(e && e.postData && e.postData.contents || "{}");
    const expected=PropertiesService.getScriptProperties().getProperty("SPC_SYNC_KEY");
    if (!expected || expected.length<24) throw Error("SYNC_KEY_NOT_CONFIGURED");
    if (String(data.key||"") !== expected) throw Error("UNAUTHORIZED");
    const loc=String(data.location||"");
    if (!Object.prototype.hasOwnProperty.call(SPC_SHEETS,loc)) throw Error("UNKNOWN_LOCATION");
    const countId=String(data.countId||"");
    if(!/^\d{10,20}$/.test(countId)) throw Error("INVALID_COUNT_ID");
    const localDate=String(data.localDate||"");
    if(!/^\d{4}-\d{2}-\d{2}$/.test(localDate)) throw Error("INVALID_DATE");
    const lines=Array.isArray(data.lines)?data.lines:[];
    const catalog=Array.isArray(data.catalog)?data.catalog:[];
    if(!lines.length || lines.length>1000 || catalog.length>1000)throw Error("INVALID_ITEMS");
    if(!lines.every(x=>Number.isFinite(Number(x.quantity)) && Number(x.quantity)>=0))throw Error("INVALID_QUANTITY");
    lock.waitLock(30000);
    const ss=SpreadsheetApp.openById(SPC_SHEETS[loc]);
    for (const old of ss.getSheets()) {
      if(old.getName()!=="START HERE" && old.getName()!=="MASTER TEMPLATE" && String(old.getRange("B2").getDisplayValue())===countId) {
        return response({ok:true,duplicate:true,sheet:old.getName()});
      }
    }
    // Both locations must use their own master template.
    const master=ss.getSheetByName("MASTER TEMPLATE");
    if(!master)throw Error("MASTER_TEMPLATE_NOT_FOUND");
    const parts=localDate.split("-");
    const nameBase=Number(parts[1])+"/"+Number(parts[2])+"/"+parts[0].slice(-2);
    let tabName=nameBase, suffix=2;
    while(ss.getSheetByName(tabName))tabName=nameBase+" ("+(suffix++)+")";
    const lastRow=master.getLastRow();
    if(lastRow<6)throw Error("MASTER_TEMPLATE_EMPTY");
    const values=master.getRange(6,1,lastRow-5,9).getValues();
    const byId=new Map(), byName=new Map();
    lines.forEach(x=>{
      if(x.itemId)byId.set(String(x.itemId),x);
      if(x.name)byName.set(String(x.name).trim().toLowerCase(),x);
    });
    const matched=new Set();
    const counts=values.map(r=>{
      if(!r[1])return [""];
      const line=byId.get(String(r[8]||""))||byName.get(String(r[1]).trim().toLowerCase());
      if(!line)return [""];
      matched.add(line);
      return [line.quantity===""||line.quantity==null?"":Number(line.quantity)];
    });
    if(matched.size!==lines.length)throw Error("MASTER_TEMPLATE_UNMATCHED_ITEMS: "+(lines.length-matched.size));
    let tab;
    try {
      tab=master.copyTo(ss);
      tab.setName(tabName);
      tab.showSheet();
      ss.setActiveSheet(tab);
      ss.moveActiveSheet(1);
      tab.getRange("A1").setValue(loc.toUpperCase()+" — INVENTORY COUNT");
      tab.getRange("B2").setNumberFormat("@").setValue(countId);
      tab.getRange("E2").setValue(localDate);
      tab.getRange("B4").clearContent();
      // Write only product rows; never overwrite merged category headings.
      values.forEach((r,i)=>{
        if(!r[1])return;
        tab.getRange(i+6,4).setValue(counts[i][0]);
        tab.getRange(i+6,8).setValue(countId);
      });
      SpreadsheetApp.flush();
      return response({ok:true,sheet:tabName,location:loc,rows:matched.size,template:true});
    }catch(copyError){
      if(tab)ss.deleteSheet(tab);
      throw copyError;
    }
  }catch(err){
    return response({ok:false,error:String(err.message||err)});
  }finally{
    try{lock.releaseLock();}catch(_){}
  }
}
