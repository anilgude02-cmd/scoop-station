function setup(){const p=PropertiesService.getScriptProperties();p.setProperty('SHEET_ID',SpreadsheetApp.getActiveSpreadsheet().getId());if(!p.getProperty('SECRET'))p.setProperty('SECRET',Utilities.getUuid()+Utilities.getUuid());const s=getSheet_();s.setFrozenRows(1);}
function getSheet_(){const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));let s=ss.getSheetByName('Orders');if(!s){s=ss.insertSheet('Orders');}if(!s.getLastRow()){s.appendRow(['Order ID','Name','Phone','Items','Amount','Payment','Delivery','Created','Paid at','Delivered at','Request ID','Items JSON']);s.getRange('A1:L1').setFontWeight('bold');s.getRange('C:C').setNumberFormat('@');}return s;}
function reply_(ok,result,error){return ContentService.createTextOutput(JSON.stringify({ok:ok,result:result,error:error})).setMimeType(ContentService.MimeType.JSON);}
function parse_(r){return {id:r[0],name:r[1],phone:String(r[2]),items:JSON.parse(r[11]),total:r[4],status:r[5],delivery:r[6],created:r[7],paidAt:r[8],deliveredAt:r[9],requestId:r[10]};}
function doPost(e){let lock;try{const b=JSON.parse(e.postData.contents);const secret=PropertiesService.getScriptProperties().getProperty('SECRET');if(!secret||b.secret!==secret)return reply_(false,null,'Unauthorized');lock=LockService.getScriptLock();lock.waitLock(10000);const s=getSheet_();const rows=s.getDataRange().getValues().slice(1);if(b.action==='list')return reply_(true,rows.map(parse_));if(b.action==='create'){const o=b.order;const old=rows.find(r=>r[10]===o.requestId);if(old)return reply_(true,parse_(old));s.appendRow([o.id,"'"+o.name,"'"+o.phone,o.items.map(i=>i.name+' x '+i.qty).join(', '),o.total,o.status,o.delivery,o.created,'','',o.requestId,JSON.stringify(o.items)]);SpreadsheetApp.flush();return reply_(true,o);}const i=rows.findIndex(r=>r[0]===b.id);if(i<0)return reply_(false,null,'Unknown order');const o=parse_(rows[i]);if(b.action==='verifyPayment'){
if(o.requestId!==b.requestId)return reply_(false,null,'Unauthorized');
if(o.status==='PAID')return reply_(true,o);
if(!/^\d{12}$/.test(b.utr))return reply_(false,null,'Invalid reference');
const p=s.getParent().getSheetByName('Payments');if(!p)return reply_(false,null,'Payments sheet missing');
const records=p.getDataRange().getValues();const matches=[];for(let j=1;j<records.length;j++)if(String(records[j][0])===b.utr)matches.push(j);
if(matches.length!==1)return reply_(true,{...o,verification:'PENDING'});
const j=matches[0],r=records[j];const received=new Date(r[4]).getTime(),created=new Date(o.created).getTime();
if(!Number.isFinite(received)||!Number.isFinite(created)||received<created||received>created+30*60000||Date.now()>created+30*60000||Math.round(Number(r[1])*100)!==Math.round(Number(o.total)*100))return reply_(true,{...o,verification:'REVIEW'});
if(r[6]!=='UNCLAIMED'&&!(r[6]==='CLAIMED'&&r[7]===o.id))return reply_(true,{...o,verification:'REVIEW'});
// Email does not bind a payment to an order. Staff must confirm ownership.
return reply_(true,{...o,verification:'MATCHED_REVIEW'});
}else if(b.action==='confirmReference'){
if(o.status==='PAID')return reply_(true,o);
if(!/^\d{12}$/.test(b.utr))return reply_(false,null,'Invalid reference');
const p=s.getParent().getSheetByName('Payments');const records=p.getDataRange().getValues();const matches=[];for(let j=1;j<records.length;j++)if(String(records[j][0])===b.utr)matches.push(j);
if(matches.length!==1)return reply_(false,null,'Reference not uniquely found');
const j=matches[0],r=records[j];if(Math.round(Number(r[1])*100)!==Math.round(Number(o.total)*100)||!(r[6]==='UNCLAIMED'||(r[6]==='CLAIMED'&&r[7]===o.id)))return reply_(false,null,'Payment mismatch or already claimed');
p.getRange(j+1,7,1,3).setValues([['CLAIMED',o.id,new Date()]]);SpreadsheetApp.flush();
o.status='PAID';o.paidAt=new Date().toISOString();s.getRange(i+2,6).setValue(o.status);s.getRange(i+2,9).setValue(o.paidAt);
}else if(b.action==='pay'&&o.status!=='PAID'){o.status='PAID';o.paidAt=new Date().toISOString();s.getRange(i+2,6).setValue(o.status);s.getRange(i+2,9).setValue(o.paidAt);}else if(b.action==='deliver'){if(o.status!=='PAID')return reply_(false,null,'Payment required');if(o.delivery!=='DELIVERED'){o.delivery='DELIVERED';o.deliveredAt=new Date().toISOString();s.getRange(i+2,7).setValue(o.delivery);s.getRange(i+2,10).setValue(o.deliveredAt);}}else if(!['get','pay'].includes(b.action))return reply_(false,null,'Unknown action');SpreadsheetApp.flush();return reply_(true,o);}catch(err){return reply_(false,null,'Spreadsheet operation failed');}finally{if(lock&&lock.hasLock())lock.releaseLock();}}
