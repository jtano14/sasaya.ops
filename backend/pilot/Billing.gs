/** January billing preparation. Owner-only, private script properties. No issuance or email. */
const OPS_BILLING_PROFILE_FIELDS_=['company','registration','address','telephone','fax','bank','payee','dueRule'];
function opsBillingProfile_(property){
 if(!['BAMBOO','CHOKO','HIKARI'].includes(property))throw new Error('Invalid property.');
 const props=PropertiesService.getScriptProperties(),raw=props.getProperty('OPS_BILLING_PROFILE_'+property);
 if(!raw)return null;
 const profile=JSON.parse(raw),seal=props.getProperty('OPS_BILLING_SEAL_'+property)||'';
 return {...profile,seal};
}
function opsSaveBillingProfile(property,entry){
 assertOwner_();if(!['BAMBOO','CHOKO','HIKARI'].includes(property)||!entry||entry.confirmed!==true)throw new Error('Verify issuer and remittance information first.');
 const clean={};
 for(const k of OPS_BILLING_PROFILE_FIELDS_){
  const value=String(entry[k]||'').trim();if(value.length>400||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value))throw new Error('Invalid profile field.');
  if(k!=='fax'&&!value)throw new Error('Required profile field missing: '+k);
  clean[k]=value;
 }
 if(!/^T\d{13}$/.test(clean.registration))throw new Error('Registration number must contain T and 13 digits.');
 if(!['MONTH_END','15','20','25'].includes(clean.dueRule))throw new Error('Invalid payment deadline.');
 const seal=String(entry.seal||'');
 if(seal&&(!/^data:image\/(png|jpeg);base64,[A-Za-z0-9+/]+={0,2}$/.test(seal)||seal.length>8000))throw new Error('Seal image too large or invalid. Use a small PNG or JPG.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const props=PropertiesService.getScriptProperties();
  clean.confirmedAt=new Date().toISOString();
  props.setProperties({['OPS_BILLING_PROFILE_'+property]:JSON.stringify(clean),['OPS_BILLING_SEAL_'+property]:seal});
  return opsBillingProfile_(property);
 }finally{lock.releaseLock();}
}
function opsBillingPreparation(month){
 assertOwner_();const plan=opsDraftPlan_(month),d=opsReviewData();if(!d.registry.enabled)throw new Error('Confidential review disabled.');
 const db=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('REVIEW_DB_ID'));
 const saved=intakePaySaved_(db).flatMap(s=>s.receipts||[]);
 const previous=opsShiftMonth_(month+'-01',-1).slice(0,7);
 const payments=d.invoices.filter(x=>x.property==='BAMBOO'&&x.cycle===previous&&x.classification==='EXTERNAL'&&Number.isSafeInteger(x.gross)).map(x=>{
  const matching=saved.filter(r=>r.invoiceKey===x.testKey);
  const received=matching.reduce((s,r)=>s+r.amount,0);
  return {room:x.account,cycle:x.cycle,billed:x.gross,received,receiptCount:matching.length,difference:x.gross-received};
 });
 return {month,previous,payments,profiles:Object.fromEntries(Object.keys(plan).map(p=>[p,opsBillingProfile_(p)]))};
}
