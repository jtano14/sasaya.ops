/** January billing preparation. Owner-only, private script properties. No issuance or email. */
const OPS_BILLING_PROFILE_FIELDS_=['company','registration','address','telephone','fax','bank','payee','dueRule'];
function opsBillingProfile_(property){
 if(!['BAMBOO','CHOKO','HIKARI'].includes(property))throw new Error('Invalid property.');
 const props=PropertiesService.getScriptProperties(),raw=props.getProperty('OPS_BILLING_PROFILE_'+property);
 if(!raw)return null;
 const profile=JSON.parse(raw),seal=opsBillingSharedSeal_(props)||props.getProperty('OPS_BILLING_SEAL_'+property)||'';
 return {...profile,seal};
}
function opsBillingCleanProfile_(entry){
 if(!entry||typeof entry!=='object')throw new Error('Missing invoice profile.');
 const clean={};
 for(const k of OPS_BILLING_PROFILE_FIELDS_){
  const value=String(entry[k]||'').trim();if(value.length>400||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value))throw new Error('Invalid profile field.');
  if(k!=='fax'&&!value)throw new Error('Required profile field missing: '+k);
  clean[k]=value;
 }
 if(!/^T\d{13}$/.test(clean.registration))throw new Error('Registration number must contain T and 13 digits.');
 if(!['MONTH_END','15','20','25'].includes(clean.dueRule))throw new Error('Invalid payment deadline.');
 if(entry.recipient){const v=String(entry.recipient).trim();if(v.length>200||/[\u0000-\u001f]/.test(v))throw new Error('Invalid recipient.');clean.recipient=v;}
 return clean;
}
function opsBillingSharedSeal_(props){
 const count=Number(props.getProperty('OPS_BILLING_SHARED_SEAL_COUNT')||0);
 if(!Number.isInteger(count)||count<1||count>30)return '';
 let seal='';for(let i=0;i<count;i++){const part=props.getProperty('OPS_BILLING_SHARED_SEAL_'+i);if(!part)return '';seal+=part;}
 return /^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/]+={0,2}$/.test(seal)?seal:'';
}
function opsImportBillingProfiles(bundle){
 assertOwner_();if(!bundle||bundle.version!==1||bundle.confirmed!==true)throw new Error('Verify the template details and corporate seal before import.');
 const seal=String(bundle.seal||'');if(!/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/]+={0,2}$/.test(seal)||seal.length>180000)throw new Error('Invalid or oversized corporate seal.');
 const updates={},now=new Date().toISOString();
 for(const p of ['BAMBOO','CHOKO','HIKARI'])updates['OPS_BILLING_PROFILE_'+p]=JSON.stringify({...opsBillingCleanProfile_(bundle.profiles?.[p]),confirmedAt:now});
 if(bundle.hikariCharge){
  const h=bundle.hikariCharge,month=String(h.month||'');opsBillingPlan_(month);
  if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(h.serviceMonth)||!Number.isSafeInteger(h.gross)||h.gross<0||h.gross>100000000||!['NON_TAXABLE','TAXABLE_10'].includes(h.taxType))throw new Error('Invalid Hikari charge.');
  const d=opsReviewData();if(!d.registry.enabled||d.registry.hikari.length!==1||d.invoices.some(x=>x.property==='HIKARI'&&x.cycle===month))throw new Error('Hikari current draft unavailable; no profiles imported.');
  updates['OPS_BILLING_HIKARI_'+month]=JSON.stringify({account:d.registry.hikari[0].key,serviceMonth:h.serviceMonth,gross:h.gross,taxType:h.taxType,tax:h.taxType==='TAXABLE_10'?Math.floor(h.gross/11):0,confirmedAt:now});
 }
 const parts=seal.match(/.{1,7500}/g);updates.OPS_BILLING_SHARED_SEAL_COUNT=String(parts.length);
 parts.forEach((part,i)=>{updates['OPS_BILLING_SHARED_SEAL_'+i]=part});
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{const props=PropertiesService.getScriptProperties();props.setProperties(updates);return Object.fromEntries(['BAMBOO','CHOKO','HIKARI'].map(p=>[p,opsBillingProfile_(p)]));}finally{lock.releaseLock();}
}
function opsSaveBillingProfile(property,entry){
 assertOwner_();if(!['BAMBOO','CHOKO','HIKARI'].includes(property)||!entry||entry.confirmed!==true)throw new Error('Verify issuer and remittance information first.');
 const clean=opsBillingCleanProfile_(entry);
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const props=PropertiesService.getScriptProperties(),old=opsBillingProfile_(property);
  if(old?.recipient&&!clean.recipient)clean.recipient=old.recipient;
  clean.confirmedAt=new Date().toISOString();
  props.setProperty('OPS_BILLING_PROFILE_'+property,JSON.stringify(clean));
  return opsBillingProfile_(property);
 }finally{lock.releaseLock();}
}
function opsBillingPlan_(month){
 const plan=opsDraftPlan_(month),previous=opsShiftMonth_(month+'-01',-1).slice(0,7);
 const issue=new Date(Date.parse(month+'-01T00:00:00Z')-86400000).toISOString().slice(0,10);
 plan.CHOKO={...plan.CHOKO,issue,utility:previous};
 plan.HIKARI={...plan.HIKARI,issue,rent:previous};
 for(const p of Object.keys(plan))plan[p].dueMonth=month;
 return plan;
}
function opsBillingDraftAdapt_(month,v){
 const d=opsReviewData(),plan=opsBillingPlan_(month);v.plan=plan;
 v.chokoEvidence=d.utility.filter(x=>x.property==='CHOKO'&&x.month===plan.CHOKO.utility&&!/duplicate|excluded/i.test(x.status));
 const raw=PropertiesService.getScriptProperties().getProperty('OPS_BILLING_HIKARI_'+month);
 const charge=raw?JSON.parse(raw):null;
 v.hikariCharge=charge&&v.hikari.length===1&&charge.account===v.hikari[0].key?charge:null;
 return v;
}
function opsBillingDraftPreview(month){assertOwner_();return opsBillingDraftAdapt_(month,opsDraftPreview(month));}
function opsBillingApproveUtilityLiability(room,month){assertOwner_();return opsBillingDraftAdapt_(month,opsApproveUtilityLiability(room,month));}
function opsSaveHikariBillingCharge(month,entry){
 assertOwner_();opsBillingPlan_(month);
 if(!entry||entry.confirmed!==true||!/^\d{4}-(0[1-9]|1[0-2])$/.test(entry.serviceMonth)||!Number.isSafeInteger(entry.gross)||entry.gross<0||entry.gross>100000000||!['NON_TAXABLE','TAXABLE_10'].includes(entry.taxType))throw new Error('Confirm period, gross amount and tax classification.');
 const d=opsReviewData();if(!d.registry.enabled||d.registry.hikari.length!==1||d.invoices.some(x=>x.property==='HIKARI'&&x.cycle===month))throw new Error('Hikari current draft unavailable.');
 const charge={account:d.registry.hikari[0].key,serviceMonth:entry.serviceMonth,gross:entry.gross,taxType:entry.taxType,tax:entry.taxType==='TAXABLE_10'?Math.floor(entry.gross/11):0,confirmedAt:new Date().toISOString()};
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{PropertiesService.getScriptProperties().setProperty('OPS_BILLING_HIKARI_'+month,JSON.stringify(charge));}finally{lock.releaseLock();}
 return opsBillingDraftPreview(month);
}
function opsBillingPreparation(month){
 assertOwner_();const plan=opsBillingPlan_(month),d=opsReviewData();if(!d.registry.enabled)throw new Error('Confidential review disabled.');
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
