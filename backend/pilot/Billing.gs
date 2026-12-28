/** January billing preparation. Owner-only, private script properties. No issuance or email. */
const OPS_BILLING_PROFILE_FIELDS_=['company','registration','address','telephone','fax','bank','payee','dueRule'];
function opsBillingProfile_(property,source,shared){
 if(!['BAMBOO','CHOKO','HIKARI'].includes(property))throw new Error('Invalid property.');
 const props=source||PropertiesService.getScriptProperties(),raw=props.getProperty('OPS_BILLING_PROFILE_'+property);
 if(!raw)return null;
 const profile=JSON.parse(raw),seal=(shared===undefined?opsBillingSharedSeal_(props):shared)||props.getProperty('OPS_BILLING_SEAL_'+property)||'';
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
  const d=opsReviewDataCore_(true);if(!d.registry.enabled||d.registry.hikari.length!==1||d.invoices.some(x=>x.property==='HIKARI'&&x.cycle===month))throw new Error('Hikari current draft unavailable; no profiles imported.');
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
// Preset the most recent explicitly saved contribution for the same account.
// Do not infer an amount or tax classification from an unverified bill.
function opsHikariChargeForMonth_(month,hikari,props,serviceMonth){
 if(hikari.length!==1)return null;
 const account=hikari[0].key,prefix='OPS_BILLING_HIKARI_';
 const read=k=>{const raw=props.getProperty(k);if(!raw)return null;try{return JSON.parse(raw);}catch(_){return null;}};
 const valid=h=>!!(h&&h.account===account&&/^\d{4}-(0[1-9]|1[0-2])$/.test(h.serviceMonth||'')&&Number.isSafeInteger(h.gross)&&h.gross>=0&&h.gross<=100000000&&['NON_TAXABLE','TAXABLE_10'].includes(h.taxType)&&h.tax===(h.taxType==='TAXABLE_10'?Math.floor(h.gross/11):0)&&typeof h.confirmedAt==='string'&&h.confirmedAt);
 const exactKey=prefix+month;
 if(props.getProperty(exactKey)!==null){const h=read(exactKey);return valid(h)?{...h,sourceMonth:month,recurringPreset:false}:null;}
 const priorKeys=props.getKeys().filter(k=>k.startsWith(prefix)&&/^\d{4}-(0[1-9]|1[0-2])$/.test(k.slice(prefix.length))&&k.slice(prefix.length)<month).sort().reverse();
 if(!priorKeys.length)return null;
 const h=read(priorKeys[0]),sourceMonth=priorKeys[0].slice(prefix.length);
 if(!valid(h))return null;
 const latest=hikari[0].latest;
 if(latest&&latest.cycle>=sourceMonth&&latest.cycle<month&&latest.gross!==h.gross)return null;
 return {...h,serviceMonth,sourceMonth,recurringPreset:true};
}
function opsBillingDraftAdapt_(month,v,snapshot,source){
 const d=snapshot||opsReviewDataCore_(true),plan=opsBillingPlan_(month);v.plan=plan;v.chokoAccounts=d.registry.choko;
 v.chokoEvidence=d.utility.filter(x=>x.property==='CHOKO'&&x.month===plan.CHOKO.utility&&!/duplicate|excluded/i.test(x.status));
 v.hikariCharge=opsHikariChargeForMonth_(month,v.hikari,source||opsBillingReadProperties_(),plan.HIKARI.rent);
 return v;
}
function opsBillingDraftPreview(month){assertOwner_();const d=opsBillingReviewSnapshot_(month);return opsBillingDraftAdapt_(month,opsDraftPreviewCore_(month,d),d);}
function opsBillingApproveUtilityLiability(room,month){assertOwner_();return opsBillingDraftAdapt_(month,opsApproveUtilityLiability(room,month));}
function opsSaveHikariBillingCharge(month,entry){
 assertOwner_();opsBillingPlan_(month);
 if(!entry||entry.confirmed!==true||!/^\d{4}-(0[1-9]|1[0-2])$/.test(entry.serviceMonth)||!Number.isSafeInteger(entry.gross)||entry.gross<0||entry.gross>100000000||!['NON_TAXABLE','TAXABLE_10'].includes(entry.taxType))throw new Error('Confirm period, gross amount and tax classification.');
 const d=opsReviewDataCore_(true);if(!d.registry.enabled||d.registry.hikari.length!==1||d.invoices.some(x=>x.property==='HIKARI'&&x.cycle===month))throw new Error('Hikari current draft unavailable.');
 const charge={account:d.registry.hikari[0].key,serviceMonth:entry.serviceMonth,gross:entry.gross,taxType:entry.taxType,tax:entry.taxType==='TAXABLE_10'?Math.floor(entry.gross/11):0,confirmedAt:new Date().toISOString()};
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{PropertiesService.getScriptProperties().setProperty('OPS_BILLING_HIKARI_'+month,JSON.stringify(charge));}finally{lock.releaseLock();}
 return opsBillingDraftPreview(month);
}
/** Private per-invoice annotations. Approved historical receipt balance is not a new supply. */
function opsBillingAnnotationKey_(month,property,account){
 return 'OPS_BILL_ANNOT_'+month+'_'+property+'_'+encodeURIComponent(String(account));
}
function opsBillingAnnotations_(d,month,props){
 const groups={BAMBOO:d.registry.rooms.filter(r=>r.count>0).map(r=>({account:r.room,identity:JSON.stringify([r.room,r.moveIn,r.names])})),CHOKO:d.registry.choko.filter(r=>!r.internal).map(r=>({account:r.key,identity:JSON.stringify([r.key,r.name])})),HIKARI:d.registry.hikari.map(r=>({account:r.key,identity:String(r.key)}))};
 return Object.fromEntries(Object.entries(groups).map(([p,rows])=>[p,rows.map(r=>{
  const raw=props.getProperty(opsBillingAnnotationKey_(month,p,r.account)),stored=raw?JSON.parse(raw):null;
  const valid=stored&&stored.identity===r.identity;
  return {...r,remark:valid?String(stored.remark||''):'',approved:valid?stored.approved||null:null,deferred:valid?stored.deferred||null:null,identityChanged:!!stored&&!valid};
 })]));
}
// Group-company receipts are CEO-confirmed, not bank-reconciled. Keep an owner-only event trail.
function opsGroupPayAccount_(d,x){
 if(x.property==='CHOKO'){
  const n=['C1','SASAYA_INTERNAL','T2','T3','C4','C5'].indexOf(x.account)+1;
  const rows=d.registry.choko.filter(r=>r.key===x.account||(n>0&&String(r.legacyNo)===String(n)));
  return rows.length===1?rows[0].key:null;
 }
 if(x.property==='HIKARI'){
  const rows=d.registry.hikari.filter(r=>r.key===x.account);
  return rows.length===1?rows[0].key:null;
 }
 return null;
}
function opsGroupPayInternal_(d,x){
 if(x.property!=='CHOKO')return false;
 const account=opsGroupPayAccount_(d,x);
 return !!account&&d.registry.choko.some(r=>r.key===account&&r.internal===true);
}
function opsGroupPayInvoices_(d,month){
 // Include the registered Sasaya internal charge, without changing its accounting classification.
 return d.invoices.filter(x=>x.cycle===month&&['CHOKO','HIKARI'].includes(x.property)&&(x.classification==='EXTERNAL'||opsGroupPayInternal_(d,x))&&Number.isSafeInteger(x.gross)&&x.gross>0);
}
function opsGroupPayState_(props,x,cutoff){
 const raw=props.getProperty('OPS_GROUP_PAY_'+x.testKey),events=raw?JSON.parse(raw).events:[];
 if(!Array.isArray(events))throw new Error('Group receipt history is invalid.');
 const last=events[events.length-1],at=cutoff?events.filter(e=>e.at.slice(0,10)<=cutoff).slice(-1)[0]:last;
 // A later revocation also invalidates earlier evidence for an unissued draft.
 return {confirmed:!!(at?.action==='CONFIRM'&&last?.action==='CONFIRM'),confirmedAt:at?.action==='CONFIRM'&&last?.action==='CONFIRM'?at.at:null,events};
}
function opsGroupPaymentRows(month){
 assertOwner_();opsBillingPlan_(month);return opsGroupPaymentRowsCore_(month,opsReviewDataCore_(true,[month]),opsBillingReadProperties_());
}
function opsGroupPaymentRowsCore_(month,d,props){
 if(!d.registry.enabled)throw new Error('Confidential review disabled.');
 const rows=opsGroupPayInvoices_(d,month),hikariRaw=props.getProperty('OPS_BILLING_PROFILE_HIKARI'),hikariRecipient=hikariRaw?JSON.parse(hikariRaw).recipient:null;
 return {month,rows:rows.map(x=>{
  const a=opsGroupPayAccount_(d,x),s=opsGroupPayState_(props,x);
  const available=!!a&&rows.filter(r=>r.property===x.property&&opsGroupPayAccount_(d,r)===a).length===1;
  return {key:x.testKey,property:x.property,account:x.accountName||(x.property==='HIKARI'?hikariRecipient:null)||x.account,gross:x.gross,confirmed:s.confirmed,confirmedAt:s.confirmedAt,available,internal:opsGroupPayInternal_(d,x)};
 })};
}
function opsSetGroupPayment(month,key,entry){
 const actor=assertOwner_();opsBillingPlan_(month);
 if(!/^[a-f0-9]{64}$/.test(key)||!entry||typeof entry.confirm!=='boolean'||typeof entry.expectedConfirmed!=='boolean')throw new Error('Invalid receipt confirmation.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const d=opsReviewDataCore_(true,[month]),props=PropertiesService.getScriptProperties();
  if(!d.registry.enabled)throw new Error('Confidential review disabled.');
  const rows=opsGroupPayInvoices_(d,month),hits=rows.filter(x=>x.testKey===key);
  if(hits.length!==1)throw new Error('Issued group invoice not found.');
  const x=hits[0],account=opsGroupPayAccount_(d,x),s=opsGroupPayState_(props,x);
  if(!account||rows.filter(r=>r.property===x.property&&opsGroupPayAccount_(d,r)===account).length!==1)throw new Error('Invoice account requires review.');
  if(s.confirmed!==entry.expectedConfirmed)throw new Error('Receipt status changed. Refresh and review.');
  if(s.confirmed!==entry.confirm){
   if(s.events.length>=30)throw new Error('Receipt history limit reached; contact administrator.');
   s.events.push({action:entry.confirm?'CONFIRM':'UNDO',at:Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd HH:mm:ss'),actor,source:'CEO confirmation'});
   props.setProperty('OPS_GROUP_PAY_'+key,JSON.stringify({invoiceKey:key,property:x.property,account,cycle:month,gross:x.gross,events:s.events}));
  }
  return opsGroupPaymentRowsCore_(month,d,opsBillingReadProperties_());
 }finally{lock.releaseLock();}
}
// Confirm only the exact outstanding issued invoices reviewed by the operator.
function opsConfirmAllGroupPayments(month,expected){
 const actor=assertOwner_();opsBillingPlan_(month);
 if(!Array.isArray(expected)||!expected.length||expected.length>100||expected.some(e=>!e||!/^[a-f0-9]{64}$/.test(e.key)||!Number.isSafeInteger(e.gross)||e.gross<=0)||new Set(expected.map(e=>e.key)).size!==expected.length)throw new Error('Invalid batch confirmation.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const d=opsReviewDataCore_(true,[month]),props=PropertiesService.getScriptProperties();
  if(!d.registry.enabled)throw new Error('Confidential review disabled.');
  const rows=opsGroupPayInvoices_(d,month),pending=rows.map(x=>({x,account:opsGroupPayAccount_(d,x),s:opsGroupPayState_(props,x)})).filter(r=>!r.s.confirmed);
  if(pending.length!==expected.length||pending.some(r=>!expected.some(e=>e.key===r.x.testKey&&e.gross===r.x.gross)))throw new Error('Outstanding invoices changed. Refresh and review again.');
  const at=Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd HH:mm:ss'),writes={};
  for(const {x,account,s} of pending){
   if(!account||rows.filter(r=>r.property===x.property&&opsGroupPayAccount_(d,r)===account).length!==1||rows.filter(r=>r.testKey===x.testKey).length!==1)throw new Error('Invoice account requires review.');
   if(s.events.length>=30)throw new Error('Receipt history limit reached; contact administrator.');
   s.events.push({action:'CONFIRM',at,actor,source:'CEO confirmation',batch:true});
   writes['OPS_GROUP_PAY_'+x.testKey]=JSON.stringify({invoiceKey:x.testKey,property:x.property,account,cycle:month,gross:x.gross,events:s.events});
  }
  props.setProperties(writes,false);
  return opsGroupPaymentRowsCore_(month,d,opsBillingReadProperties_());
 }finally{lock.releaseLock();}
}
function opsPaymentNotice_(cutoff){
 const [y,m,d]=cutoff.split('-').map(Number);
 return '前回ご請求分につきまして、'+y+'年'+m+'月'+d+'日時点でご入金の確認ができておりません。既にお支払い済みの場合は、行き違いにつきご容赦ください。';
}
// Explain the verified prior balance; do not promise a separate cash refund.
function opsPaymentAdjustmentNotice_(payment){
 if(!payment?.eligible||!(payment.applied||payment.proposed)||!Number.isSafeInteger(payment.billed)||!Number.isSafeInteger(payment.received)||!Number.isSafeInteger(payment.difference)||!payment.difference||payment.billed-payment.received!==payment.difference)return '';
 const yen=n=>n.toLocaleString('ja-JP')+'円';
 return '前回ご請求額'+yen(payment.billed)+'に対し、'+yen(payment.received)+'のご入金を確認いたしました。'+(payment.difference>0?'不足額':'過入金額')+yen(Math.abs(payment.difference))+'を今回のご請求額に反映しております。';
}
function opsBillingReadProperties_(){const values=PropertiesService.getScriptProperties().getProperties();return {getProperty:k=>Object.prototype.hasOwnProperty.call(values,k)?values[k]:null,getKeys:()=>Object.keys(values)};}
function opsBillingReviewSnapshot_(month){opsBillingPlan_(month);return opsReviewDataCore_(true,[month,opsShiftMonth_(month+'-01',-1).slice(0,7)]);}
function opsBillingPreparation(month){assertOwner_();return opsBillingPreparationCore_(month,opsBillingReviewSnapshot_(month),opsBillingReadProperties_());}
function opsBillingPreparationCore_(month,d,props){
 const plan=opsBillingPlan_(month);if(!d.registry.enabled)throw new Error('Confidential review disabled.');
 const db=SpreadsheetApp.openById(props.getProperty('REVIEW_DB_ID'));
 // For unissued Bamboo drafts the cutoff is the actual processing day in Japan, not the printed issue date.
 const today=Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd'),cutoff={BAMBOO:today};
 const saved=intakePaySaved_(db).filter(s=>/^\d{4}-\d{2}-\d{2}/.test(s.approved||'')&&s.approved.slice(0,10)<=cutoff.BAMBOO).flatMap(s=>(s.receipts||[]).filter(r=>r.date&&r.date<=cutoff.BAMBOO)),annotations=opsBillingAnnotations_(d,month,props);
 const previous=opsShiftMonth_(month+'-01',-1).slice(0,7),rentPeriod=month;
 const prior=d.invoices.filter(x=>x.property==='BAMBOO'&&x.cycle===previous&&x.classification==='EXTERNAL'&&Number.isSafeInteger(x.gross));
 const payments=prior.map(x=>{
  const matching=saved.filter(r=>r.invoiceKey===x.testKey),received=matching.reduce((s,r)=>s+r.amount,0),difference=x.gross-received;
  const room=d.registry.rooms.find(r=>r.room===x.account&&r.count>0),annotation=annotations.BAMBOO.find(r=>r.account===x.account),approval=annotation?.approved,deferral=annotation?.deferred;
  // A room number alone does not establish who owes an earlier invoice.
  const sameResident=!!(room&&room.moveIn&&x.date&&room.moveIn<=x.date&&x.date<=cutoff.BAMBOO&&prior.filter(r=>r.account===x.account).length===1);
  const eligible=!!(sameResident&&matching.length&&Number.isSafeInteger(received)&&received>=0&&difference!==0);
  const decisionMatches=decision=>!!(eligible&&decision&&decision.invoiceKey===x.testKey&&decision.billed===x.gross&&decision.received===received&&decision.difference===difference);
  const applied=decisionMatches(approval),deferred=decisionMatches(deferral);
  // A verified discrepancy may populate the draft, but is not approved or issued.
  const proposed=eligible&&!applied&&!deferred&&!annotation?.identityChanged;
  return {room:x.account,cycle:x.cycle,rentPeriod,invoiceKey:x.testKey,billed:x.gross,received,receiptCount:matching.length,difference,notice:!!(sameResident&&x.gross>0&&matching.length===0),eligible,applied,deferred,proposed,stale:(!!approval&&!applied)||(!!deferral&&!deferred)||!!annotation?.identityChanged};
 });
 for(const p of Object.keys(annotations))for(const a of annotations[p]){
  // An old decision is retained but never silently re-applied after a receipt or resident changes.
  const payment=p==='BAMBOO'?payments.find(x=>x.room===a.account):null;
  a.adjustment=payment?.applied?payment.difference:0;
  a.proposedAdjustment=payment?.proposed?payment.difference:0;
  a.adjustmentPeriod=payment&&(payment.applied||payment.proposed)?payment.rentPeriod:null;
  a.stale=!!a.identityChanged||!!payment?.stale||!!(a.approved||a.deferred)&&!payment;
  a.requiresReview=!!(a.stale||payment?.proposed||payment?.deferred||payment?.eligible&&!payment.applied);
  a.deferred=!!payment?.deferred;
  a.paymentNotice=p==='BAMBOO'&&payment?.notice?opsPaymentNotice_(cutoff.BAMBOO):'';
  a.paymentAdjustmentNotice=p==='BAMBOO'?opsPaymentAdjustmentNotice_(payment):'';
  delete a.approved;delete a.identity;delete a.identityChanged;
 }
 const sharedSeal=opsBillingSharedSeal_(props),profiles=Object.fromEntries(Object.keys(plan).map(p=>{const v=opsBillingProfile_(p,props,sharedSeal);if(v&&sharedSeal)delete v.seal;return [p,v];}));
 return {month,previous,cutoff,payments,annotations,profiles,sharedSeal,loadedAt:Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd HH:mm:ss')};
}
// One fresh server snapshot for draft amounts, profiles, and payment evidence.
function opsBillingWorkspace(month){
 assertOwner_();opsBillingPlan_(month);const start=Date.now(),d=opsBillingReviewSnapshot_(month),props=opsBillingReadProperties_();
 const draft=opsBillingDraftAdapt_(month,opsDraftPreviewCore_(month,d),d,props),prep=opsBillingPreparationCore_(month,d,props);
 console.log('Billing workspace: '+(Date.now()-start)+' ms');
 return {month,draft,prep,issuedProperties:[...new Set(d.invoices.filter(x=>x.cycle===month).map(x=>x.property))]};
}
function opsSaveBillingAnnotation(month,property,account,entry){
 assertOwner_();opsBillingPlan_(month);
 if(!['BAMBOO','CHOKO','HIKARI'].includes(property)||!entry||typeof entry.remark!=='string'||entry.remark.length>300||entry.remark.split(/\r?\n/).length>5||/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(entry.remark))throw new Error('Remarks must be at most 300 characters and five lines.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const d=opsBillingReviewSnapshot_(month),props=PropertiesService.getScriptProperties();
  if(!d.registry.enabled||d.invoices.some(x=>x.property===property&&x.cycle===month))throw new Error('Issued or unavailable invoice cannot be edited.');
  const a=opsBillingAnnotations_(d,month,props)[property].find(r=>r.account===String(account));
  if(!a)throw new Error('Invoice account not found.');
  let approved=null,deferred=null;
  if(entry.apply===true||entry.defer===true){
   if(property!=='BAMBOO'||entry.apply===true&&entry.confirmed!==true||entry.apply===true&&entry.defer===true)throw new Error('Confirm previous invoice and same resident before carry-forward.');
   const pay=opsBillingPreparationCore_(month,d,opsBillingReadProperties_()).payments.find(x=>x.room===String(account)&&x.eligible&&x.invoiceKey===entry.invoiceKey&&x.billed===entry.billed&&x.received===entry.received&&x.difference===entry.difference);
   if(!pay)throw new Error('Receipt or liability changed. Refresh and review the difference again.');
   const decision={invoiceKey:pay.invoiceKey,billed:pay.billed,received:pay.received,difference:pay.difference,confirmedAt:new Date().toISOString()};if(entry.apply===true)approved=decision;else deferred=decision;
  }
  props.setProperty(opsBillingAnnotationKey_(month,property,account),JSON.stringify({identity:a.identity,remark:entry.remark.trim(),approved,deferred}));
  return opsBillingPreparationCore_(month,d,opsBillingReadProperties_());
 }finally{lock.releaseLock();}
}
