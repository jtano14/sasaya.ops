/**
 * SASAYA isolated pilot bootstrap. Run from the Apps Script editor only.
 * Replace the placeholder locally with the dedicated account's email.
 * No email, triggers, external calls, live invoices, or public endpoints.
 */
const OWNER = 'REPLACE_WITH_SASAYA_GOOGLE_EMAIL';
const SCHEMA = {
  Settings: ['key','value','description'],
  Properties: ['property_id','name_ja','name_en','address','status'],
  Units: ['unit_id','property_id','unit_label','area_m2','capacity','status'],
  Parties: ['party_id','party_type','name_ja','name_kana','name_en','contact','phone','billing_address','status'],
  Contracts: ['contract_id','unit_id','billing_party_id','document_id','start_date','end_date','renewal_notice_date','rule_version','monthly_rent_yen','management_per_resident_yen','admission_fee_yen','advance_rent_yen','status','approved_by','approved_at'],
  Occupancy: ['occupancy_id','unit_id','resident_party_id','contract_id','start_date','end_date','status','source_event_id'],
  BillingRules: ['rule_id','property_id','rule_version','effective_from','effective_to','rule_key','value','unit','approval_status','approved_by','approved_at','notes'],
  UtilityBills: ['bill_id','property_id','utility_type','supplier','supplier_account','supplier_invoice_no','supplier_issue_date','billing_month','period_start','period_end','usage','usage_unit','amount_yen','tax_yen','source_document_id','duplicate_key','status','approved_by','approved_at'],
  UtilityCycle: ['cycle_id','property_id','utility_type','billing_month','expected_status','decision','bill_id','carry_forward','reviewed_by','reviewed_at','notes'],
  MoveInCharges: ['charge_id','contract_id','charge_type','amount_yen','invoice_id','payment_id','status','approved_by','approved_at'],
  UtilityAllocations: ['allocation_id','bill_id','unit_id','occupancy_id','billing_party_id','period_start','period_end','days','basis','rule_version','allocated_yen','company_share_yen','status','invoice_item_id'],
  TenantEvents: ['event_id','unit_id','occupancy_id','event_type','reported_date','approved_date','received_date','correction_reason','source_document_id','status','approved_by','approved_at'],
  Settlements: ['settlement_id','event_id','contract_id','party_id','status','rent_refund_yen','management_refund_yen','utility_due_yen','other_yen','net_yen','waiting_for_bill','invoice_id','approved_at','approved_by'],
  Invoices: ['invoice_id','property_id','billing_party_id','invoice_type','billing_month','issue_date','due_date','status','total_yen','tax_yen','document_id','revision_of','approved_by','approved_at'],
  InvoiceItems: ['invoice_item_id','invoice_id','charge_type','description_ja','period_start','period_end','amount_yen','tax_category','tax_yen','source_id','rule_version','duplicate_key'],
  Payments: ['payment_id','party_id','received_date','amount_yen','bank_reference','source_document_id','status','approved_by','approved_at'],
  PaymentMatches: ['match_id','payment_id','invoice_id','amount_yen','status','approved_at'],
  Documents: ['document_id','property_id','document_type','drive_file_id','original_name','received_at','sha256','status','source'],
  AuditLog: ['audit_id','timestamp','actor','operation','table','record_id','before_json','after_json','reason'],
  ClosingRuns: ['run_id','property_id','billing_month','status','created_at','approved_at','approved_by','notes']
};
function assertOwner_(){
  const email=String(Session.getEffectiveUser().getEmail()||'').toLowerCase();
  const active=String(Session.getActiveUser().getEmail()||'').toLowerCase();
  if(OWNER==='REPLACE_WITH_SASAYA_GOOGLE_EMAIL'||!email||email!==OWNER.toLowerCase()||active!==email){
    throw new Error('Set OWNER to the dedicated Sasaya Google account and run only while signed in as that account.');
  }
  return email;
}
function initializeSasaya(){
  const actor=assertOwner_();
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const p=PropertiesService.getScriptProperties();
    const rootId=p.getProperty('ROOT_ID');
    const root=rootId?DriveApp.getFolderById(rootId):DriveApp.createFolder('SASAYA Operations Center - PILOT');
    if(!rootId)p.setProperty('ROOT_ID',root.getId());
    const folders=['00 System Management','01 Management Database','02 BAMBOO','03 CHOKO','04 HIKARI','05 Management Reports','06 Accounting','07 Backups','08 Incoming Documents'];
    const folderMap={};
    folders.forEach(name=>folderMap[name]=ensureFolder_(root,name));
    ['BAMBOO','CHOKO','HIKARI','Unclassified'].forEach(n=>ensureFolder_(folderMap['08 Incoming Documents'],n));
    ['02 BAMBOO','03 CHOKO','04 HIKARI'].forEach(name=>['Contracts','Utility Bills','Tenant Movement Reports','Invoices','Settlements'].forEach(n=>ensureFolder_(folderMap[name],n)));
    const dbId=p.getProperty('DB_ID');
    const db=dbId?SpreadsheetApp.openById(dbId):SpreadsheetApp.create('SASAYA_Master_Database_PILOT');
    if(!dbId)p.setProperty('DB_ID',db.getId());
    db.setSpreadsheetTimeZone('Asia/Tokyo');
    db.setSpreadsheetLocale('ja_JP');
    DriveApp.getFileById(db.getId()).moveTo(folderMap['01 Management Database']);
    Object.entries(SCHEMA).forEach(([name,columns])=>{
      let sh=db.getSheetByName(name);
      if(!sh)sh=db.insertSheet(name);
      if(sh.getMaxColumns()<columns.length)sh.insertColumnsAfter(sh.getMaxColumns(),columns.length-sh.getMaxColumns());
      if(sh.getLastRow()===0){
        sh.getRange(1,1,1,columns.length).setValues([columns]).setFontWeight('bold').setBackground('#245647').setFontColor('#ffffff').setWrap(true);
        sh.setFrozenRows(1);
        sh.setColumnWidths(1,columns.length,150);
        columns.forEach((c,i)=>{
          if(/(_date|_month|_id|_key|_version)$/.test(c))sh.getRange(2,i+1,sh.getMaxRows()-1,1).setNumberFormat('@');
          if(/_yen$/.test(c))sh.getRange(2,i+1,sh.getMaxRows()-1,1).setNumberFormat('#,##0');
        });
      } else {
        const actual=sh.getRange(1,1,1,columns.length).getDisplayValues()[0];
        if(JSON.stringify(actual)!==JSON.stringify(columns))throw new Error('Existing schema mismatch: '+name+'. No rows overwritten.');
      }
    });
    seedIfEmpty_(db,'Settings',[
      ['schema_version','0.2','Pilot schema; not a live financial system'],
      ['environment','PILOT','No live data until access and calculation tests pass'],
      ['currency','JPY','Integer yen'],
      ['timezone','Asia/Tokyo','Japan local time'],
      ['output_language','ja','Japanese only'],
      ['issue_enabled','false','Do not issue live invoices'],
      ['email_enabled','false','No automatic emails']
    ]);
    seedIfEmpty_(db,'Properties',[
      ['BAM','バンブーカーサ','Bamboo','','PILOT'],
      ['CHO','長光ビル','Choko','','PILOT'],
      ['HIK','HIKARI','Hikari','','PILOT']
    ]);
    seedIfEmpty_(db,'Units',[
      ...Array.from({length:15},(_,i)=>['BAM-'+(202+i),'BAM',String(202+i),'','','PILOT']),
      ...Array.from({length:6},(_,i)=>['CHO-'+(i+1),'CHO','DEMO-'+(i+1),'','','PILOT']),
      ['HIK-1','HIK','DEMO','','','PILOT']
    ]);
    const a=db.getSheetByName('AuditLog');
    a.appendRow([Utilities.getUuid(),new Date(),actor,'INITIALIZE','Settings','schema_version','','0.2','Pilot initialization or verification']);
    SpreadsheetApp.flush();
    console.log('Database: '+db.getUrl());
    console.log('Drive: '+root.getUrl());
    console.log('Setup complete. No tenant records, live fees, triggers or email enabled.');
    return {tables:Object.keys(SCHEMA).length};
  }finally{lock.releaseLock()}
}
function ensureFolder_(parent,name){
  const matches=parent.getFoldersByName(name);
  if(matches.hasNext()){const f=matches.next();if(matches.hasNext())throw new Error('Duplicate folder: '+name);return f}
  return parent.createFolder(name);
}
function seedIfEmpty_(db,name,rows){
  const sh=db.getSheetByName(name);
  if(sh.getLastRow()===1)sh.getRange(2,1,rows.length,rows[0].length).setValues(rows);
}
function verifySasayaSetup(){
  assertOwner_();
  const id=PropertiesService.getScriptProperties().getProperty('DB_ID');
  if(!id)throw new Error('Run initializeSasaya first.');
  const db=SpreadsheetApp.openById(id);
  const missing=Object.keys(SCHEMA).filter(n=>!db.getSheetByName(n));
  if(missing.length)throw new Error('Missing tables: '+missing.join(', '));
  console.log('Verified '+Object.keys(SCHEMA).length+' tables. '+db.getUrl());
}

/** Stage 03: owner-only pilot, no real records accepted. */
const PILOT_ID = 'PILOT-STAGE03-TEST';
function doGet(){
  assertOwner_();
  return HtmlService.createHtmlOutputFromFile('Portal').setTitle('SASAYA | Private Pilot');
}
function pilotDatabase_(){
  assertOwner_();
  const id=PropertiesService.getScriptProperties().getProperty('DB_ID');
  if(!id)throw new Error('Existing database not found. Do not create a second database.');
  const db=SpreadsheetApp.openById(id);
  for(const [name,columns] of Object.entries(SCHEMA)){
    const sh=db.getSheetByName(name);
    if(!sh||JSON.stringify(sh.getRange(1,1,1,columns.length).getDisplayValues()[0])!==JSON.stringify(columns))throw new Error('Schema check failed: '+name);
  }
  const settings=Object.fromEntries(db.getSheetByName('Settings').getDataRange().getDisplayValues().slice(1).map(r=>[r[0], r[1]]));
  if(settings.environment!=='PILOT'||String(settings.issue_enabled).trim().toLowerCase()!=='false'||String(settings.email_enabled).trim().toLowerCase()!=='false')throw new Error('Pilot safety settings not confirmed.');
  return db;
}
function pilotRow_(variant){
  if(!['A','B'].includes(variant))throw new Error('Invalid test variant.');
  return [PILOT_ID,'PILOT_TEST','架空テスト '+variant,'','Synthetic test '+variant,'','','','PILOT_TEST'];
}
function pilotFind_(db){
  const sh=db.getSheetByName('Parties');
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,SCHEMA.Parties.length).getDisplayValues():[];
  const hits=rows.map((r,i)=>({r,index:i+2})).filter(x=>x.r[0]===PILOT_ID);
  if(hits.length>1)throw new Error('Duplicate test record; no changes made.');
  if(!hits.length)return {sh,index:null,variant:'NONE'};
  const hit=hits[0], variant=['A','B'].find(v=>JSON.stringify(hit.r)===JSON.stringify(pilotRow_(v)));
  if(!variant)throw new Error('Test record conflict; no changes made.');
  return {sh,index:hit.index,variant};
}
function pilotStatus(){
  assertOwner_();
  const db=pilotDatabase_(), hit=pilotFind_(db);
  return {connected:true,tables:Object.keys(SCHEMA).length,variant:hit.variant};
}
function pilotSave(variant,expected){
  const actor=assertOwner_();
  const row=pilotRow_(variant);
  if(!['NONE','A','B'].includes(expected))throw new Error('Invalid revision.');
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    const db=pilotDatabase_(), hit=pilotFind_(db);
    if(hit.variant!==expected)throw new Error('Record changed; reload before saving.');
    if(hit.variant===variant)return {connected:true,tables:Object.keys(SCHEMA).length,variant};
    const audit=db.getSheetByName('AuditLog');
    const before=hit.variant==='NONE'?'':JSON.stringify(pilotRow_(hit.variant));
    // Audit intent before writing; completion record follows successful readback.
    audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT_WRITE_INTENT','Parties',PILOT_ID,before,JSON.stringify(row),'Stage 03 synthetic test']);
    if(hit.index===null)hit.sh.appendRow(row);else hit.sh.getRange(hit.index,1,1,row.length).setValues([row]);
    SpreadsheetApp.flush();
    if(pilotFind_(db).variant!==variant)throw new Error('Readback mismatch.');
    audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT_WRITE_VERIFIED','Parties',PILOT_ID,before,JSON.stringify(row),'Stage 03 synthetic test']);
    SpreadsheetApp.flush();
    return {connected:true,tables:Object.keys(SCHEMA).length,variant};
  }finally{lock.releaseLock()}
}
function verifyPrivatePilot(){
  const status=pilotStatus();
  console.log('PILOT READY: '+status.tables+' tables; synthetic test state '+status.variant);
}

/** Stage 04A: fixed synthetic master-data fixtures; no user-supplied personal data. */
function stage04Rows_(){
 const rows={Parties:[],Contracts:[],Occupancy:[],MoveInCharges:[]};
 for(const [unit,n] of [['BAM-202',1],['BAM-203',2]]){
  const prefix='PILOT04-'+unit, contract=prefix+'-C', start='2026-12-01', end='2027-11-30';
  for(let i=1;i<=n;i++){
   const party=prefix+'-P'+i;
   rows.Parties.push([party,'PILOT_RESIDENT','架空入居者 '+unit+'-'+i,'','Synthetic resident '+unit+'-'+i,'','','','PILOT_TEST']);
   rows.Occupancy.push([prefix+'-O'+i,unit,party,contract,start,'','PILOT_TEST','']);
  }
  rows.Contracts.push([contract,unit,prefix+'-P1','',start,end,'2027-10-31','PILOT04',42500,23100,200000,42500,'PILOT_TEST','','']);
  for(const [type,amount] of [['REGISTRATION',200000],['ADVANCE_RENT',42500],['ADVANCE_MANAGEMENT',23100*n]]){
   rows.MoveInCharges.push([prefix+'-'+type,contract,type,amount,'','','PILOT_UNCONFIRMED','','']);
  }
 }
 return rows;
}
function stage04Normalize_(table,row){
 return row.map((v,i)=>{
  if(v instanceof Date && /_date$/.test(SCHEMA[table][i]))
   return Utilities.formatDate(v,'Asia/Tokyo','yyyy-MM-dd');
  return String(v);
 });
}
function stage04Matches_(table,actual,expected){
 return JSON.stringify(stage04Normalize_(table,actual))===JSON.stringify(stage04Normalize_(table,expected));
}
function stage04Inspect_(db){
 const expected=stage04Rows_(), found={}, missing=[];
 for(const [table, fixtures] of Object.entries(expected)){
  const sh=db.getSheetByName(table), width=SCHEMA[table].length;
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,width).getValues():[];
  found[table]=[];
  for(const fixture of fixtures){
   const hits=rows.filter(r=>r[0]===fixture[0]);
   if(hits.length>1||hits.length===1&&!stage04Allowed_(table,hits[0],fixture))throw new Error('Stage 04 fixture conflict: '+table);
   if(hits.length)found[table].push(stage04Normalize_(table,hits[0]).map((v,i)=>typeof fixture[i]==='number'?Number(v):v));else missing.push({table,row:fixture});
  }
 }
 const units=db.getSheetByName('Units').getDataRange().getDisplayValues().slice(1);
 for(const unit of ['BAM-202','BAM-203'])if(units.filter(r=>r[0]===unit&&r[1]==='BAM').length!==1)throw new Error('Pilot unit missing or duplicated.');
 for(const table of ['Contracts','Occupancy']){
  const sh=db.getSheetByName(table), rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,SCHEMA[table].length).getValues():[];
  if(rows.some(r=>['BAM-202','BAM-203'].includes(r[1])&&!expected[table].some(f=>f[0]===r[0])))throw new Error('Existing unit records conflict; no changes made.');
 }
 return {found,missing};
}
function stage04Status(){
 const db=pilotDatabase_(), x=stage04Inspect_(db);
 return {missing:x.missing.length,records:x.found};
}
function stage04Seed(){
 const actor=assertOwner_(), lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
  const db=pilotDatabase_(), x=stage04Inspect_(db), audit=db.getSheetByName('AuditLog');
  for(const item of x.missing){
   const {table,row}=item, sh=db.getSheetByName(table);
   audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT04_WRITE_INTENT',table,row[0],'',JSON.stringify(row),'Fixed synthetic master-data fixture']);
   const target=sh.getLastRow()+1;
   SCHEMA[table].forEach((column,i)=>{if(/(_date|_id|_key|_version)$/.test(column))sh.getRange(target,i+1).setNumberFormat('@');});
   sh.getRange(target,1,1,row.length).setValues([row]);SpreadsheetApp.flush();
   const matched=sh.getRange(target,1,1,row.length).getValues()[0];
   if(!stage04Matches_(table,matched,row))throw new Error('Stage 04 readback failed.');
   audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT04_WRITE_VERIFIED',table,row[0],'',JSON.stringify(row),'Fixed synthetic master-data fixture']);
  }
  SpreadsheetApp.flush();
  return stage04Status();
 }finally{lock.releaseLock()}
}

function verifyStage04(){
 const result=stage04Status();
 console.log('STAGE 04A: missing '+result.missing+'; verified '+(14-result.missing)+' of 14 synthetic records.');
}

/** Stage 04B: bounded synthetic edits only; no real names, addresses or phone numbers. */
function stage04Options_(table,base){
 const variants=[base.slice()];
 if(table==='Parties'){
  const alt=base.slice();alt[2]=base[2]+'（修正）';alt[4]=base[4]+' (edited)';alt[5]='SYNTHETIC CONTACT';alt[6]='TEST-PHONE';variants.push(alt);
 }
 if(table==='Contracts'){
  const alt=base.slice();alt[5]='2027-12-31';alt[6]='2027-12-01';variants.push(alt);
 }
 if(table==='MoveInCharges'){
  const alt=base.slice();alt[6]='PILOT_CONFIRMED';variants.push(alt);
 }
 return variants;
}
function stage04Allowed_(table,actual,base){
 return stage04Options_(table,base).some(row=>stage04Matches_(table,actual,row));
}
function stage04Edit(table,id,variant,expected){
 const actor=assertOwner_();
 if(!['Parties','Contracts','MoveInCharges'].includes(table)||![0,1].includes(variant)||![0,1].includes(expected))throw new Error('Invalid synthetic edit.');
 const base=stage04Rows_()[table].find(r=>r[0]===id);
 if(!base)throw new Error('Invalid synthetic record.');
 const lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
  const db=pilotDatabase_(), state=stage04Inspect_(db);
  if(state.missing.length)throw new Error('Complete Stage 04A first.');
  const sh=db.getSheetByName(table), rows=sh.getRange(2,1,sh.getLastRow()-1,base.length).getValues();
  const index=rows.findIndex(r=>r[0]===id), options=stage04Options_(table,base);
  if(index<0||!stage04Matches_(table,rows[index],options[expected]))throw new Error('Record changed; reload.');
  if(variant===expected)return stage04Status();
  const before=options[expected], after=options[variant], audit=db.getSheetByName('AuditLog');
  audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT04B_EDIT_INTENT',table,id,JSON.stringify(before),JSON.stringify(after),'Synthetic edit test']);
  SCHEMA[table].forEach((column,i)=>{if(/(_date|_id|_key|_version)$/.test(column)||column==='phone')sh.getRange(index+2,i+1).setNumberFormat('@');});
  sh.getRange(index+2,1,1,base.length).setValues([after]);SpreadsheetApp.flush();
  if(!stage04Matches_(table,sh.getRange(index+2,1,1,base.length).getValues()[0],after))throw new Error('Edit readback failed.');
  audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT04B_EDIT_VERIFIED',table,id,JSON.stringify(before),JSON.stringify(after),'Synthetic edit test']);
  SpreadsheetApp.flush();return stage04Status();
 }finally{lock.releaseLock()}
}

/** Stage 04C: fixed fictional history, separate from operational tenant records. */
function stage04HistoryRows_(){
 const out={Parties:[],Contracts:[],Occupancy:[],TenantEvents:[],Settlements:[]};
 for(const [suffix,start,end,settlement] of [['A','2025-01-01','2025-12-31','PILOT_CLOSED'],['B','2026-01-01','2026-11-30','PILOT_WAITING_UTILITIES']]){
  const id='PILOT04C-BAM-214-'+suffix, unit='BAM-214', person=id+'-P', contract=id+'-C', occ=id+'-O', event=id+'-E';
  out.Parties.push([person,'PILOT_RESIDENT','架空退去者 '+suffix,'','Synthetic former resident '+suffix,'','','','PILOT_TEST']);
  out.Contracts.push([contract,unit,person,'',start,end,'','PILOT04C',42500,23100,200000,42500,'PILOT_TERMINATED','','']);
  out.Occupancy.push([occ,unit,person,contract,start,end,'PILOT_DEPARTED',event]);
  out.TenantEvents.push([event,unit,occ,'DEPARTURE',end,end,end,'','','PILOT_TEST','','']);
  out.Settlements.push([id+'-S',event,contract,person,settlement,'','','','','',settlement==='PILOT_WAITING_UTILITIES'?'YES':'NO','','','']);
 }
 return out;
}
function stage04HistoryInspect_(db){
 const fixtures=stage04HistoryRows_(), found={},missing=[];
 for(const [table,rows] of Object.entries(fixtures)){
  const sh=db.getSheetByName(table), actual=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,SCHEMA[table].length).getValues():[];
  found[table]=[];
  for(const row of rows){
   const hits=actual.filter(r=>r[0]===row[0]);
   if(hits.length>1||hits.length===1&&!stage04Matches_(table,hits[0],row))throw new Error('History fixture conflict: '+table);
   if(hits.length)found[table].push(row.slice());else missing.push({table,row});
  }
  if(['Contracts','Occupancy','TenantEvents'].includes(table)&&actual.some(r=>r[1]==='BAM-214'&&!rows.some(f=>f[0]===r[0])))throw new Error('Existing room history conflict.');
 }
 const units=db.getSheetByName('Units').getDataRange().getDisplayValues().slice(1);
 if(units.filter(r=>r[0]==='BAM-214'&&r[1]==='BAM').length!==1)throw new Error('History room missing or duplicated.');
 return {found,missing};
}
function stage04HistoryStatus(){
 const db=pilotDatabase_(), existing=stage04Inspect_(db), hist=stage04HistoryInspect_(db);
 if(existing.missing.length)throw new Error('Complete Stage 04A first.');
 const current=existing.found.Occupancy.map(o=>({room:o[1],nameJa:existing.found.Parties.find(p=>p[0]===o[2])[2],nameEn:existing.found.Parties.find(p=>p[0]===o[2])[4],start:o[4],end:'',status:'CURRENT'}));
 const departed=hist.found.Occupancy.map(o=>{const p=hist.found.Parties.find(p=>p[0]===o[2]), settlement=hist.found.Settlements.find(s=>s[2]===o[3]);return {room:o[1],nameJa:p?.[2]||'',nameEn:p?.[4]||'',start:o[4],end:o[5],status:settlement?.[4]||'INCOMPLETE'}});
 return {missing:hist.missing.length,current,departed,vacant:hist.missing.length?[]:[{room:'BAM-214',nameJa:'',nameEn:'',start:'',end:'',status:'VACANT'}]};
}
function stage04HistorySeed(){
 const actor=assertOwner_(),lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
  const db=pilotDatabase_();if(stage04Inspect_(db).missing.length)throw new Error('Complete Stage 04A first.');
  const x=stage04HistoryInspect_(db),audit=db.getSheetByName('AuditLog');
  for(const {table,row} of x.missing){
   const sh=db.getSheetByName(table),target=sh.getLastRow()+1;
   audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT04C_WRITE_INTENT',table,row[0],'',JSON.stringify(row),'Fixed fictional departure history']);
   SCHEMA[table].forEach((col,i)=>{if(/(_date|_id|_key|_version)$/.test(col))sh.getRange(target,i+1).setNumberFormat('@')});
   sh.getRange(target,1,1,row.length).setValues([row]);SpreadsheetApp.flush();
   if(!stage04Matches_(table,sh.getRange(target,1,1,row.length).getValues()[0],row))throw new Error('History readback failed.');
   audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT04C_WRITE_VERIFIED',table,row[0],'',JSON.stringify(row),'Fixed fictional departure history']);
  }
  SpreadsheetApp.flush();return stage04HistoryStatus();
 }finally{lock.releaseLock()}
}

/** Stage 05: owner-only archive rehearsal. No live uploads, invoice issuance or email. */
const ST05_PROPERTIES = {BAM:'02 BAMBOO',CHO:'03 CHOKO',HIK:'04 HIKARI'};
const ST05_CATEGORIES = {CONTRACT:'Contracts',ELECTRICITY:'Utility Bills',WATER:'Utility Bills',INVOICE:'Invoices',DEPARTURE:'Tenant Movement Reports',SETTLEMENT:'Settlements'};
const ST05_MONTHS = ['2026-09','2026-10','2026-11','2026-12'];
function stage05Fiscal_(month){
 if(typeof month!=='string'||!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))throw new Error('Invalid billing month.');
 const [y,m]=month.split('-').map(Number);return 'FY'+(m>=9?y:y-1);
}
function stage05Path_(p,type,month,room){
 if(!Object.prototype.hasOwnProperty.call(ST05_PROPERTIES,p)||!Object.prototype.hasOwnProperty.call(ST05_CATEGORIES,type))throw new Error('Invalid archive category.');
 const fy=stage05Fiscal_(month), base=[ST05_PROPERTIES[p],ST05_CATEGORIES[type]];
 if(type==='CONTRACT'){
  if(typeof room!=='string'||!/^[A-Z0-9-]{1,30}$/.test(room))throw new Error('Invalid room/account.');
  return base.concat(room);
 }
 if(type==='SETTLEMENT'||type==='DEPARTURE'){
  if(typeof room!=='string'||!/^[A-Z0-9-]{1,30}$/.test(room))throw new Error('Invalid room/account.');
  return base.concat(fy,month,room);
 }
 return base.concat(fy,month,...(type==='ELECTRICITY'||type==='WATER'?[type==='WATER'?'Water':'Electricity']:[]));
}
function stage05Private_(f){
 const actor=assertOwner_(),owner=f.getOwner();
 if(f.isTrashed()||!owner||String(owner.getEmail()).toLowerCase()!==actor||f.getSharingAccess()!==DriveApp.Access.PRIVATE||
   [...f.getEditors(),...f.getViewers()].some(u=>String(u.getEmail()).toLowerCase()!==actor))
   throw new Error('Archive access check failed. Ask management to verify sharing; nothing is shared by this script.');
 return f;
}
function stage05Root_(db){
 const id=PropertiesService.getScriptProperties().getProperty('ROOT_ID');
 if(!id)throw new Error('Existing archive root not found.');
 const root=stage05Private_(DriveApp.getFolderById(id));
 if(root.getName()!=='SASAYA Operations Center - PILOT'||db.getName()!=='SASAYA_Master_Database_PILOT')throw new Error('Wrong pilot environment.');
 const dbFolder=stage05Folder_(root,['01 Management Database'],false);
 if(!dbFolder)throw new Error('Existing database folder not found.');
 stage05Parent_(stage05Private_(DriveApp.getFileById(db.getId())),dbFolder);
 return root;
}
function stage05Parent_(item,folder){
 const it=item.getParents();
 if(!it.hasNext()||it.next().getId()!==folder.getId()||it.hasNext())throw new Error('Unexpected archive file location.');
}
function stage05Folder_(root,path,create){
 let f=root;
 for(const name of path){
  const it=f.getFoldersByName(name);
  if(!it.hasNext()){if(!create)return null;f=stage05Private_(f.createFolder(name));}
  else {f=stage05Private_(it.next());if(it.hasNext())throw new Error('Duplicate folder name. Review archive.');}
 }
 return f;
}
function stage05Fixtures_(){
 return [
  {id:'PILOT05-CONTRACT',p:'BAM',type:'CONTRACT',month:'2026-09',room:'BAM-202'},
  {id:'PILOT05-ELECTRIC',p:'BAM',type:'ELECTRICITY',month:'2026-10',room:''},
  {id:'PILOT05-WATER',p:'CHO',type:'WATER',month:'2026-10',room:''},
  {id:'PILOT05-INVOICE',p:'HIK',type:'INVOICE',month:'2026-11',room:'HIK-1'},
  {id:'PILOT05-DEPARTURE',p:'BAM',type:'DEPARTURE',month:'2026-11',room:'BAM-214'},
  {id:'PILOT05-SETTLEMENT',p:'BAM',type:'SETTLEMENT',month:'2026-12',room:'BAM-214'}
 ].map(x=>({...x,name:x.id+'_'+x.month+'.pdf'}));
}
// ASCII-only PDF with a correct byte-offset cross-reference table. No sensitive information or amounts.
function stage05Pdf_(x){
 const lines=['SASAYA - SYNTHETIC TEST ONLY',x.id+' / '+x.p+' / '+x.type,x.month+' / '+(x.room||'Building'),'NOT A CONTRACT OR INVOICE. DO NOT ISSUE.'];
 const stream='BT /F1 16 Tf 50 780 Td '+lines.map((s,i)=>(i?'0 -30 Td ':'')+'('+s+') Tj').join(' ')+' ET\n';
 const objs=['<< /Type /Catalog /Pages 2 0 R >>','<< /Type /Pages /Kids [3 0 R] /Count 1 >>','<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>','<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>','<< /Length '+stream.length+' >>\nstream\n'+stream+'endstream'];
 let pdf='%PDF-1.4\n',offsets=[0];
 objs.forEach((o,i)=>{offsets.push(pdf.length);pdf+=(i+1)+' 0 obj\n'+o+'\nendobj\n';});
 const xref=pdf.length;
 pdf+='xref\n0 '+offsets.length+'\n0000000000 65535 f \n'+offsets.slice(1).map(n=>String(n).padStart(10,'0')+' 00000 n \n').join('')+'trailer\n<< /Size '+offsets.length+' /Root 1 0 R >>\nstartxref\n'+xref+'\n%%EOF\n';
 return Utilities.newBlob(pdf,'application/pdf',x.name);
}
function stage05Hash_(blob){
 return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,blob.getBytes()).map(b=>((b+256)%256).toString(16).padStart(2,'0')).join('');
}
function stage05TestFolder_(root,x,create){
 return stage05Folder_(root,['00 System Management','Stage05 Synthetic Archive'].concat(stage05Path_(x.p,x.type,x.month,x.room)),create);
}
function stage05FindFile_(folder,x,hash){
 if(!folder)return null;
 const it=folder.getFilesByName(x.name);
 if(!it.hasNext())return null;
 const file=stage05Private_(it.next());
 if(it.hasNext()||file.getMimeType()!=='application/pdf'||file.getSize()>100000||stage05Hash_(file.getBlob())!==hash)throw new Error('Synthetic PDF conflict; no overwrite.');
 stage05Parent_(file,folder);return file;
}
function stage05Inspect_(db,root){
 const sh=db.getSheetByName('Documents'),rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,SCHEMA.Documents.length).getDisplayValues():[];
 const result=[];
 for(const x of stage05Fixtures_()){
  const hash=stage05Hash_(stage05Pdf_(x)),folder=stage05TestFolder_(root,x,false),file=stage05FindFile_(folder,x,hash);
  const hits=rows.filter(r=>r[0]===x.id);
  if(hits.length>1||rows.some(r=>r[0]!==x.id&&(r[6]===hash||(file&&r[3]===file.getId()))))throw new Error('Duplicate document conflict.');
  if(hits.length){
   const r=hits[0];
   if(!file||r[1]!==x.p||r[2]!==x.type||r[3]!==file.getId()||r[4]!==x.name||!r[5]||r[6]!==hash||r[7]!=='PILOT_TEST'||r[8]!=='STAGE05_SYNTHETIC')throw new Error('Document index/file mismatch.');
  }
  result.push({x,hash,file,registered:!!hits.length});
 }
 return result;
}
function stage05Migration_(root,create){
 const base=['08 Incoming Documents','FY2026 Historical Migration'], parent=stage05Folder_(root,base,create),groups=[];
 for(const p of Object.keys(ST05_PROPERTIES)){
  const property=ST05_PROPERTIES[p].slice(3);
  for(const month of ST05_MONTHS){
   const f=parent?stage05Folder_(parent,[property,month],create):null;
   groups.push({property:p,month,ready:!!f,url:f?f.getUrl():''});
  }
 }
 return {url:parent?parent.getUrl():'',groups};
}
function stage05Status(){
 const db=pilotDatabase_(),root=stage05Root_(db),list=stage05Inspect_(db,root);
 const migration=stage05Migration_(root,false);
 return {databaseUrl:db.getUrl(),archiveUrl:root.getUrl(),migration,missing:list.filter(r=>!r.registered).length,
 documents:list.filter(r=>r.registered).map(r=>({id:r.x.id,property:r.x.p,type:r.x.type,month:r.x.month,room:r.x.room,name:r.x.name,url:r.file.getUrl()}))};
}
function stage05SetupMigration(){
 assertOwner_();const lock=LockService.getScriptLock();lock.waitLock(30000);
 try{const db=pilotDatabase_(),root=stage05Root_(db);stage05Migration_(root,true);return stage05Status();}finally{lock.releaseLock();}
}
function stage05Seed(){
 const actor=assertOwner_(),lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
  const db=pilotDatabase_(),root=stage05Root_(db),list=stage05Inspect_(db,root),audit=db.getSheetByName('AuditLog'),sh=db.getSheetByName('Documents');
  for(const item of list){
   if(item.registered)continue;
   const x=item.x,folder=stage05TestFolder_(root,x,true);
   audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT05_DOCUMENT_INTENT','Documents',x.id,'',x.name,'Synthetic archive test only']);
   let file=stage05FindFile_(folder,x,item.hash);
   if(!file){file=stage05Private_(folder.createFile(stage05Pdf_(x)));file=stage05FindFile_(folder,x,item.hash);if(!file)throw new Error('PDF verification failed.');}
   const current=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,SCHEMA.Documents.length).getDisplayValues():[];
   if(current.some(r=>r[0]===x.id||r[3]===file.getId()||r[6]===item.hash))throw new Error('Duplicate index; reload.');
   const row=[x.id,x.p,x.type,file.getId(),x.name,new Date().toISOString(),item.hash,'PILOT_TEST','STAGE05_SYNTHETIC'];
   const target=sh.getLastRow()+1;sh.getRange(target,1,1,row.length).setNumberFormat('@').setValues([row]);SpreadsheetApp.flush();
   if(JSON.stringify(sh.getRange(target,1,1,row.length).getDisplayValues()[0])!==JSON.stringify(row))throw new Error('Document readback failed.');
   audit.appendRow([Utilities.getUuid(),new Date(),actor,'PILOT05_DOCUMENT_VERIFIED','Documents',x.id,'',JSON.stringify(row),'Synthetic archive test only']);
  }
  SpreadsheetApp.flush();return stage05Status();
 }finally{lock.releaseLock();}
}
function verifyStage05(){
 const r=stage05Status();console.log('STAGE 05: '+r.documents.length+' verified synthetic PDFs; '+r.missing+' missing; '+r.migration.groups.filter(g=>g.ready).length+' / 12 migration folders ready.');
}


// Stage 06B: Bamboo utility service-period allocation (deterministic candidate rule).
// Do not use an invoice/receipt month or today's occupants as a proxy for liability.
// All dates are inclusive Japan calendar dates (ISO YYYY-MM-DD); no local-time arithmetic.
// No database writes, issuance or email. Approval and historical coverage are required upstream.
function bamIsoDay_(s){
 if(typeof s!=='string'||!/^\d{4}-\d{2}-\d{2}$/.test(s))throw new Error('Invalid ISO date.');
 const n=Date.parse(s+'T00:00:00Z');
 if(!Number.isFinite(n)||new Date(n).toISOString().slice(0,10)!==s)throw new Error('Invalid calendar date.');
 return n/86400000;
}
function bamAllocatePeriod_(bills,rooms){
 if(!Array.isArray(bills)||bills.length!==2||!Array.isArray(rooms)||rooms.length!==15)throw new Error('Two verified meter bills and all 15 rooms required.');
 const kinds=new Set(), billIds=new Set();let total=0,start,end;
 for(const b of bills){
  if(!b||!['POWER_4L','POWER_5L'].includes(b.kind)||kinds.has(b.kind)||typeof b.billId!=='string'||!b.billId||billIds.has(b.billId)||b.approved!==true||!Number.isSafeInteger(b.grossYen)||b.grossYen<0||b.grossYen>100000000)throw new Error('Missing, duplicate or unapproved meter bill.');
  const a=bamIsoDay_(b.periodStart),z=bamIsoDay_(b.periodEnd);
  if(z<a||z-a+1>366)throw new Error('Invalid utility service period.');
  if(start!==undefined&&(a!==start||z!==end))throw new Error('Meter periods do not match; review before consolidation.');
  start=a;end=z;kinds.add(b.kind);billIds.add(b.billId);total+=b.grossYen;
 }
 const days=end-start+1,full=Math.ceil(total*3/75),daily=Math.ceil(total*3/(75*days)),allocations=[],unitSummaries=[];
 const unitIds=new Set();
 for(const room of rooms){
  if(!room||typeof room.unitId!=='string'||!/^BAM-(20[2-9]|21[0-6])$/.test(room.unitId)||unitIds.has(room.unitId)||room.historyVerified!==true||!Array.isArray(room.occupancies))throw new Error('Incomplete or duplicate occupancy history.');
  unitIds.add(room.unitId);
  // A room-day has one liable billing contract. Two co-residents on that contract share
  // the same charge. Different liable contracts on one day are an exception, never double-billed.
  const slots=new Map();
  for(const o of room.occupancies){
   if(!o||typeof o.contractId!=='string'||!o.contractId||typeof o.billingPartyId!=='string'||!o.billingPartyId)throw new Error('Occupancy has no liable contract or billing party.');
   const a=bamIsoDay_(o.startDate),z=o.endDate===null||o.endDate===''?Infinity:bamIsoDay_(o.endDate);
   if(z<a)throw new Error('Departure before move-in.');
   for(let d=Math.max(a,start);d<=Math.min(z,end);d++){
    const prev=slots.get(d);
    if(prev&&(prev.contractId!==o.contractId||prev.billingPartyId!==o.billingPartyId))throw new Error('Conflicting liability on same room-day; review turnover.');
    slots.set(d,{contractId:o.contractId,billingPartyId:o.billingPartyId});
   }
  }
  const groups=new Map();for(const [d,o] of slots){const key=JSON.stringify([o.contractId,o.billingPartyId]);if(!groups.has(key))groups.set(key,{...o,days:0});groups.get(key).days++;}
  let charged=0;
  for(const g of groups.values()){
   const amountYen=g.days===days?full:daily*g.days;
   charged+=amountYen;allocations.push({unitId:room.unitId,contractId:g.contractId,billingPartyId:g.billingPartyId,days:g.days,amountYen});
  }
  unitSummaries.push({unitId:room.unitId,occupiedDays:slots.size,vacantDays:days-slots.size,chargedYen:charged});
 }
 const tenantRecoveryYen=allocations.reduce((s,x)=>s+x.amountYen,0);
 const companyBalanceYen=total-tenantRecoveryYen;
 if(companyBalanceYen<0)throw new Error('Rounding exceeds supplier total; review.');
 return {periodStart:bills[0].periodStart,periodEnd:bills[0].periodEnd,days,totalYen:total,fullRoomYen:full,dailyRoomYen:daily,tenantRecoveryYen,companyBalanceYen,allocations,unitSummaries};
}
function bamUtilityFixtures_(){
 const bills=[{billId:'SYN-4L',kind:'POWER_4L',grossYen:120000,periodStart:'2026-10-01',periodEnd:'2026-10-31',approved:true},{billId:'SYN-5L',kind:'POWER_5L',grossYen:30000,periodStart:'2026-10-01',periodEnd:'2026-10-31',approved:true}];
 const rooms=Array.from({length:15},(_,i)=>({unitId:'BAM-'+(202+i),historyVerified:true,occupancies:[]}));
 const occ=(id,start,end='')=>({contractId:'SYN-C-'+id,billingPartyId:'SYN-P-'+id,startDate:start,endDate:end});
 const tests=[],check=(label,expected,actual)=>{if(actual!==expected)throw new Error('Utility test failed: '+label);tests.push({label,expected,actual});};
 let r;
 rooms[0].occupancies=[occ('AFTER','2026-11-01')];r=bamAllocatePeriod_(bills,rooms);check('AFTER_PERIOD',0,r.tenantRecoveryYen);
 rooms[0].occupancies=[occ('MID','2026-10-20')];r=bamAllocatePeriod_(bills,rooms);check('MID_DAYS',12,r.allocations[0].days);check('MID_CHARGE',2328,r.tenantRecoveryYen);
 rooms[0].occupancies=[occ('FULL','2026-09-01')];r=bamAllocatePeriod_(bills,rooms);check('FULL',6000,r.tenantRecoveryYen);
 rooms[0].occupancies=[occ('LAST','2026-10-31')];r=bamAllocatePeriod_(bills,rooms);check('LAST_DAY',194,r.tenantRecoveryYen);
 rooms[0].occupancies=[occ('OLD','2026-09-01','2026-10-10'),occ('NEW','2026-10-20')];r=bamAllocatePeriod_(bills,rooms);check('OLD_DAYS',10,r.allocations[0].days);check('NEW_DAYS',12,r.allocations[1].days);check('VACANT_DAYS',9,r.unitSummaries[0].vacantDays);check('RECONCILE',150000,r.tenantRecoveryYen+r.companyBalanceYen);
 rooms[0].occupancies=[occ('DUAL','2026-09-01'),occ('DUAL','2026-09-01')];r=bamAllocatePeriod_(bills,rooms);check('CO_RESIDENTS',6000,r.tenantRecoveryYen);
 const blocked=(label,call)=>{let failed=false;try{call();}catch(e){failed=true;}check(label,true,failed);};rooms[0].occupancies=[occ('A','2026-09-01','2026-10-20'),occ('B','2026-10-20')];blocked('CONFLICT',()=>bamAllocatePeriod_(bills,rooms));
 rooms[0].occupancies=[];rooms[1].historyVerified=false;blocked('MISSING_HISTORY',()=>bamAllocatePeriod_(bills,rooms));rooms[1].historyVerified=true;
 blocked('UNAPPROVED_BILL',()=>bamAllocatePeriod_([bills[0],{...bills[1],approved:false}],rooms));
 blocked('MISMATCHED_PERIOD',()=>bamAllocatePeriod_([bills[0],{...bills[1],periodEnd:'2026-10-30'}],rooms));
 blocked('INVALID_DATE',()=>bamAllocatePeriod_([bills[0],{...bills[1],periodEnd:'2026-02-30'}],rooms));
 return {tests,fullRoomYen:6000,dailyRoomYen:194,supplierTotalYen:150000,periodStart:'2026-10-01',periodEnd:'2026-10-31'};
}
function stage06UtilityTest(){
 assertOwner_();pilotDatabase_();return bamUtilityFixtures_();
}
function verifyStage06Utility(){
 const r=stage06UtilityTest();console.log('STAGE 06 UTILITY: '+r.tests.length+' synthetic checks passed; no database writes.');
}

/** Stage 07: read-only aggregate reporting from explicitly configured migration review workbook. */
function stage07Report(){
  assertOwner_();
  const id=PropertiesService.getScriptProperties().getProperty('REVIEW_DB_ID');
  if(!id)return {configured:false,rows:[]};
  if(id===PropertiesService.getScriptProperties().getProperty('DB_ID'))throw new Error('Reporting workbook must be separate from the pilot database.');
  const db=SpreadsheetApp.openById(id);
  const setting=db.getSheetByName('Settings');
  if(!setting)throw new Error('Review safety settings unavailable.');
  const s=Object.fromEntries(setting.getDataRange().getDisplayValues().slice(1).map(r=>[r[0],String(r[1]).trim().toLowerCase()]));
  if(s.environment!=='migration_review'||s.issue_enabled!=='false'||s.email_enabled!=='false')throw new Error('Review safety settings not confirmed.');
  const sh=db.getSheetByName('REVIEW_MonthlyMetrics');
  if(!sh)throw new Error('Reporting table unavailable.');
  const header=['billing_cycle','property','external_billed_gross_yen','internal_allocation_gross_yen','supplier_power_gross_yen','supplier_water_gross_yen','invoice_pages','utility_coverage','data_status'];
  if(sh.getLastRow()>1500||JSON.stringify(sh.getRange(1,1,1,header.length).getDisplayValues()[0])!==JSON.stringify(header))throw new Error('Reporting schema mismatch.');
  const rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,header.length).getValues():[];
  const seen=new Set(), money=v=>{if(v==='')return null;if(typeof v!=='number'||!Number.isSafeInteger(v)||v<0)throw new Error('Invalid report amount.');return v;};
  return {configured:true,rows:rows.filter(r=>r[0]!=='').map(r=>{
    const month=String(r[0]),property=String(r[1]), key=month+'|'+property;
    if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)||!['BAMBOO','CHOKO','HIKARI'].includes(property)||seen.has(key)||r[8]!=='REVIEW_ONLY'||!['SOURCE_PRESENT','NOT_IN_SCOPE','POWER_SOURCE_MISSING'].includes(r[7]))throw new Error('Invalid or duplicate report row.');
    seen.add(key);return {month,property,billed:money(r[2]),internal:money(r[3]),power:money(r[4]),water:money(r[5]),pages:money(r[6]),coverage:String(r[7])};
  })};
}
function verifyStage07(){const r=stage07Report();console.log(r.configured?'STAGE07 READY: '+r.rows.length+' aggregate rows (read only).':'STAGE07: configure REVIEW_DB_ID in script properties.');}

/** Stage 08A: private read-only migration registry. All source data stays in Drive. */
const S08_HEADERS = {
  "REVIEW_Bamboo": [
    "Source row",
    "Room",
    "Residents (source)",
    "Move-in date",
    "Contract date",
    "Expiry",
    "Legacy reminder",
    "Monthly rent JPY",
    "Management total JPY",
    "Registration JPY",
    "Departure date",
    "Tenant 1",
    "Tenant 2",
    "Kana 1",
    "Kana 2",
    "Phone 1",
    "Phone 2",
    "Contact",
    "Contact phone 1",
    "Contact phone 2",
    "Snapshot / history",
    "Review flag",
    "Source workbook"
  ],
  "REVIEW_Choko": [
    "Source row",
    "Legacy account no",
    "Name",
    "Legacy unit label",
    "Address 1",
    "Address 2",
    "Area m2",
    "Original allocation ratio",
    "Account key",
    "Review flag",
    "Source"
  ],
  "REVIEW_MoveInCollections": [
    "Room",
    "Move-in date (legacy)",
    "Registration amount JPY (legacy)",
    "Registration status",
    "Initial rent JPY",
    "Initial common fee JPY",
    "Initial rent status",
    "Initial common fee status",
    "Receipt date",
    "Evidence / review note",
    "Next month advance JPY (source)",
    "Fee evidence total JPY (candidate)"
  ],
  "REVIEW_ContractEvidence": [
    "Room",
    "Contract start (p1)",
    "Contract expiry (p1)",
    "Signature date (p2)",
    "Residents",
    "Rent / month JPY",
    "Common / month JPY",
    "Registration JPY",
    "Resident phone candidate",
    "Emergency contact candidate",
    "Emergency phone candidate",
    "Relationship candidate",
    "Review note",
    "Private original",
    "Approval"
  ],
  "REVIEW_FeeEvidence": [
    "Room",
    "Document / legacy move-in date",
    "Days per source",
    "Registration JPY",
    "Initial rent JPY",
    "Initial common JPY",
    "Next month combined JPY",
    "Printed total JPY",
    "Reconciled candidate JPY",
    "Collection status",
    "Review note",
    "Private original",
    "Approval"
  ],
  "REVIEW_Status": [
    "項目 / Item",
    "内容 / Details"
  ],
  "REVIEW_InvoicePDF": [
    "billing_cycle",
    "property",
    "issue_date_printed",
    "page",
    "account_or_room",
    "gross_yen_printed",
    "tax_yen_printed_if_verified",
    "classification",
    "source_file",
    "source_drive_id",
    "review_status"
  ]
};
function stage08ReviewBook_(){
  assertOwner_();
  const p=PropertiesService.getScriptProperties(), id=p.getProperty('REVIEW_DB_ID');
  if(!id||id===p.getProperty('DB_ID'))throw new Error('Separate review database required.');
  const db=SpreadsheetApp.openById(id), sh=db.getSheetByName('Settings');
  if(!sh||sh.getLastRow()>100)throw new Error('Review settings unavailable.');
  const rows=sh.getRange(1,1,sh.getLastRow(),2).getDisplayValues(), s={};
  if(rows[0][0]!=='key'||rows[0][1]!=='value')throw new Error('Settings schema mismatch.');
  for(const r of rows.slice(1)){const k=r[0].trim();if(!k)continue;if(Object.prototype.hasOwnProperty.call(s,k))throw new Error('Duplicate review setting.');s[k]=String(r[1]).trim().toLowerCase();}
  if(s.environment!=='migration_review'||s.issue_enabled!=='false'||s.email_enabled!=='false')throw new Error('Review safety settings not confirmed.');
  return db;
}
function stage08Rows_(db,name){
  const sh=db.getSheetByName(name), h=S08_HEADERS[name], last=sh?sh.getLastRow():0;
  if(!sh||!h||last<1||last>1500)throw new Error('Review schema mismatch: '+name);
  // Read header and rows in one service request; header values must still match exactly.
  const all=sh.getRange(1,1,last,h.length).getValues();
  if(JSON.stringify(all[0])!==JSON.stringify(h))throw new Error('Review schema mismatch: '+name);
  return all.slice(1).filter(r=>r.some(v=>v!==''&&v!==null));
}
function stage08Date_(v){
  if(v instanceof Date)v=Utilities.formatDate(v,'Asia/Tokyo','yyyy-MM-dd');
  const s=String(v||'');if(!/^\d{4}-\d{2}-\d{2}$/.test(s))return null;
  const d=new Date(s+'T00:00:00Z');return !isNaN(d)&&d.toISOString().slice(0,10)===s?s:null;
}
function stage08Money_(v){if(v===''||v===null||v===undefined)return null;const n=Number(v);return Number.isSafeInteger(n)&&n>=0?n:null;}
function stage08Link_(v){const m=String(v||'').match(/^https:\/\/drive\.google\.com\/file\/d\/([A-Za-z0-9_-]{10,})\/view(?:\?[^#]*)?$/);return m?'https://drive.google.com/file/d/'+m[1]+'/view':null;}
function stage08Room_(v){return /^\d{1,6}$/.test(String(v))?String(v):null;}
function stage08Registry_(reader){
  const read=reader||((db)=>n=>stage08Rows_(db,n))(stage08ReviewBook_()), asText=v=>String(v??'').trim(), amount=stage08Money_, date=stage08Date_;
  const idx=(rows,col,filter)=>{const m=new Map();for(const r of rows){if(filter&&!filter(r))continue;const k=stage08Room_(r[col]);if(!k)throw new Error('Invalid room key.');if(m.has(k))throw new Error('Duplicate room key in review data.');m.set(k,r);}return m;};
  const bamboo=read('REVIEW_Bamboo'), evidence=idx(read('REVIEW_ContractEvidence'),0), fees=idx(read('REVIEW_FeeEvidence'),0),
    collections=idx(read('REVIEW_MoveInCollections'),0,r=>!!stage08Room_(r[0]));
  const current=idx(bamboo,1,r=>r[20]==='CURRENT_SNAPSHOT');
  if(bamboo.some(r=>!['CURRENT_SNAPSHOT','DEPARTED_FY2026'].includes(r[20])))throw new Error('Unrecognized occupancy status.');
  if(!current.size)throw new Error('No occupancy snapshot found.');
  const status=read('REVIEW_Status').find(r=>r[0]==='Snapshot'), snapshot=date(asText(status?.[1]).match(/\d{4}-\d{2}-\d{2}/)?.[0]), today=Utilities.formatDate(new Date(),'Asia/Tokyo','yyyy-MM-dd');
  if(!snapshot)throw new Error('Snapshot date not confirmed.');
  const rooms=[...current].map(([room,r])=>{
    const count=amount(r[2]);if(count===null||count>20)throw new Error('Invalid resident count.');
    const names=[asText(r[11]),asText(r[12])].filter(Boolean), c=evidence.get(room), f=fees.get(room), p=collections.get(room), flags=[];
    if(names.length!==count)flags.push('RESIDENT_COUNT_MISMATCH');
    if(count&&!c)flags.push('CONTRACT_MISSING');
    if(!count&&(c||f||p))flags.push('VACANCY_EVIDENCE_CONFLICT');
    const start=date(c?.[1]), expiry=date(c?.[2]), signature=date(c?.[3]), rent=amount(c?.[5]), management=amount(c?.[6]), registration=amount(c?.[7]);
    const checked=!!c&&!!start&&!!expiry&&start<=expiry&&start===date(r[4])&&expiry===date(r[5])&&count===amount(c[4])&&rent!==null&&management!==null&&registration!==null&&rent===amount(r[7])&&management===amount(r[8])&&registration===amount(r[9])&&asText(c[14]).startsWith('TERM_CHECKED');
    if(c&&!checked)flags.push('TERM_CONFLICT');
    if(c&&!stage08Link_(c[13]))flags.push('CONTRACT_PDF_MISSING');
    if(count)flags.push('CONTACT_REVIEW');
    if(count&&!f)flags.push('FEE_EVIDENCE_MISSING');
    const fee=f?{date:date(f[1]),registration:amount(f[3]),rent:amount(f[4]),management:amount(f[5]),advance:amount(f[6]),printed:amount(f[7]),total:amount(f[8]),status:asText(f[9]),note:asText(f[10]),link:stage08Link_(f[11]),approval:asText(f[12])}:null;
    if(fee){
      const vals=[fee.registration,fee.rent,fee.management,fee.advance];
      if(vals.some(v=>v===null)||fee.total===null||vals.reduce((a,b)=>a+b,0)!==fee.total||!p||fee.registration!==amount(p[2])||fee.rent!==amount(p[4])||fee.management!==amount(p[5])||fee.advance!==amount(p[10])||fee.total!==amount(p[11])||[p[3],p[6],p[7]].some(v=>v!==fee.status))flags.push('FEE_CONFLICT');
      if(!fee.link)flags.push('FEE_PDF_MISSING');
      if(fee.printed!==fee.total)flags.push('FEE_PRINTED_CORRECTED');
      if(fee.advance>0)flags.push('ADVANCE_RECONCILE');
    }
    if(count&&bamboo.some(h=>String(h[1])===room&&h[20]==='DEPARTED_FY2026'&&date(h[10])&&date(r[3])&&date(h[10])>=date(r[3])))flags.push('OCCUPANCY_OVERLAP');
    const days=checked?Math.round((Date.parse(expiry+'T00:00:00Z')-Date.parse(today+'T00:00:00Z'))/86400000):null;
    const renewal=checked?opsShiftMonth_(expiry,-1):null;
    return {room,count,names,englishNames:opsResidentDisplay_(r),moveIn:date(r[3]),start,expiry,signature,checked,rent,management,registration,days,renewal,flags,legacyNote:asText(r[21]),contractNote:asText(c?.[12]),contractLink:stage08Link_(c?.[13]),contact:{residentPhone:asText(c?.[8]),emergency:asText(c?.[9]),emergencyPhone:asText(c?.[10]),relationship:asText(c?.[11])},fee};
  }).sort((a,b)=>Number(a.room)-Number(b.room));
  if([...evidence.keys(),...fees.keys(),...collections.keys()].some(k=>!current.has(k)))throw new Error('Unmatched evidence room.');
  const testStates=opsSettlementTestStates_();
  const history=bamboo.filter(r=>r[20]==='DEPARTED_FY2026').map(r=>{const h={room:stage08Room_(r[1]),names:[asText(r[11]),asText(r[12])].filter(Boolean),englishNames:opsResidentDisplay_(r),moveIn:date(r[3]),departure:date(r[10]),rent:amount(r[7]),management:amount(r[8]),note:asText(r[21])};h.testKey=opsDepartureKey_(h);h.testStatus=['SENT','CLOSED'].includes(testStates[h.testKey])?testStates[h.testKey]:'PENDING';return h;});
  const seen=new Set(), choko=read('REVIEW_Choko').map(r=>{
    const key=asText(r[8]);if(!key||seen.has(key))throw new Error('Duplicate or missing Choko account key.');seen.add(key);
    const area=r[6]===''?null:Number(r[6]),ratio=r[7]===''?null:Number(r[7]);
    return {key,legacyNo:asText(r[1]),label:asText(r[3]),name:asText(r[2]),area:Number.isFinite(area)&&area>=0?area:null,ratio:Number.isFinite(ratio)&&ratio>=0&&ratio<=1?ratio:null,internal:/笹屋|sasaya/i.test(asText(r[2])),note:asText(r[9])};
  });
  const hm=new Map();for(const r of read('REVIEW_InvoicePDF').filter(r=>r[1]==='HIKARI'&&r[7]==='EXTERNAL')){
    const key=asText(r[4]),cycle=asText(r[0]),gross=amount(r[5]);if(!key||!/^\d{4}-\d{2}$/.test(cycle)||gross===null)throw new Error('Invalid Hikari invoice evidence.');
    const list=hm.get(key)||[];if(list.some(x=>x.cycle===cycle))throw new Error('Duplicate Hikari account cycle.');list.push({cycle,gross});hm.set(key,list);
  }
  const hikari=[...hm].map(([key,list])=>{list.sort((a,b)=>b.cycle.localeCompare(a.cycle));return {key,latest:list[0],months:list.length};});
  return {snapshot,today,rooms,history,choko,hikari,counts:{rooms:rooms.length,occupied:rooms.filter(r=>r.count>0).length,residents:rooms.reduce((a,r)=>a+r.count,0),terms:rooms.filter(r=>r.checked).length,fees:rooms.filter(r=>r.fee).length,history:history.length,choko:choko.length,hikari:hikari.length}};
}
function stage08Registry(){
  assertOwner_();
  if(PropertiesService.getScriptProperties().getProperty('REVIEW_TENANTS_ENABLED')!=='TRUE')return {enabled:false};
  return {enabled:true,...stage08Registry_()};
}
function verifyStage08A(){
  assertOwner_();const d=stage08Registry_(), c=d.counts;
  console.log('STAGE08A READY: '+c.rooms+' rooms; '+c.occupied+' occupied; '+c.residents+' residents; '+c.terms+' checked terms; '+c.fees+' fee records; '+c.history+' history rows; '+c.choko+' Choko accounts; '+c.hikari+' Hikari accounts. Read only.');
  console.log('Confidential view '+(PropertiesService.getScriptProperties().getProperty('REVIEW_TENANTS_ENABLED')==='TRUE'?'enabled':'disabled')+'. No private identifiers logged.');
}

/* Consolidated owner-only operational review. No production writes. */
S08_HEADERS.REVIEW_UtilityPDF=['supplier_month_or_period_end_month','invoice_cycle','property','type','period_start','period_end','usage','usage_unit','gross_yen','tax_yen','source_file','source_drive_id','page','review_status'];
S08_HEADERS.REVIEW_SourceFiles=['Source file','Drive reference (private)','Type','Review state'];
function opsShiftMonth_(date,offset){
  if(!/^\d{4}-\d{2}-\d{2}$/.test(date)||!Number.isInteger(offset))throw new Error('Invalid calendar date.');
  const [y,m,d]=date.split('-').map(Number), t=new Date(Date.UTC(y,m-1+offset,1));
  const last=new Date(Date.UTC(t.getUTCFullYear(),t.getUTCMonth()+1,0)).getUTCDate();
  t.setUTCDate(Math.min(d,last));return t.toISOString().slice(0,10);
}
function opsRenewals_(registry){
  const limit=opsShiftMonth_(registry.today,3);
  return {limit,items:registry.rooms.filter(r=>r.count&&r.checked&&r.expiry<=limit).sort((a,b)=>a.expiry.localeCompare(b.expiry)),unverified:registry.rooms.filter(r=>r.count&&!r.checked).length};
}
function opsOriginal_(value){
  const s=String(value||'').trim();
  if(/^[A-Za-z0-9_-]{10,}$/.test(s))return 'https://drive.google.com/file/d/'+s+'/view';
  const m=s.match(/^https:\/\/(drive\.google\.com\/file\/d|docs\.google\.com\/(?:document|spreadsheets|presentation)\/d)\/([A-Za-z0-9_-]{10,})(?:\/[^?#]*)?(?:\?[^#]*)?$/);
  return m?'https://'+m[1]+'/'+m[2]+(m[1].startsWith('drive')?'/view':'/edit'):null;
}
S08_HEADERS.REVIEW_InvoiceLines=['billing_cycle','property','account','gross_yen','rent_yen','management_yen','electricity_gross_yen','water_gross_yen','other_yen','printed_tax_yen','source_reference','review_status'];
// Historical aliases follow the legacy register account order, not the unit label
// (two accounts can share a unit). Names are loaded only from the private register.
function opsChokoName_(account,registry){
 const aliases=['C1','SASAYA_INTERNAL','T2','T3','C4','C5'],n=aliases.indexOf(account)+1;
 const hits=registry.filter(r=>r.key===account||(n>0&&String(r.legacyNo)===String(n)));
 return hits.length===1&&hits[0].name?hits[0].name:null;
}
function opsInvoiceKey_(x){
 return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify([x.cycle,x.property,x.account,x.date,x.page,x.gross,x.file]),Utilities.Charset.UTF_8).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');
}
function opsPaymentAdjustment_(billed,received){
 if(!Number.isSafeInteger(billed)||billed<0||!Number.isSafeInteger(received)||received<0||received>100000000)throw new Error('Invalid whole-yen payment.');
 return billed-received;
}
function opsPaymentTestUpdate(key,expected,received){
 assertOwner_();
 if(PropertiesService.getScriptProperties().getProperty('REVIEW_TENANTS_ENABLED')!=='TRUE'||!/^[a-f0-9]{64}$/.test(key))throw new Error('Invalid access.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const hits=opsReviewData().invoices.filter(x=>x.testKey===key&&x.classification==='EXTERNAL'&&x.gross!==null);
  if(hits.length!==1)throw new Error('Invoice missing or ambiguous.');
  const x=hits[0], prop=PropertiesService.getScriptProperties(), k='OPS_PAY_TEST_'+key;
  if(x.testReceived!==(expected??null))throw new Error('State changed. Refresh.');
  if(received===null)prop.deleteProperty(k);else{opsPaymentAdjustment_(x.gross,received);prop.setProperty(k,String(received));}
  return {key,received,confirmed:received!==null,adjustment:received===null?null:opsPaymentAdjustment_(x.gross,received)};
 }finally{lock.releaseLock()}
}
function opsSettlementEvidence_(h,utility){
 return !!h.departure&&['POWER_GENERAL','POWER_LOW'].every(type=>utility.some(u=>u.property==='BAMBOO'&&u.type===type&&u.start&&u.end&&u.start<=h.departure&&u.end>=h.departure&&u.gross!==null));
}
// Proposed final power amount is a reference only. Do not assume a bill is
// outstanding or a prepaid charge is paid; room/account overlap needs review.
function opsSettlementPreset_(h,utility,invoices,registry){
 const month=(h.departure||'').slice(0,7);
 if(!h.departure||!h.moveIn||h.moveIn>h.departure||!Number.isSafeInteger(h.management))return null;
 const calc=opsSettlementCalc_(h,{version:2,commonPaid:0,lines:{rent:[],common:[],utility:[]}});
 const current=registry.rooms.find(r=>r.room===h.room&&r.count);
 const overlap=!!(current&&(!current.moveIn||current.moveIn<=h.departure))||registry.history.some(r=>r!==h&&r.room===h.room&&(!r.moveIn||!r.departure||r.moveIn<=h.departure&&r.departure>=h.moveIn));
 const pair=['POWER_GENERAL','POWER_LOW'].map(type=>utility.filter(u=>u.property==='BAMBOO'&&u.type===type&&u.start&&u.end&&u.start<=h.departure&&u.end>=h.departure&&Number.isSafeInteger(u.gross)&&u.gross>=0));
 let power=null;
 if(!overlap&&pair.every(x=>x.length===1)&&pair[0][0].start===pair[1][0].start&&pair[0][0].end===pair[1][0].end){
   const [a,b]=pair.map(x=>x[0]),start=bamIsoDay_(a.start),end=bamIsoDay_(a.end),days=end-start+1,occupied=Math.max(0,Math.min(end,bamIsoDay_(h.departure))-Math.max(start,bamIsoDay_(h.moveIn))+1),gross=a.gross+b.gross;
   if(days>0&&days<=366&&occupied>0&&Number.isSafeInteger(gross)){
     power={month:a.month,start:a.start,end:a.end,days:occupied,totalDays:days,amount:occupied===days?Math.ceil(gross*3/75):Math.ceil(gross*3/(75*days))*occupied};
   }
 }
 // Historical rows are explicitly labelled room references, not proof of payer,
 // actual receipt, or the applicable rent period (older cycles may differ).
 const refs=invoices.filter(x=>x.property==='BAMBOO'&&x.account===h.room&&x.cycle>=opsShiftMonth_(month+'-01',-1).slice(0,7)).map(x=>({cycle:x.cycle,gross:x.gross,rent:x.lines?.rent,management:x.lines?.management,power:x.lines?.power}));
 return {month,commonDue:calc.commonDue,occupied:calc.occupied,days:calc.days,overlap,power,refs};
}
function opsSettlementEntry_(entry){
 if(!entry)throw new Error('Missing settlement values.');
 const amount=v=>Number.isSafeInteger(v)&&Math.abs(v)<=100000000;
 if(entry.version!==2){
  const keys=['rent','commonPaid','utility','rentExtra','commonExtra','utilityExtra'];
  if(keys.some(k=>!amount(entry[k]))||['rent','commonPaid','utility'].some(k=>entry[k]<0))throw new Error('Invalid legacy settlement.');
  return Object.fromEntries(keys.map(k=>[k,entry[k]]));
 }
 if(!amount(entry.commonPaid)||entry.commonPaid<0||!entry.lines||typeof entry.lines!=='object')throw new Error('Invalid common fee paid.');
 const clean={version:2,commonPaid:entry.commonPaid,lines:{}};
 for(const cat of ['rent','common','utility']){
  const list=entry.lines[cat];
  if(!Array.isArray(list)||list.length>10)throw new Error('Invalid line count.');
  clean.lines[cat]=list.map(r=>{
   if(!r||typeof r.month!=='string'||!/^\d{4}-(0[1-9]|1[0-2])$/.test(r.month)||typeof r.description!=='string'||r.description.length>60||!amount(r.amount))throw new Error('Enter a valid month, description and whole-yen amount.');
   return {month:r.month,description:r.description.trim(),amount:r.amount};
  });
 }
 return clean;
}
function opsSettlementCalc_(h,entry){
 const v=opsSettlementEntry_(entry);
 if(!h.departure||!h.moveIn||h.moveIn>h.departure||h.management===null)throw new Error('Missing historical departure or fee.');
 const month=h.departure.slice(0,7), first=month+'-01', next=opsShiftMonth_(first,1);
 const day=v=>Date.parse(v+'T00:00:00Z')/86400000, days=day(next)-day(first), occupied=day(h.departure)-Math.max(day(first),day(h.moveIn))+1;
 const commonDue=Math.ceil(h.management*occupied/days);
 const extras=v.version===2?Object.values(v.lines).flat().reduce((n,r)=>n+r.amount,0):-v.rent+v.utility+v.rentExtra+v.commonExtra+v.utilityExtra;
 const net=commonDue-v.commonPaid+extras;
 return {days,occupied,commonDue,net};
}
function opsSettlementDraftTest(key,entry){
 assertOwner_();
 if(PropertiesService.getScriptProperties().getProperty('REVIEW_TENANTS_ENABLED')!=='TRUE'||!/^[a-f0-9]{64}$/.test(key))throw new Error('Invalid access.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const d=opsReviewData(), hits=d.registry.history.filter(x=>x.testKey===key);
  if(hits.length!==1||hits[0].testStatus!=='PENDING')throw new Error('Departure missing or already closed.');
  const h=hits[0],p=PropertiesService.getScriptProperties(),k='OPS_SETTLE_DRAFT_'+key;
  if(entry===null){p.deleteProperty(k);return {key,draft:null}}
  const calc=opsSettlementCalc_(h,entry), approved=entry.approved===true&&h.utilityEvidence===true;
  const clean=opsSettlementEntry_(entry);
  const draft={...clean,...calc,approved};
  if(Utilities.newBlob(JSON.stringify(draft)).getBytes().length>8000)throw new Error('Settlement draft too large. Shorten descriptions.');
  p.setProperty(k,JSON.stringify(draft));return {key,draft};
 }finally{lock.releaseLock()}
}
function opsReviewData(){return opsReviewDataCore_(false);}
// Request-scoped reads only. No persistent cache of confidential or financial records.
function opsReviewDataCore_(billingOnly,cycles){
  assertOwner_();
  if(PropertiesService.getScriptProperties().getProperty('REVIEW_TENANTS_ENABLED')!=='TRUE')return {registry:{enabled:false}};
  const db=stage08ReviewBook_(),memo=new Map(),read=n=>{if(!memo.has(n))memo.set(n,stage08Rows_(db,n));return memo.get(n);},registry={enabled:true,...stage08Registry_(read)};
  const safeMonth=v=>v instanceof Date?Utilities.formatDate(v,'Asia/Tokyo','yyyy-MM'):String(v||'');
  const utility=read('REVIEW_UtilityPDF').filter(r=>!/duplicate|excluded/i.test(String(r[13]))).map(r=>({month:safeMonth(r[0]),cycle:safeMonth(r[1]),property:String(r[2]),type:String(r[3]),start:stage08Date_(r[4]),end:stage08Date_(r[5]),usage:String(r[6]??''),unit:String(r[7]??''),gross:stage08Money_(r[8]),tax:stage08Money_(r[9]),taxPreview:stage08Money_(r[8])===null||!/(POWER|WATER)/i.test(String(r[3]))?null:opsUtilityIncludedTax_(stage08Money_(r[8])),file:String(r[10]),link:opsOriginal_(r[11]),page:String(r[12]),status:String(r[13])}));
  const invoices=read('REVIEW_InvoicePDF').filter(r=>!billingOnly||!cycles||cycles.includes(safeMonth(r[0]))).map(r=>({cycle:safeMonth(r[0]),property:String(r[1]),date:stage08Date_(r[2]),page:String(r[3]),account:String(r[4]),gross:stage08Money_(r[5]),tax:stage08Money_(r[6]),classification:String(r[7]),file:String(r[8]),link:opsOriginal_(r[9]),status:String(r[10])}));
  const props=billingOnly?{}:PropertiesService.getScriptProperties().getProperties(), lineRows=!billingOnly&&db.getSheetByName('REVIEW_InvoiceLines')?read('REVIEW_InvoiceLines'):[], lineIndex=new Map();
  const lineKey=(cycle,property,account,gross)=>JSON.stringify([cycle,property,account,gross]);
  for(const r of lineRows)if(r[11]==='PDF_LINES_CHECKED'){const k=lineKey(safeMonth(r[0]),String(r[1]),String(r[2]),stage08Money_(r[3])),rows=lineIndex.get(k)||[];rows.push(r);lineIndex.set(k,rows);}
  for(const x of invoices){
   if(x.property==='CHOKO')x.accountName=opsChokoName_(x.account,registry.choko);
   const matches=lineIndex.get(lineKey(x.cycle,x.property,x.account,x.gross))||[];
   if(matches.length===1){const r=matches[0], v=r.slice(4,10).map(stage08Money_);if(v.every(n=>n!==null)&&v.slice(0,5).reduce((a,b)=>a+b,0)===x.gross){x.lines={rent:v[0],management:v[1],power:v[2],water:v[3],other:v[4],tax:v[5]};}}
   x.testKey=opsInvoiceKey_(x);const raw=props['OPS_PAY_TEST_'+x.testKey];
   x.testConfirmed=raw!=null&&/^(0|[1-9]\d*)$/.test(raw)&&Number.isSafeInteger(Number(raw))&&Number(raw)<=100000000&&x.gross!=null;
   x.testReceived=x.testConfirmed?Number(raw):null;
   x.testAdjustment=x.testConfirmed?opsPaymentAdjustment_(x.gross,x.testReceived):null;
  }
  if(billingOnly)return {registry,utility,invoices};
  for(const h of registry.history){h.utilityEvidence=opsSettlementEvidence_(h,utility);h.preset=opsSettlementPreset_(h,utility,invoices,registry);const raw=props['OPS_SETTLE_DRAFT_'+h.testKey];h.draft=raw?JSON.parse(raw):null;if(h.draft){try{const c=opsSettlementCalc_(h,h.draft);if(!h.utilityEvidence||c.net!==h.draft.net||c.commonDue!==h.draft.commonDue)h.draft.approved=false;}catch(_){h.draft.approved=false;}}}
  const documents=read('REVIEW_SourceFiles').map(r=>({name:String(r[0]),link:opsOriginal_(r[1]),type:String(r[2]),status:String(r[3])}));
  return {registry,renewals:opsRenewals_(registry),utility,invoices,documents};
}
function opsDraftPlan_(month){
  if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))throw new Error('Invalid issue month.');
  const next=opsShiftMonth_(month+'-01',1), prev=opsShiftMonth_(month+'-01',-1);
  const end=d=>new Date(Date.parse(opsShiftMonth_(d,1)+'T00:00:00Z')-86400000).toISOString().slice(0,10);
  return {BAMBOO:{issue:month+'-10',rent:next.slice(0,7),rentStart:next,rentEnd:end(next),utility:prev.slice(0,7)},CHOKO:{issue:end(month+'-01'),utility:month},HIKARI:{issue:end(month+'-01'),rent:month}};
}
function opsDraftRates_(r,p){
 const valid=r.checked&&Number.isSafeInteger(r.rent)&&Number.isSafeInteger(r.management)&&r.moveIn&&r.moveIn<=p.rentStart&&r.start<=p.rentStart&&!r.flags.includes('RESIDENT_COUNT_MISMATCH');
 const renewal=!!(valid&&r.expiry<p.rentEnd), overlap=r.flags.includes('OCCUPANCY_OVERLAP');
 // Owner-confirmed rule: registration is a one-time move-in charge, separate
 // from recurring rent/common fees/utilities. Continuous tenancy renewal never
 // repeats registration or initial month charges. Contract renewal itself
 // still requires evidence; an assumed continuation is a forecast only.
 // A genuine new tenancy is handled separately in move-in review.
 return {rent:valid?r.rent:null,management:valid?r.management:null,registration:0,renewalPending:renewal,occupancyReview:overlap};
}
function opsBambooUtilityPair_(rows){
 const pair=['POWER_GENERAL','POWER_LOW'].map(type=>rows.filter(x=>x.type===type));
 if(!pair.every(xs=>xs.length===1))return null;
 const [a,b]=pair.map(xs=>xs[0]);
 if(a.start!==b.start||a.end!==b.end||![a,b].every(x=>Number.isSafeInteger(x.gross)&&x.gross>=0))return null;
 const start=bamIsoDay_(a.start),end=bamIsoDay_(a.end),days=end-start+1;
 return days>0&&days<=366?{a,b,start,end,days,total:a.gross+b.gross}:null;
}
function opsUtilityLiabilityKey_(r,q){
 const data=[r.room,r.names,r.moveIn,q.a.month,q.a.start,q.a.end,q.a.gross,q.b.gross,q.a.file,q.b.file,q.a.page,q.b.page];
 return 'OPS_UTILITY_LIABILITY_'+Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(data),Utilities.Charset.UTF_8).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');
}
function opsUtilityOverlap_(r,history,q){
 if(!r.flags.includes('OCCUPANCY_OVERLAP'))return false;
 const prior=history.filter(h=>h.room===r.room);
 // A completed historical overlap cannot block a later, non-overlapping service period.
 return !prior.length||prior.some(h=>!h.departure||bamIsoDay_(h.departure)>=q.start);
}
function opsUtilityDays_(r,q){
 if(!r.checked||!r.moveIn||r.flags.includes('RESIDENT_COUNT_MISMATCH'))return null;
 return Math.max(0,Math.min(q.end,bamIsoDay_(r.expiry))-Math.max(q.start,bamIsoDay_(r.moveIn))+1);
}
function opsApproveUtilityLiability(room,month){
 assertOwner_();const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const d=opsReviewData();if(!d.registry.enabled)throw new Error('Confidential review disabled.');
  const p=opsDraftPlan_(month).BAMBOO,r=d.registry.rooms.find(x=>x.room===String(room)&&x.count>0);
  const q=opsBambooUtilityPair_(d.utility.filter(x=>x.property==='BAMBOO'&&x.month===p.utility&&!/duplicate|excluded/i.test(x.status)));
  if(!r||!q||opsUtilityDays_(r,q)!==q.days||!opsUtilityOverlap_(r,d.registry.history,q))throw new Error('Current tenancy or utility period must be reviewed.');
  const props=PropertiesService.getScriptProperties(),key=opsUtilityLiabilityKey_(r,q);
  if(!props.getProperty(key))props.setProperty(key,JSON.stringify({confirmedAt:new Date().toISOString(),room:r.room,periodStart:q.a.start,periodEnd:q.a.end,decision:'CURRENT_TENANT_FULL_PERIOD'}));
  return opsDraftPreview(month);
 }finally{lock.releaseLock()}
}
function opsDraftPreview(month){assertOwner_();return opsDraftPreviewCore_(month,opsReviewDataCore_(true));}
function opsDraftPreviewCore_(month,d){
 if(!d.registry.enabled)throw new Error('Confidential review disabled.');
 const plan=opsDraftPlan_(month),p=plan.BAMBOO;
 const bamboo=d.registry.rooms.filter(r=>r.count).map(r=>({...opsDraftRates_(r,p),room:r.room,names:r.names,englishNames:r.englishNames,advanceReview:!!r.fee?.advance,blocked:true}));
 const evidence=(property,month)=>d.utility.filter(x=>x.property===property&&x.month===month&&!/duplicate|excluded/i.test(x.status));
 const bambooEvidence=evidence('BAMBOO',p.utility),chokoEvidence=evidence('CHOKO',plan.CHOKO.utility),q=opsBambooUtilityPair_(bambooEvidence);
 if(q)for(const x of bamboo){
  const r=d.registry.rooms.find(r=>r.room===x.room),occupied=opsUtilityDays_(r,q);
  if(occupied===null)continue;
  const overlap=opsUtilityOverlap_(r,d.registry.history,q),confirmed=overlap&&!!PropertiesService.getScriptProperties().getProperty(opsUtilityLiabilityKey_(r,q));
  if(overlap&&!confirmed){x.utilityApprovalAvailable=occupied===q.days;x.utilityPeriodStart=q.a.start;x.utilityPeriodEnd=q.a.end;continue;}
  x.occupancyReview=false;
  x.utility=occupied===q.days?Math.ceil(q.total*3/75):Math.ceil(q.total*3/(75*q.days))*occupied;
  x.utilityDays=occupied;x.utilityTax=opsUtilityIncludedTax_(x.utility);
 }
 return {plan,bamboo,bambooEvidence,chokoEvidence,hikari:d.registry.hikari,blocked:true};
}
function verifySasayaConsolidated(){
  assertOwner_();verifyStage08A();
  const db=stage08ReviewBook_();
  const n=stage08Rows_(db,'REVIEW_UtilityPDF').length, i=stage08Rows_(db,'REVIEW_InvoicePDF').length, f=stage08Rows_(db,'REVIEW_SourceFiles').length;
  if(opsShiftMonth_('2027-03-31',-1)!=='2027-02-28'||opsShiftMonth_('2028-01-31',1)!=='2028-02-29'||opsDraftPlan_('2027-01').BAMBOO.rent!=='2027-02'||opsDraftPlan_('2026-12').CHOKO.issue!=='2026-12-31')throw new Error('Calendar fixture failed.');
  if(opsUtilityIncludedTax_(11000)!==1000||opsUtilityIncludedTax_(10000)!==909||opsRomanName_('カナ テスト')!=='Kana Tesuto')throw new Error('Review calculation fixture failed.');
  if(opsChokoName_('C4',[{legacyNo:'5',name:'Test company'}])!=='Test company'||opsChokoName_('C4',[{legacyNo:'5',name:'A'},{legacyNo:'5',name:'B'}])!==null)throw new Error('Account alias fixture failed.');
  if(opsPaymentAdjustment_(100,90)!==10||opsPaymentAdjustment_(100,110)!==-10)throw new Error('Payment fixture failed.');
  const h={departure:'2026-12-15',moveIn:'2026-01-01',management:31000}, lines={rent:[{month:'2027-01',description:'Refund',amount:-42500},{month:'2027-02',description:'Refund',amount:-42500}],common:[{month:'2027-01',description:'Refund',amount:-23000}],utility:[{month:'2026-11',description:'Power',amount:4000},{month:'2026-12',description:'Power',amount:5000}]};
  if(opsSettlementCalc_(h,{version:2,commonPaid:31000,lines}).net!==-115000)throw new Error('Multi-line settlement fixture failed.');
  const departure={room:'214',moveIn:'2026-01-01',departure:'2026-09-06',management:23100};
  const pair=['POWER_GENERAL','POWER_LOW'].map((type,i)=>({property:'BAMBOO',type,start:'2026-08-20',end:'2026-09-18',month:'2026-09',gross:i?30000:120000}));
  const preset=opsSettlementPreset_(departure,pair,[],{rooms:[],history:[departure]});
  if(preset.commonDue!==4620||preset.power.days!==18||preset.power.amount!==3600||opsSettlementPreset_(departure,pair,[],{rooms:[{room:'214',count:1,moveIn:'2026-09-01'}],history:[departure]}).power!==null)throw new Error('Settlement preset fixture failed.');
  const r={checked:true,rent:42500,management:23100,moveIn:'2026-01-01',start:'2026-01-01',expiry:'2027-01-15',flags:[]};
  const projection=opsDraftRates_(r,opsDraftPlan_('2027-01').BAMBOO);
  if(!projection.renewalPending||projection.registration!==0||projection.rent+projection.management!==65600)throw new Error('Renewal projection fixture failed.');
  console.log('CONSOLIDATED REVIEW READY: '+n+' supplier rows; '+i+' invoice rows; '+f+' archive rows. Calendar checks passed. No issuance or email.');
}

/* Display and isolated settlement test helpers. Never rewrite source records. */
function opsRomanName_(v){
 const kana=String(v||'').normalize('NFKC').replace(/[\u30a1-\u30f6]/g,x=>String.fromCharCode(x.charCodeAt(0)-96)).trim();
 if(!kana)return '';
 const one={あ:'a',い:'i',う:'u',え:'e',お:'o',か:'ka',き:'ki',く:'ku',け:'ke',こ:'ko',さ:'sa',し:'shi',す:'su',せ:'se',そ:'so',た:'ta',ち:'chi',つ:'tsu',て:'te',と:'to',な:'na',に:'ni',ぬ:'nu',ね:'ne',の:'no',は:'ha',ひ:'hi',ふ:'fu',へ:'he',ほ:'ho',ま:'ma',み:'mi',む:'mu',め:'me',も:'mo',や:'ya',ゆ:'yu',よ:'yo',ら:'ra',り:'ri',る:'ru',れ:'re',ろ:'ro',わ:'wa',を:'o',ん:'n',が:'ga',ぎ:'gi',ぐ:'gu',げ:'ge',ご:'go',ざ:'za',じ:'ji',ず:'zu',ぜ:'ze',ぞ:'zo',だ:'da',ぢ:'ji',づ:'zu',で:'de',ど:'do',ば:'ba',び:'bi',ぶ:'bu',べ:'be',ぼ:'bo',ぱ:'pa',ぴ:'pi',ぷ:'pu',ぺ:'pe',ぽ:'po',ゔ:'vu',ぁ:'a',ぃ:'i',ぅ:'u',ぇ:'e',ぉ:'o'};
 const pair={しゃ:'sha',しゅ:'shu',しょ:'sho',じゃ:'ja',じゅ:'ju',じょ:'jo',ちゃ:'cha',ちゅ:'chu',ちょ:'cho',ぢゃ:'ja',ぢゅ:'ju',ぢょ:'jo',ふぁ:'fa',ふぃ:'fi',ふぇ:'fe',ふぉ:'fo',てぃ:'ti',でぃ:'di',うぃ:'wi',うぇ:'we',うぉ:'wo'};
 for(const k of ['き','ぎ','に','ひ','び','ぴ','み','り'])for(const [s,end] of [['ゃ','a'],['ゅ','u'],['ょ','o']])pair[k+s]=one[k].slice(0,-1)+'y'+end;
 const parts=kana.split(/[\s・]+/).filter(Boolean).map(word=>{
  let out='',double=false;
  for(let i=0;i<word.length;i++){
   let ch=word[i], syll=pair[word.slice(i,i+2)];
   if(ch==='っ'){double=true;continue}
   if(ch==='ー'){const last=out.match(/[aeiou]$/);if(!last)return '';out+=last[0];continue}
   if(syll)i++;else syll=one[ch];
   if(!syll)return '';
   if(double){out+=syll.startsWith('ch')?'t':syll[0];double=false}
   if(ch==='ん'&&/^[あいうえおやゆよ]/.test(word[i+1]||''))syll+="’";
   out+=syll;
  }
  if(double)return '';
  return out?out[0].toUpperCase()+out.slice(1):'';
 });
 return parts.every(Boolean)?parts.join(' '):'';
}
function opsResidentDisplay_(r){
  return [0,1].filter(i=>String(r[11+i]||'').trim()).map(i=>opsRomanName_(r[13+i]));
}
function opsDepartureKey_(r){
  const v=JSON.stringify([r.room,r.moveIn,r.departure,r.names]);
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,v,Utilities.Charset.UTF_8).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join('');
}
function opsSettlementTestStates_(){
 const raw=PropertiesService.getScriptProperties().getProperty('OPS_SETTLEMENT_TEST_V1');
 if(!raw)return {};
 const parsed=JSON.parse(raw);
 if(!parsed||typeof parsed!=='object'||Array.isArray(parsed))throw new Error('Invalid test state.');
 return parsed;
}
function opsSettlementTestUpdate(key,expected,next){
 assertOwner_();
 if(PropertiesService.getScriptProperties().getProperty('REVIEW_TENANTS_ENABLED')!=='TRUE')throw new Error('Confidential review disabled.');
 if(!/^[0-9a-f]{64}$/.test(key)||!['PENDING','SENT','CLOSED'].includes(expected)||!['PENDING','SENT','CLOSED'].includes(next))throw new Error('Invalid test operation.');
 const lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
  const records=stage08Registry_().history.filter(x=>x.testKey===key);
  if(records.length!==1)throw new Error('Departure record missing or ambiguous.');
  const states=opsSettlementTestStates_(), current=states[key]||'PENDING';
  if(current!==expected)throw new Error('State changed. Refresh.');
  if(current==='PENDING'&&next==='SENT'){
   const row=opsReviewData().registry.history.find(x=>x.testKey===key);
   if(!row?.draft?.approved||!row.utilityEvidence)throw new Error('Settlement review not ready.');
  }
  if(!((current==='PENDING'&&next==='SENT')||(current==='SENT'&&next==='CLOSED')||next==='PENDING'))throw new Error('Invalid transition.');
  if(next==='PENDING')delete states[key];else states[key]=next;
  PropertiesService.getScriptProperties().setProperty('OPS_SETTLEMENT_TEST_V1',JSON.stringify(states));
  return {key,status:next};
 }finally{lock.releaseLock()}
}
function opsUtilityIncludedTax_(gross){
  if(!Number.isSafeInteger(gross)||gross<0)throw new Error('Invalid gross yen.');
  // Preview only. Floor once on the sum of 10% utility gross charges.
  return Math.floor(gross/11);
}
