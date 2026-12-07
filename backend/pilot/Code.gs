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
